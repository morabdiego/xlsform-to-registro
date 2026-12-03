import re
from typing import Any

import pandas as pd

from .choice_filter import filter_choices, make_filter_slug, parse_dynamic_list_ref
from .relevant_parser import is_always_false, parse_relevant_to_universe
from .schema import (
    CatalogueSheet,
    Choice,
    EntitySheet,
    FormMetadata,
    Section,
    Variable,
)
from .text_cleaner import clean_label

SYSTEM_METADATA_LABELS: dict[str, str] = {
    "start": "Fecha y hora de inicio de la entrevista",
    "end": "Fecha y hora de finalización de la entrevista",
    "today": "Fecha del relevamiento",
    "deviceid": "Identificador del dispositivo",
    "username": "Usuario encuestador",
    "phonenumber": "Número telefónico del dispositivo",
    "email": "Correo electrónico del encuestador",
    "audit": "Registro de auditoría de tiempos",
    "start-geopoint": "Coordenadas GPS al inicio de la entrevista",
    "subscriberid": "Identificador SIM (IMSI)",
    "simserial": "Número de serie SIM",
}

_PLUMBING_PREFIXES = ("tok_", "tmp_", "aux_", "helper_", "_")
_PLUMBING_SUFFIXES = (
    "_raw",
    "_lbl",
    "_label",
    "_pregunta",
    "_texto",
    "_para_suma",
    "_flag",
    "_ok",
    "_check",
    "_str",
    "_display",
    "_etiqueta",
    "_msg",
    "_idx",
    "_num",
    "_nombre",
    "_full",
    "_corta",
    "_cod",
    "_resto",
    "_orden",
    "_id",
    "_header",
    "_titulo",
    "_lista",
)
_ANALYTICAL_TOKENS = {
    "ind",
    "indicador",
    "ing",
    "ingreso",
    "tasa",
    "condicion",
    "estado",
    "total",
    "monto",
    "saldo",
    "cuota",
    "situacion",
    "mora",
    "deuda",
    "ratio",
    "brecha",
    "indice",
    "score",
    "nivel",
    "rango",
    "categoria",
    "clas",
}
_SINGLE_PLACEHOLDER_RE = re.compile(r"^\$\{([a-zA-Z0-9_]+)\}$")


def detect_localized_column(
    columns: list[str], base_name: str, lang: str | None = None
) -> str | None:
    """Detecta la columna localizada (ej. label::Español) o base para un campo XLSForm."""
    candidates = [
        c for c in columns if c == base_name or c.startswith(f"{base_name}::")
    ]
    if not candidates:
        return None
    if lang:
        lang_low = lang.lower()
        matched = [c for c in candidates if lang_low in c.lower()]
        if matched:
            return matched[0]
    if base_name in candidates:
        return base_name
    return candidates[0]


def is_truthy_required(raw_val: Any) -> bool:
    """Normaliza la columna required de XLSForm (yes/true/1)."""
    if raw_val is None or (isinstance(raw_val, float) and pd.isna(raw_val)):
        return False
    val = str(raw_val).strip().lower()
    return val in {"yes", "true", "1", "true()", "si", "sí"}


def is_derived_calculate(
    name: str, label: str, calculation: str | None = None
) -> bool:
    """Clasifica un calculate como variable derivada analítica (True) o auxiliar técnico (False)."""
    low = name.strip().lower()
    if not low:
        return False
    if low.startswith(_PLUMBING_PREFIXES) or low.endswith(_PLUMBING_SUFFIXES):
        return False
    if label and not label.startswith("["):
        return True
    tokens = {tok for tok in low.split("_") if tok}
    return bool(tokens & _ANALYTICAL_TOKENS)


def _cell_str(row: Any, col: str | None) -> str | None:
    if not col:
        return None
    val = row.get(col)
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    text = str(val).strip()
    return text if text else None


class XLSFormParser:
    """Parsea un XLSForm completo y genera la estructura lógica del diseño de registro."""

    def __init__(
        self,
        filepath: str,
        lang: str | None = None,
        include_calculate: bool = False,
        calculate_mode: str | None = None,
        include_notes: bool = False,
        include_metadata: bool = False,
        catalogue_threshold: int = 30,
        main_sheet_name: str | None = None,
        custom_replacements: dict[str, str] | None = None,
    ):
        self.filepath = filepath
        self.lang = lang
        if calculate_mode is not None:
            mode = calculate_mode.strip().lower()
            if mode not in {"none", "derived", "all"}:
                raise ValueError(
                    f"calculate_mode inválido: '{calculate_mode}'. Use 'none', 'derived' o 'all'."
                )
            self.calculate_mode = mode
        else:
            self.calculate_mode = "all" if include_calculate else "none"
        self.include_calculate = self.calculate_mode != "none"
        self.include_notes = include_notes
        self.include_metadata = include_metadata
        self.catalogue_threshold = catalogue_threshold
        self._explicit_main_sheet_name = (
            main_sheet_name.strip() if isinstance(main_sheet_name, str) and main_sheet_name.strip() else None
        )
        self.main_sheet_name = self._explicit_main_sheet_name or "base_hogar"
        self.custom_replacements = custom_replacements or {}

        self.survey_df: pd.DataFrame = pd.DataFrame()
        self.choices_df: pd.DataFrame = pd.DataFrame()
        self.settings_df: pd.DataFrame = pd.DataFrame()
        self.changelog_df: pd.DataFrame = pd.DataFrame()

        self.choices_by_list: dict[str, list[Choice]] = {}
        self.var_to_list: dict[str, str] = {}
        self.metadata: FormMetadata = FormMetadata()

        self.label_col_survey: str = "label"
        self.hint_col_survey: str | None = "hint"
        self.constraint_msg_col_survey: str | None = "constraint_message"
        self.label_col_choices: str = "label"

    def load(self) -> None:
        """Carga las hojas del archivo Excel cerrando el descriptor al finalizar."""
        with pd.ExcelFile(self.filepath) as xl:
            sheet_names = xl.sheet_names

            if "survey" not in sheet_names:
                raise ValueError(
                    f"El archivo {self.filepath} no contiene la hoja obligatoria 'survey'."
                )

            self.survey_df = pd.read_excel(xl, sheet_name="survey")
            if "choices" in sheet_names:
                self.choices_df = pd.read_excel(xl, sheet_name="choices")
            if "settings" in sheet_names:
                self.settings_df = pd.read_excel(xl, sheet_name="settings")
            if "changelog" in sheet_names:
                self.changelog_df = pd.read_excel(xl, sheet_name="changelog")

        self._detect_languages()
        self._load_choices()
        self._load_metadata()
        self._build_var_to_list()

    def _detect_languages(self) -> None:
        """Detecta las columnas de texto localizadas según el idioma especificado o disponible."""
        survey_cols = [str(c) for c in self.survey_df.columns]
        choices_cols = (
            [str(c) for c in self.choices_df.columns] if not self.choices_df.empty else []
        )

        self.label_col_survey = (
            detect_localized_column(survey_cols, "label", self.lang) or "label"
        )
        self.hint_col_survey = detect_localized_column(survey_cols, "hint", self.lang)
        self.constraint_msg_col_survey = detect_localized_column(
            survey_cols, "constraint_message", self.lang
        )
        self.label_col_choices = (
            detect_localized_column(choices_cols, "label", self.lang) or "label"
        )

    def _load_choices(self) -> None:
        """Agrupa las opciones de respuesta por list_name."""
        self.choices_by_list = {}
        if self.choices_df.empty or "list_name" not in self.choices_df.columns:
            return

        for list_name, group in self.choices_df.groupby("list_name", sort=False):
            if pd.isna(list_name):
                continue
            lname = str(list_name).strip()
            self.choices_by_list[lname] = []

            for _, row in group.iterrows():
                val_raw = row.get("name")
                if pd.isna(val_raw):
                    continue
                val: Any = val_raw
                if isinstance(val_raw, float) and val_raw.is_integer():
                    val = int(val_raw)

                lbl_raw = row.get(self.label_col_choices, row.get("label", ""))
                lbl = clean_label(lbl_raw, self.custom_replacements) if pd.notna(lbl_raw) else ""

                extra = {
                    str(k): v
                    for k, v in row.items()
                    if k not in ["list_name", "name", self.label_col_choices, "label"]
                    and pd.notna(v)
                }
                self.choices_by_list[lname].append(
                    Choice(name=val, label=lbl, extra_cols=extra)
                )

    def _load_metadata(self) -> None:
        """Extrae metadatos del formulario desde settings y changelog."""
        meta = FormMetadata()
        if not self.settings_df.empty:
            first = self.settings_df.iloc[0]
            meta.form_id = _cell_str(first, "form_id") or ""
            meta.form_title = _cell_str(first, "form_title") or ""
            meta.version = _cell_str(first, "version") or ""
            meta.default_language = _cell_str(first, "default_language") or ""

        if not self.changelog_df.empty:
            clean_df = self.changelog_df.dropna(how="all")
            if not clean_df.empty:
                meta.changelog_headers = [str(c) for c in clean_df.columns]
                meta.changelog_rows = [
                    ["" if pd.isna(v) else str(v).strip() for v in row]
                    for row in clean_df.itertuples(index=False, name=None)
                ]
        self.metadata = meta

    def _build_var_to_list(self) -> None:
        """Pre-indexa qué lista de choices corresponde a cada variable categórica."""
        self.var_to_list = {}
        if self.survey_df.empty:
            return
        for _, row in self.survey_df.iterrows():
            raw_type = _cell_str(row, "type") or ""
            qname = _cell_str(row, "name") or ""
            if not raw_type or not qname:
                continue
            parts = raw_type.split()
            if len(parts) >= 2 and parts[0] in {"select_one", "select_multiple"}:
                if parts[1] in self.choices_by_list:
                    self.var_to_list[qname] = parts[1]

    def _resolve_main_sheet_name(self) -> str:
        """Respeta el nombre explícito del usuario; si no, usa settings o 'base_hogar'."""
        if self._explicit_main_sheet_name:
            return self._explicit_main_sheet_name
        if self.metadata.form_id:
            return self.metadata.form_id
        if self.metadata.form_title:
            return self.metadata.form_title
        return "base_hogar"

    def _has_disabled_ancestor(
        self,
        entity_stack: list[EntitySheet],
        group_stack: list[tuple[str, str, str | None]],
    ) -> bool:
        """Indica si algún repeat o grupo padre está desactivado con relevant=false()."""
        if any(is_always_false(ent.repeat_relevant) for ent in entity_stack):
            return True
        return any(is_always_false(grel) for _, _, grel in group_stack)

    def _combine_parent_relevant(
        self,
        entity_stack: list[EntitySheet],
        group_stack: list[tuple[str, str, str | None]],
    ) -> str | None:
        """Combina los relevant heredados de todos los repeats y grupos activos."""
        parts: list[str] = []
        for ent in entity_stack:
            if ent.repeat_relevant:
                parts.append(ent.repeat_relevant)
        for _, _, grel in group_stack:
            if grel:
                parts.append(grel)
        return " and ".join(parts) if parts else None

    def _resolve_variable_choices(
        self,
        base_type: str,
        choice_list: str | None,
        choice_filter: str | None,
        qlbl: str,
        used_catalogues: dict[str, tuple[str, str, list[Choice]]],
    ) -> tuple[list[Choice], bool, bool, str | None, str | None, str | None]:
        """
        Resuelve opciones, listas dinámicas, filtros estáticos y registro de catálogos.

        Retorna: (choices, is_external, is_dynamic_list, dynamic_source, catalogue_key, filter_note)
        """
        if not choice_list:
            return [], False, False, None, None, None

        dynamic_ref = parse_dynamic_list_ref(choice_list)
        if dynamic_ref:
            return [], False, True, dynamic_ref, None, None

        if base_type in {"select_one_from_file", "select_multiple_from_file"}:
            return [], True, False, None, None, None

        if choice_list not in self.choices_by_list:
            return [], True, False, None, None, None

        base_choices = self.choices_by_list[choice_list]
        filtered_choices, filter_note, applied_static = filter_choices(
            base_choices, choice_filter
        )

        cat_key: str | None = None
        if len(filtered_choices) >= self.catalogue_threshold:
            if applied_static and choice_filter:
                slug = make_filter_slug(choice_filter)
                cat_key = f"{choice_list}__{slug}"
                cat_title = f"{choice_list} ({choice_filter})"
            else:
                cat_key = choice_list
                cat_title = choice_list.replace("_", " ").capitalize()
            if cat_key not in used_catalogues:
                used_catalogues[cat_key] = (choice_list, cat_title, filtered_choices)

        return filtered_choices, False, False, None, cat_key, filter_note

    def _attach_acknowledge_note(self, entity: EntitySheet, qlbl: str) -> None:
        """Adjunta una alerta acknowledge como observación en la variable inmediata anterior."""
        if not qlbl:
            return
        for sec in reversed(entity.sections):
            if sec.variables:
                sec.variables[-1].notes.append(f"Alerta en campo: {qlbl}")
                return

    def _build_catalogue_sheets(
        self, used_catalogues: dict[str, tuple[str, str, list[Choice]]]
    ) -> list[CatalogueSheet]:
        """Construye las hojas de catálogo respetando el límite de 31 caracteres sin colisiones."""
        catalogue_sheets: list[CatalogueSheet] = []
        used_sheet_names: set[str] = set()

        for cat_key, (lname, ltitle, ch_items) in used_catalogues.items():
            extra_keys: list[str] = []
            for ch in ch_items:
                for k in ch.extra_cols.keys():
                    if k not in extra_keys:
                        extra_keys.append(k)

            cat_headers = ["Código", "Descripción"] + [
                k.replace("_", " ").title() for k in extra_keys
            ]
            cat_rows = [
                [ch.name, ch.label] + [ch.extra_cols.get(k, "") for k in extra_keys]
                for ch in ch_items
            ]

            base_sheet = f"catalogo_{cat_key}"[:31]
            sheet_name = base_sheet
            suffix = 2
            while sheet_name.lower() in used_sheet_names:
                tail = f"_{suffix}"
                sheet_name = f"{base_sheet[: 31 - len(tail)]}{tail}"
                suffix += 1
            used_sheet_names.add(sheet_name.lower())

            catalogue_sheets.append(
                CatalogueSheet(
                    sheet_name=sheet_name,
                    list_name=lname,
                    title=f"Catálogo de {ltitle}",
                    headers=cat_headers,
                    rows=cat_rows,
                    catalogue_key=cat_key,
                )
            )
        return catalogue_sheets

    def _finalize_entities(
        self,
        entity_sheets: list[EntitySheet],
        derived_by_entity: dict[int, list[Variable]],
    ) -> list[EntitySheet]:
        """Agrega bloques de variables derivadas y descarta secciones/entidades vacías."""
        final_entities: list[EntitySheet] = []
        for es in entity_sheets:
            derived_vars = derived_by_entity.get(id(es), [])
            if derived_vars:
                es.sections.append(
                    Section(
                        name="variables_derivadas",
                        title="Variables derivadas / construidas",
                        variables=derived_vars,
                        is_derived=True,
                    )
                )
            non_empty_sections = [sec for sec in es.sections if sec.variables]
            if non_empty_sections:
                es.sections = non_empty_sections
                final_entities.append(es)
        return final_entities

    def parse(self) -> tuple[list[EntitySheet], list[CatalogueSheet]]:
        """Procesa el flujo de preguntas y genera las hojas de entidades y catálogos."""
        self.load()

        main_name = self._resolve_main_sheet_name()
        main_title = self.metadata.form_title or "Encuesta Principal"
        main_sheet = EntitySheet(
            name=main_name,
            title=main_title,
            is_repeat=False,
            universe="Total de registros",
        )
        main_sheet.sections.append(
            Section(name="general", title="Identificación y Datos Generales")
        )

        entity_sheets: list[EntitySheet] = [main_sheet]
        entity_stack: list[EntitySheet] = [main_sheet]
        group_stack: list[tuple[str, str, str | None]] = []
        derived_by_entity: dict[int, list[Variable]] = {}
        used_catalogues: dict[str, tuple[str, str, list[Choice]]] = {}

        for _, row in self.survey_df.iterrows():
            raw_type = _cell_str(row, "type") or ""
            if not raw_type:
                continue

            qname = _cell_str(row, "name") or ""
            qlbl_raw = row.get(self.label_col_survey, row.get("label", ""))
            qlbl_raw_str = (
                str(qlbl_raw).strip()
                if qlbl_raw is not None and not (isinstance(qlbl_raw, float) and pd.isna(qlbl_raw))
                else ""
            )
            qlbl = clean_label(qlbl_raw_str, self.custom_replacements) if qlbl_raw_str else ""
            qrel = _cell_str(row, "relevant")
            qcalc = _cell_str(row, "calculation")
            qhint_raw = _cell_str(row, self.hint_col_survey)
            qhint = clean_label(qhint_raw, self.custom_replacements) if qhint_raw else None
            qrequired = is_truthy_required(row.get("required"))
            qconstraint = _cell_str(row, "constraint")
            qconstraint_msg = _cell_str(row, self.constraint_msg_col_survey)
            qappearance = _cell_str(row, "appearance")
            qchoice_filter = _cell_str(row, "choice_filter")

            # 1. Manejo de repeats (ahora propaga relevant propio y registra clave de cruce)
            if raw_type.startswith("begin_repeat") or raw_type == "begin repeat":
                parent_ent = entity_stack[-1]
                repeat_name = qname or f"repeat_{len(entity_sheets)}"
                repeat_title = qlbl or repeat_name.replace("_", " ").title()
                parent_rel = self._combine_parent_relevant(entity_stack, group_stack)
                rep_universe = parse_relevant_to_universe(
                    qrel,
                    parent_rel,
                    default_universe="Total de registros del módulo",
                    choices_by_list=self.choices_by_list,
                    var_to_list=self.var_to_list,
                )
                join_parent = "_index" if parent_ent.is_repeat else "_uuid"
                join_local = "_parent_index" if parent_ent.is_repeat else "_submission__uuid"
                new_sheet = EntitySheet(
                    name=repeat_name,
                    title=repeat_title,
                    is_repeat=True,
                    parent_sheet=parent_ent.name,
                    repeat_relevant=qrel,
                    universe=rep_universe,
                    join_key_parent=join_parent,
                    join_key_local=join_local,
                )
                new_sheet.sections.append(Section(name="datos_repeat", title=repeat_title))
                entity_sheets.append(new_sheet)
                entity_stack.append(new_sheet)
                continue

            if raw_type.startswith("end_repeat") or raw_type == "end repeat":
                if len(entity_stack) > 1:
                    entity_stack.pop()
                continue

            # 2. Manejo de groups
            if raw_type.startswith("begin_group") or raw_type == "begin group":
                gname = qname or f"group_{len(group_stack)}"
                gtitle = qlbl or gname.replace("_", " ").title()
                group_stack.append((gname, gtitle, qrel))
                if qlbl:
                    entity_stack[-1].sections.append(Section(name=gname, title=gtitle))
                continue

            if raw_type.startswith("end_group") or raw_type == "end group":
                if group_stack:
                    group_stack.pop()
                continue

            # 3. Filtrar filas no sustantivas o desactivadas
            if not qname:
                continue
            if is_always_false(qrel) or self._has_disabled_ancestor(entity_stack, group_stack):
                continue

            type_parts = raw_type.split()
            base_type = type_parts[0].lower()

            if base_type == "acknowledge":
                self._attach_acknowledge_note(entity_stack[-1], qlbl)
                continue

            if base_type == "note" and not self.include_notes:
                continue

            role = "question"
            if base_type in SYSTEM_METADATA_LABELS:
                if not self.include_metadata:
                    continue
                role = "metadata"
                if not qlbl:
                    qlbl = SYSTEM_METADATA_LABELS[base_type]
            elif base_type == "note":
                role = "note"
            elif base_type == "calculate":
                if self.calculate_mode == "none":
                    continue
                if self.calculate_mode == "derived" and not is_derived_calculate(
                    qname, qlbl, qcalc
                ):
                    continue
                role = "derived"

            choice_list = type_parts[1] if len(type_parts) > 1 else None
            has_other = "or_other" in type_parts

            parent_relevant = self._combine_parent_relevant(entity_stack, group_stack)
            has_skip = bool(qrel or parent_relevant)
            default_univ = (
                "Población total" if entity_stack[-1].is_repeat else "Total de registros"
            )
            universe = parse_relevant_to_universe(
                qrel,
                parent_relevant,
                default_univ,
                choices_by_list=self.choices_by_list,
                var_to_list=self.var_to_list,
            )

            (
                choices_list,
                is_ext,
                is_dyn,
                dyn_src,
                cat_key,
                filter_note,
            ) = self._resolve_variable_choices(
                base_type, choice_list, qchoice_filter, qlbl, used_catalogues
            )

            notes: list[str] = []
            if filter_note:
                notes.append(filter_note)
            dyn_lbl_match = _SINGLE_PLACEHOLDER_RE.match(qlbl_raw_str)
            if dyn_lbl_match:
                notes.append(f"Texto de pregunta dinámico según '{dyn_lbl_match.group(1)}'")

            var = Variable(
                name=qname,
                qtype=raw_type,
                label=qlbl if qlbl else f"[{qname}]",
                relevant=qrel,
                universe=universe,
                choice_list=choice_list,
                choices=choices_list,
                has_other=has_other,
                is_external=is_ext,
                calculation=qcalc,
                hint=qhint,
                required=qrequired,
                constraint=qconstraint,
                constraint_message=qconstraint_msg,
                appearance=qappearance,
                choice_filter=qchoice_filter,
                has_skip=has_skip,
                is_dynamic_list=is_dyn,
                dynamic_source=dyn_src,
                role=role,
                catalogue_key=cat_key,
                notes=notes,
            )

            curr_entity = entity_stack[-1]
            if role == "derived" and self.calculate_mode == "derived":
                derived_by_entity.setdefault(id(curr_entity), []).append(var)
            else:
                if not curr_entity.sections:
                    curr_entity.sections.append(
                        Section(name="general", title="Datos Generales")
                    )
                curr_entity.sections[-1].variables.append(var)

        final_entities = self._finalize_entities(entity_sheets, derived_by_entity)
        catalogue_sheets = self._build_catalogue_sheets(used_catalogues)
        return final_entities, catalogue_sheets

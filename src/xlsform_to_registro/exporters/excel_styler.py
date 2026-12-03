import math
import re
from datetime import date
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from ..core.relevant_parser import parse_constraint
from ..core.schema import CatalogueSheet, EntitySheet, FormMetadata, Variable

_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")


def sanitize_sheet_name(name: str, used_names: set[str]) -> str:
    """Normaliza un nombre de hoja Excel (<=31 chars, sin caracteres inválidos ni duplicados)."""
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", str(name).strip()) or "hoja"
    base = cleaned[:31]
    candidate = base
    suffix = 2
    while candidate.lower() in used_names:
        tail = f"_{suffix}"
        candidate = f"{base[: 31 - len(tail)]}{tail}"
        suffix += 1
    used_names.add(candidate.lower())
    return candidate


def lighten_hex_color(hex_color: str, factor: float = 0.80) -> str:
    """Genera un tono pastel claro a partir de un color hexadecimal RGB."""
    clean = hex_color.lstrip("#").strip()
    if len(clean) != 6 or not re.fullmatch(r"[0-9a-fA-F]{6}", clean):
        return "D9E2F3"
    r = int(clean[0:2], 16)
    g = int(clean[2:4], 16)
    b = int(clean[4:6], 16)
    lr = int(r + (255 - r) * factor)
    lg = int(g + (255 - g) * factor)
    lb = int(b + (255 - b) * factor)
    return f"{lr:02X}{lg:02X}{lb:02X}"


def estimate_text_lines(text: Any, col_width: float) -> int:
    """Estima cuántas líneas visuales ocupa un texto dado el ancho de columna."""
    if text is None:
        return 1
    s = str(text)
    if not s:
        return 1
    effective_chars = max(8.0, col_width - 3.0)
    total = 0
    for paragraph in s.split("\n"):
        total += max(1, math.ceil(len(paragraph) / effective_chars)) if paragraph else 1
    return max(1, total)


def estimate_row_height(
    texts_and_widths: list[tuple[Any, float]],
    line_height: float = 14.5,
    min_height: float = 20.0,
) -> float:
    """Calcula la altura adecuada en puntos para una fila de Excel sin recortar contenido."""
    max_lines = max((estimate_text_lines(t, w) for t, w in texts_and_widths), default=1)
    return max(min_height, max_lines * line_height + 6.0)


def _has_zero_code(var: Variable) -> bool:
    """Detecta si el código numérico o textual 0 ya existe en las opciones de la variable."""
    for ch in var.choices:
        val = str(ch.name).strip()
        if val in {"0", "0.0"}:
            return True
    return False


def format_variable_type(var: Variable) -> str:
    """Devuelve una descripción institucional concisa del tipo y formato de la variable."""
    base = var.qtype.split()[0].lower()
    appearance = (var.appearance or "").lower()

    if base == "select_one":
        return "Categórica única (dinámica)" if var.is_dynamic_list else "Categórica única"
    if base == "select_multiple":
        return (
            "Categórica múltiple (dinámica)"
            if var.is_dynamic_list
            else "Categórica múltiple (espacio)"
        )
    if base in {"select_one_from_file", "select_multiple_from_file"}:
        return "Categórica externa"
    if base in {"integer", "int"}:
        return "Entero"
    if base == "decimal":
        return "Decimal"
    if base in {"text", "string"}:
        return "Texto libre"
    if base in {"date", "today"}:
        if "month-year" in appearance:
            return "Fecha (AAAA-MM)"
        if "year" in appearance:
            return "Fecha (AAAA)"
        return "Fecha (AAAA-MM-DD)"
    if base == "time":
        return "Hora (HH:MM)"
    if base in {"datetime", "start", "end"}:
        return "Fecha y hora (ISO)"
    if base == "geopoint":
        return "Coordenadas GPS"
    if base == "calculate":
        return "Derivada / Calculada"
    if base == "note":
        return "Nota informativa"
    if var.role == "metadata":
        return "Metadato de sistema"
    return base


def format_rules_column(var: Variable) -> str:
    """Construye el texto de la columna Reglas / Validación."""
    parts: list[str] = []
    if var.role == "question":
        parts.append("Obligatoria" if var.required else "Opcional")
    elif var.role == "derived":
        parts.append("Calculada automáticamente")
    elif var.role == "metadata":
        parts.append("Generada por el sistema")

    constraint_txt = parse_constraint(var.constraint, var.constraint_message)
    if constraint_txt:
        parts.append(constraint_txt)
    return " | ".join(parts)


def format_notes_column(var: Variable) -> str:
    """Construye el texto de la columna Observaciones / Notas."""
    parts: list[str] = []
    if var.hint:
        parts.append(var.hint)
    for note in var.notes:
        if note and note not in parts:
            parts.append(note)
    if var.role == "derived" and var.calculation:
        calc_preview = var.calculation.strip()
        if len(calc_preview) > 120:
            calc_preview = calc_preview[:117].rstrip() + "..."
        parts.append(f"Fórmula: {calc_preview}")
    return "\n".join(parts)


class ExcelStyler:
    """Generador y formateador de diseño de registro en Excel usando openpyxl."""

    def __init__(
        self,
        header_color: str = "64b692",
        header_text_color: str = "FFFFFF",
        font_name: str = "Arial",
        header_font_size: int = 11,
        data_font_size: int = 10,
        add_not_applicable_code: bool = True,
        na_code: str | None = None,
        profile: str = "classic",
    ):
        prof = profile.strip().lower()
        if prof not in {"classic", "indec"}:
            raise ValueError(f"Perfil inválido: '{profile}'. Use 'classic' o 'indec'.")
        self.profile = prof

        if na_code is not None:
            na_norm = na_code.strip().lower()
            if na_norm not in {"0", "blanco", "none"}:
                raise ValueError(
                    f"na_code inválido: '{na_code}'. Use '0', 'blanco' o 'none'."
                )
            self.na_code = na_norm
        else:
            self.na_code = "0" if add_not_applicable_code else "none"
        self.add_not_applicable_code = self.na_code != "none"

        self.header_color = header_color.lstrip("#")
        self.header_text_color = header_text_color.lstrip("#")
        self.font_name = font_name
        self.header_font_size = header_font_size
        self.data_font_size = data_font_size

        # OpenPyXL Styles
        self.header_fill = PatternFill(
            start_color=self.header_color,
            end_color=self.header_color,
            fill_type="solid",
        )
        self.header_font = Font(
            name=self.font_name,
            size=self.header_font_size,
            bold=True,
            color=self.header_text_color,
        )

        section_bg = lighten_hex_color(self.header_color, factor=0.80)
        self.section_fill = PatternFill(
            start_color=section_bg,
            end_color=section_bg,
            fill_type="solid",
        )
        self.section_font = Font(
            name=self.font_name,
            size=self.header_font_size,
            bold=True,
            color="1B2A38",
        )
        self.derived_section_fill = PatternFill(
            start_color="E2EFDA",
            end_color="E2EFDA",
            fill_type="solid",
        )
        self.derived_section_font = Font(
            name=self.font_name,
            size=self.header_font_size,
            bold=True,
            color="274E13",
        )
        self.banner_fill = PatternFill(
            start_color=lighten_hex_color(self.header_color, factor=0.90),
            end_color=lighten_hex_color(self.header_color, factor=0.90),
            fill_type="solid",
        )
        self.title_font = Font(
            name=self.font_name,
            size=14,
            bold=True,
            color=self.header_text_color,
        )
        self.subtitle_font = Font(
            name=self.font_name,
            size=11,
            bold=True,
            color="1B2A38",
        )
        self.data_font = Font(
            name=self.font_name,
            size=self.data_font_size,
            bold=False,
            color="000000",
        )
        self.var_name_font = Font(
            name=self.font_name,
            size=self.data_font_size,
            bold=(self.profile == "indec"),
            color="1B2A38" if self.profile == "indec" else "000000",
        )
        self.link_font = Font(
            name=self.font_name,
            size=self.data_font_size,
            bold=False,
            color="0563C1",
            underline="single",
        )
        self.meta_key_font = Font(
            name=self.font_name,
            size=self.data_font_size,
            bold=True,
            color="1B2A38",
        )

        thin_side = Side(style="thin", color="BFBFBF")
        self.data_border = Border(
            left=thin_side,
            right=thin_side,
            top=thin_side,
            bottom=thin_side,
        )

        self.align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)
        self.align_section = Alignment(horizontal="left", vertical="center", indent=1)
        self.align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
        self.align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        self.align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)

        if self.profile == "indec":
            self.col_headers = [
                "Nombre de la variable",
                "Tipo / Formato",
                "Etiqueta de la variable",
                "Valor",
                "Etiqueta de valor",
                "Universo de referencia",
                "Reglas / Validación",
                "Observaciones / Notas",
            ]
            self.col_widths = {
                "A": 24,
                "B": 22,
                "C": 38,
                "D": 14,
                "E": 38,
                "F": 34,
                "G": 28,
                "H": 34,
            }
        else:
            self.col_headers = [
                "Nombre de la variable",
                "Etiqueta de la variable",
                "Valor",
                "Etiqueta de valor",
                "Universo de referencia",
            ]
            self.col_widths = {
                "A": 28,
                "B": 38,
                "C": 14,
                "D": 40,
                "E": 34,
            }

    def create_workbook(
        self,
        entity_sheets: list[EntitySheet],
        catalogue_sheets: list[CatalogueSheet],
        metadata: FormMetadata | None = None,
    ) -> openpyxl.Workbook:
        """Crea el libro Excel y todas sus pestañas formateadas."""
        wb = openpyxl.Workbook()
        wb.remove(wb.active)  # type: ignore[arg-type]

        used_names: set[str] = set()
        if self.profile == "indec":
            used_names.add("portada")

        entity_sheet_names: dict[int, str] = {}
        for entity in entity_sheets:
            entity_sheet_names[id(entity)] = sanitize_sheet_name(entity.name, used_names)

        cat_sheet_names: dict[str, str] = {}
        cat_resolved_names: dict[int, str] = {}
        for cat in catalogue_sheets:
            sname = sanitize_sheet_name(cat.sheet_name, used_names)
            cat_resolved_names[id(cat)] = sname
            if cat.catalogue_key:
                cat_sheet_names[cat.catalogue_key] = sname
            cat_sheet_names.setdefault(cat.list_name, sname)

        # 0. Hoja Portada (solo en perfil institucional 'indec')
        if self.profile == "indec":
            ws_portada = wb.create_sheet("Portada")
            self._build_portada_sheet(
                ws_portada,
                entity_sheets,
                entity_sheet_names,
                catalogue_sheets,
                cat_resolved_names,
                metadata or FormMetadata(),
            )

        # 1. Crear hojas de entidades
        for entity in entity_sheets:
            ws = wb.create_sheet(entity_sheet_names[id(entity)])
            header_row = self._setup_entity_sheet(ws, entity)
            self._populate_entity_sheet(ws, entity, cat_sheet_names, start_row=header_row + 1)

        # 2. Crear hojas de catálogos complementarios
        for cat in catalogue_sheets:
            ws = wb.create_sheet(cat_resolved_names[id(cat)])
            self._setup_catalogue_sheet(ws, cat)

        return wb

    def _configure_print(self, ws: Any, header_row: int = 1) -> None:
        """Configura impresión apaisada lista para exportar a PDF."""
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = f"{header_row}:{header_row}"

    def _build_portada_sheet(
        self,
        ws: Any,
        entity_sheets: list[EntitySheet],
        entity_sheet_names: dict[int, str],
        catalogue_sheets: list[CatalogueSheet],
        cat_resolved_names: dict[int, str],
        metadata: FormMetadata,
    ) -> None:
        """Construye la Hoja 0 (Portada y Estructura de Bases) estilo INDEC / CEPAL."""
        ws.views.sheetView[0].showGridLines = True
        widths = {"A": 26, "B": 18, "C": 32, "D": 36, "E": 14, "F": 34}
        for col_letter, width in widths.items():
            ws.column_dimensions[col_letter].width = width

        # Título principal
        ws.merge_cells("A1:F1")
        ws.row_dimensions[1].height = 34
        for col in range(1, 7):
            c = ws.cell(row=1, column=col)
            c.fill = self.header_fill
            c.border = self.data_border
        c_title = ws.cell(
            row=1, column=1, value="DISEÑO DE REGISTRO Y ESTRUCTURA DE BASES"
        )
        c_title.font = self.title_font
        c_title.alignment = self.align_section

        form_title = metadata.form_title or (entity_sheets[0].title if entity_sheets else "Formulario XLSForm")
        ws.merge_cells("A2:F2")
        ws.row_dimensions[2].height = 24
        for col in range(1, 7):
            c = ws.cell(row=2, column=col)
            c.fill = self.banner_fill
            c.border = self.data_border
        c_sub = ws.cell(row=2, column=1, value=form_title)
        c_sub.font = self.subtitle_font
        c_sub.alignment = self.align_section

        row = 4
        # Bloque 1: Metadatos del relevamiento
        row = self._write_portada_section_banner(ws, row, "1. Metadatos del relevamiento", 6)
        total_vars = sum(
            len(sec.variables) for ent in entity_sheets for sec in ent.sections
        )
        meta_rows = [
            ("Título del formulario", form_title),
            ("Identificador (form_id)", metadata.form_id or "—"),
            ("Versión", metadata.version or "—"),
            ("Idioma por defecto", metadata.default_language or "—"),
            ("Fecha de generación", date.today().isoformat()),
            ("Cantidad de bases / hojas", str(len(entity_sheets))),
            ("Total de variables documentadas", str(total_vars)),
            ("Catálogos anexos", str(len(catalogue_sheets))),
        ]
        for key, val in meta_rows:
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
            ws.row_dimensions[row].height = 20
            c_k = ws.cell(row=row, column=1, value=key)
            c_k.font = self.meta_key_font
            c_k.alignment = self.align_left
            c_k.border = self.data_border
            c_v = ws.cell(row=row, column=2, value=val)
            c_v.font = self.data_font
            c_v.alignment = self.align_left
            for col in range(2, 7):
                ws.cell(row=row, column=col).border = self.data_border
            row += 1

        # Bloque 2: Mapa relacional de tablas y claves de cruce
        row += 1
        row = self._write_portada_section_banner(
            ws, row, "2. Estructura de bases y claves de cruce", 6
        )
        map_headers = [
            "Hoja / Tabla",
            "Tipo de base",
            "Módulo / Descripción",
            "Universo / Población",
            "Variables",
            "Clave de cruce (Kobo / ODK)",
        ]
        ws.row_dimensions[row].height = 26
        for idx, h in enumerate(map_headers, start=1):
            c = ws.cell(row=row, column=idx, value=h)
            c.fill = self.header_fill
            c.font = self.header_font
            c.alignment = self.align_header
            c.border = self.data_border
        row += 1

        for ent in entity_sheets:
            sname = entity_sheet_names[id(ent)]
            n_vars = sum(len(sec.variables) for sec in ent.sections)
            tipo = "Tabla repetitiva" if ent.is_repeat else "Base principal"
            if ent.is_repeat and ent.join_key_local and ent.join_key_parent:
                join_txt = f"{ent.join_key_local} ↔ {ent.join_key_parent} ({ent.parent_sheet})"
            else:
                join_txt = "Clave primaria: _uuid"

            row_vals = [sname, tipo, ent.title, ent.universe, n_vars, join_txt]
            ws.row_dimensions[row].height = estimate_row_height(
                [(v, widths[get_column_letter(i)]) for i, v in enumerate(row_vals, start=1)]
            )
            for idx, val in enumerate(row_vals, start=1):
                c = ws.cell(row=row, column=idx, value=val)
                c.border = self.data_border
                if idx == 1:
                    c.hyperlink = f"#'{sname}'!A1"
                    c.font = self.link_font
                    c.alignment = self.align_left
                elif idx == 5:
                    c.font = self.data_font
                    c.alignment = self.align_center
                else:
                    c.font = self.data_font
                    c.alignment = self.align_left
            row += 1

        # Bloque 3: Catálogos anexos (si existen)
        if catalogue_sheets:
            row += 1
            row = self._write_portada_section_banner(
                ws, row, "3. Catálogos y clasificadores anexos", 6
            )
            cat_headers = ["Hoja catálogo", "Lista XLSForm", "Descripción", "Opciones"]
            ws.row_dimensions[row].height = 24
            for idx, h in enumerate(cat_headers, start=1):
                c = ws.cell(row=row, column=idx, value=h)
                c.fill = self.header_fill
                c.font = self.header_font
                c.alignment = self.align_header
                c.border = self.data_border
            ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)
            for col in range(5, 7):
                c = ws.cell(row=row, column=col)
                c.fill = self.header_fill
                c.border = self.data_border
            row += 1

            for cat in catalogue_sheets:
                sname = cat_resolved_names[id(cat)]
                ws.row_dimensions[row].height = 20
                ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=6)
                c1 = ws.cell(row=row, column=1, value=sname)
                c1.hyperlink = f"#'{sname}'!A1"
                c1.font = self.link_font
                c1.alignment = self.align_left
                c1.border = self.data_border

                c2 = ws.cell(row=row, column=2, value=cat.list_name)
                c2.font = self.data_font
                c2.alignment = self.align_left
                c2.border = self.data_border

                c3 = ws.cell(row=row, column=3, value=cat.title)
                c3.font = self.data_font
                c3.alignment = self.align_left
                c3.border = self.data_border

                c4 = ws.cell(row=row, column=4, value=f"{len(cat.rows)} códigos")
                c4.font = self.data_font
                c4.alignment = self.align_center
                for col in range(4, 7):
                    ws.cell(row=row, column=col).border = self.data_border
                row += 1

        # Bloque 4: Historial de versiones (si existe changelog)
        if metadata.changelog_rows:
            row += 1
            sec_num = 4 if catalogue_sheets else 3
            row = self._write_portada_section_banner(
                ws, row, f"{sec_num}. Historial de versiones (changelog)", 6
            )
            cl_headers = metadata.changelog_headers[:6]
            n_cl = len(cl_headers)
            ws.row_dimensions[row].height = 24
            for idx, h in enumerate(cl_headers, start=1):
                c = ws.cell(row=row, column=idx, value=h)
                c.fill = self.header_fill
                c.font = self.header_font
                c.alignment = self.align_header
                c.border = self.data_border
            if 0 < n_cl < 6:
                ws.merge_cells(start_row=row, start_column=n_cl, end_row=row, end_column=6)
                for col in range(n_cl + 1, 7):
                    c = ws.cell(row=row, column=col)
                    c.fill = self.header_fill
                    c.border = self.data_border
            row += 1
            last_col_width = sum(widths[get_column_letter(col)] for col in range(n_cl, 7))
            for cl_row in metadata.changelog_rows:
                vals = cl_row[:n_cl]
                h_specs = [
                    (
                        v,
                        last_col_width if i == n_cl else widths[get_column_letter(i)],
                    )
                    for i, v in enumerate(vals, start=1)
                ]
                ws.row_dimensions[row].height = estimate_row_height(h_specs)
                for idx, val in enumerate(vals, start=1):
                    c = ws.cell(row=row, column=idx, value=val)
                    c.font = self.data_font
                    c.alignment = self.align_left
                    c.border = self.data_border
                if 0 < n_cl < 6:
                    ws.merge_cells(start_row=row, start_column=n_cl, end_row=row, end_column=6)
                    for col in range(n_cl + 1, 7):
                        ws.cell(row=row, column=col).border = self.data_border
                row += 1

        # Bloque final: Convenciones de lectura
        row += 1
        conv_num = 3 + (1 if catalogue_sheets else 0) + (1 if metadata.changelog_rows else 0)
        row = self._write_portada_section_banner(
            ws, row, f"{conv_num}. Convenciones de lectura", 6
        )
        na_desc = (
            "Código 0 = No aplica (si el código 0 ya existe en la variable, se indica Blanco / NA)."
            if self.na_code == "0"
            else (
                "Blanco / NA = No aplica (pregunta salteada según universo)."
                if self.na_code == "blanco"
                else "Las preguntas salteadas según universo quedan sin respuesta (valor vacío)."
            )
        )
        conventions = [
            ("No aplica / Saltos", na_desc),
            (
                "Selección múltiple",
                "Los códigos seleccionados se almacenan separados por espacio (ej. '1 3 5') y suelen exportarse también como columnas binarias dummy en Kobo/ODK.",
            ),
            (
                "Variables derivadas",
                "Cuando se habilita --calculate-mode derived, las variables construidas analíticas se documentan al final de cada base en una sección diferenciada.",
            ),
        ]
        for key, desc in conventions:
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
            ws.row_dimensions[row].height = estimate_row_height([(desc, 120.0)])
            ck = ws.cell(row=row, column=1, value=key)
            ck.font = self.meta_key_font
            ck.alignment = self.align_left
            ck.border = self.data_border
            cv = ws.cell(row=row, column=2, value=desc)
            cv.font = self.data_font
            cv.alignment = self.align_left
            for col in range(2, 7):
                ws.cell(row=row, column=col).border = self.data_border
            row += 1

        self._configure_print(ws, header_row=1)

    def _write_portada_section_banner(
        self, ws: Any, row: int, title: str, ncols: int
    ) -> int:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        ws.row_dimensions[row].height = 24
        for col in range(1, ncols + 1):
            c = ws.cell(row=row, column=col)
            c.fill = self.section_fill
            c.border = self.data_border
        c_title = ws.cell(row=row, column=1, value=title)
        c_title.font = self.section_font
        c_title.alignment = self.align_section
        return row + 1

    def _setup_entity_sheet(self, ws: Any, entity: EntitySheet) -> int:
        """Configura cuadrícula, barra superior (indec), encabezados, freeze_panes e impresión."""
        ws.views.sheetView[0].showGridLines = True
        ncols = len(self.col_headers)

        header_row = 1
        if self.profile == "indec":
            ws.row_dimensions[1].height = 24
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols - 1)
            for col in range(1, ncols + 1):
                c = ws.cell(row=1, column=col)
                c.fill = self.banner_fill
                c.border = self.data_border
            banner_txt = f"Base: {entity.name} — {entity.title}"
            if entity.is_repeat and entity.parent_sheet:
                banner_txt += f"  (Tabla repetitiva de '{entity.parent_sheet}')"
            c_ban = ws.cell(row=1, column=1, value=banner_txt)
            c_ban.font = self.subtitle_font
            c_ban.alignment = self.align_section

            c_back = ws.cell(row=1, column=ncols, value="← Volver a Portada")
            c_back.hyperlink = "#'Portada'!A1"
            c_back.font = self.link_font
            c_back.alignment = self.align_right
            header_row = 2

        ws.row_dimensions[header_row].height = 28
        for col_idx, h_text in enumerate(self.col_headers, start=1):
            cell = ws.cell(row=header_row, column=col_idx, value=h_text)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.alignment = self.align_header
            cell.border = self.data_border

        for col_letter, width in self.col_widths.items():
            ws.column_dimensions[col_letter].width = width

        ws.freeze_panes = f"A{header_row + 1}"
        self._configure_print(ws, header_row=header_row)
        return header_row

    def _populate_entity_sheet(
        self,
        ws: Any,
        entity: EntitySheet,
        catalogue_names: dict[str, str],
        start_row: int = 2,
    ) -> None:
        """Rellena secciones, variables, opciones y combina celdas verticalmente."""
        current_row = start_row
        ncols = len(self.col_headers)

        for section in entity.sections:
            sec_fill = self.derived_section_fill if section.is_derived else self.section_fill
            sec_font = self.derived_section_font if section.is_derived else self.section_font

            ws.row_dimensions[current_row].height = 24
            ws.merge_cells(
                start_row=current_row,
                start_column=1,
                end_row=current_row,
                end_column=ncols,
            )
            for col in range(1, ncols + 1):
                c = ws.cell(row=current_row, column=col)
                c.fill = sec_fill
                c.border = self.data_border

            cell_a = ws.cell(row=current_row, column=1, value=section.title)
            cell_a.font = sec_font
            cell_a.alignment = self.align_section
            current_row += 1

            for var in section.variables:
                current_row = self._write_variable(ws, var, current_row, catalogue_names)

    def _get_continuous_description(self, var: Variable) -> str:
        """Determina la descripción del valor para variables numéricas o continuas."""
        t = var.qtype.split()[0].lower()
        appearance = (var.appearance or "").lower()

        if t in {"integer", "int"}:
            return "Valor numérico entero"
        if t == "decimal":
            return "Valor numérico decimal"
        if t in {"text", "string"}:
            return "Texto alfanumérico libre"
        if t in {"date", "today"}:
            if "month-year" in appearance:
                return "Fecha en formato AAAA-MM (mes y año)"
            if "year" in appearance:
                return "Año en formato AAAA"
            return "Fecha en formato AAAA-MM-DD"
        if t == "time":
            return "Hora en formato HH:MM"
        if t in {"datetime", "start", "end"}:
            return "Fecha y hora en formato ISO"
        if t == "geopoint":
            return "Coordenadas GPS (Latitud, Longitud, Altitud, Precisión)"
        if t == "calculate":
            calc_info = f": {var.calculation}" if var.calculation else ""
            return f"Variable calculada internamente{calc_info}"
        if var.role == "metadata":
            return "Valor registrado automáticamente por el sistema"
        return "Respuesta continua / registro abierto"

    def _build_value_rows(
        self, var: Variable, catalogue_names: dict[str, str]
    ) -> tuple[list[tuple[Any, str]], str | None]:
        """Construye las filas (valor, etiqueta) y devuelve nombre de hoja catálogo si enlaza."""
        cat_lookup_key = var.catalogue_key or var.choice_list
        if cat_lookup_key and cat_lookup_key in catalogue_names:
            # Solo enlazar al catálogo si no fue reducido a lista corta por choice_filter
            if not var.choices or var.catalogue_key:
                cat_sheet = catalogue_names[cat_lookup_key]
                return [
                    ("...", f"Código(s) según clasificador (Ver hoja '{cat_sheet}')")
                ], cat_sheet

        if var.is_dynamic_list:
            src = var.dynamic_source or "bloque repetitivo"
            return [
                ("...", f"Lista dinámica generada desde el formulario (variable '{src}')")
            ], None

        if var.choices:
            values_labels: list[tuple[Any, str]] = [(c.name, c.label) for c in var.choices]
            if var.has_other:
                values_labels.append(("other", "Otro/a (especificar)"))
            if self.na_code != "none" and var.has_skip:
                if self.na_code == "0":
                    if _has_zero_code(var):
                        values_labels.append(
                            ("Blanco / NA", "No corresponde / No aplica (código 0 en uso)")
                        )
                    else:
                        values_labels.append((0, "No corresponde / No aplica"))
                elif self.na_code == "blanco":
                    values_labels.append(("Blanco / NA", "No corresponde / No aplica"))
            return values_labels, None

        if var.is_external:
            return [
                (
                    "...",
                    f"Opciones provistas externamente ({var.choice_list or 'archivo CSV'})",
                )
            ], None

        return [("...", self._get_continuous_description(var))], None

    def _write_variable(
        self,
        ws: Any,
        var: Variable,
        current_row: int,
        catalogue_names: dict[str, str],
    ) -> int:
        """Escribe una variable y sus opciones con combinaciones verticales y altura dinámica."""
        values_labels, linked_cat_sheet = self._build_value_rows(var, catalogue_names)
        n_rows = len(values_labels)
        start_row = current_row
        end_row = current_row + n_rows - 1

        if self.profile == "indec":
            type_str = format_variable_type(var)
            rules_str = format_rules_column(var)
            notes_str = format_notes_column(var)
            merged_cells_spec = [
                (1, var.name, self.col_widths["A"], self.align_left, self.var_name_font),
                (2, type_str, self.col_widths["B"], self.align_left, self.data_font),
                (3, var.label, self.col_widths["C"], self.align_left, self.data_font),
                (6, var.universe, self.col_widths["F"], self.align_left, self.data_font),
                (7, rules_str, self.col_widths["G"], self.align_left, self.data_font),
                (8, notes_str, self.col_widths["H"], self.align_left, self.data_font),
            ]
            val_col, lbl_col = 4, 5
            val_w, lbl_w = self.col_widths["D"], self.col_widths["E"]
        else:
            merged_cells_spec = [
                (1, var.name, self.col_widths["A"], self.align_left, self.var_name_font),
                (2, var.label, self.col_widths["B"], self.align_left, self.data_font),
                (5, var.universe, self.col_widths["E"], self.align_left, self.data_font),
            ]
            val_col, lbl_col = 3, 4
            val_w, lbl_w = self.col_widths["C"], self.col_widths["D"]

        # Calcular altura mínima total requerida por las columnas combinadas verticalmente
        merged_total_height = estimate_row_height(
            [(text, width) for _, text, width, _, _ in merged_cells_spec]
        )

        row_heights: list[float] = []
        for idx, (val, val_lbl) in enumerate(values_labels):
            r = start_row + idx
            row_h = estimate_row_height([(val, val_w), (val_lbl, lbl_w)])
            row_heights.append(row_h)

            for col_idx, text, _, align, font in merged_cells_spec:
                cell = ws.cell(row=r, column=col_idx, value=text if idx == 0 else None)
                cell.font = font
                cell.border = self.data_border
                cell.alignment = align

            c_val = ws.cell(row=r, column=val_col, value=val)
            c_val.font = self.data_font
            c_val.border = self.data_border
            c_val.alignment = self.align_center

            c_val_lbl = ws.cell(row=r, column=lbl_col, value=val_lbl)
            c_val_lbl.border = self.data_border
            c_val_lbl.alignment = self.align_left
            if linked_cat_sheet and idx == 0:
                c_val_lbl.hyperlink = f"#'{linked_cat_sheet}'!A1"
                c_val_lbl.font = self.link_font
            else:
                c_val_lbl.font = self.data_font

        # Distribuir altura extra si el bloque combinado necesita más alto que la suma de filas
        total_current = sum(row_heights)
        if merged_total_height > total_current:
            extra_per_row = (merged_total_height - total_current) / n_rows
            row_heights = [h + extra_per_row for h in row_heights]

        for idx, h in enumerate(row_heights):
            ws.row_dimensions[start_row + idx].height = round(h, 1)

        if n_rows > 1:
            for col_idx, _, _, _, _ in merged_cells_spec:
                ws.merge_cells(
                    start_row=start_row,
                    start_column=col_idx,
                    end_row=end_row,
                    end_column=col_idx,
                )

        return end_row + 1

    def _setup_catalogue_sheet(self, ws: Any, cat: CatalogueSheet) -> None:
        """Formatea y rellena una hoja complementaria de catálogo."""
        ws.views.sheetView[0].showGridLines = True
        ncols = max(1, len(cat.headers))

        header_row = 1
        if self.profile == "indec":
            ws.row_dimensions[1].height = 24
            if ncols > 1:
                ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols - 1)
            for col in range(1, ncols + 1):
                c = ws.cell(row=1, column=col)
                c.fill = self.banner_fill
                c.border = self.data_border
            c_title = ws.cell(row=1, column=1, value=cat.title)
            c_title.font = self.subtitle_font
            c_title.alignment = self.align_section
            if ncols > 1:
                c_back = ws.cell(row=1, column=ncols, value="← Volver a Portada")
                c_back.hyperlink = "#'Portada'!A1"
                c_back.font = self.link_font
                c_back.alignment = self.align_right
            header_row = 2

        ws.row_dimensions[header_row].height = 28
        for col_idx, h_text in enumerate(cat.headers, start=1):
            cell = ws.cell(row=header_row, column=col_idx, value=h_text)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.alignment = self.align_header
            cell.border = self.data_border

        # Calcular anchos automáticos antes de estimar alturas
        col_widths: list[float] = []
        for col_idx in range(1, ncols + 1):
            sample_vals = [cat.headers[col_idx - 1]] + [
                row_vals[col_idx - 1]
                for row_vals in cat.rows[:100]
                if col_idx - 1 < len(row_vals)
            ]
            max_len = max((len(str(v or "")) for v in sample_vals), default=10)
            w = float(max(14, min(50, max_len + 4)))
            col_widths.append(w)
            ws.column_dimensions[get_column_letter(col_idx)].width = w

        r = header_row + 1
        for row_vals in cat.rows:
            ws.row_dimensions[r].height = round(
                estimate_row_height(
                    [
                        (val, col_widths[idx])
                        for idx, val in enumerate(row_vals)
                        if idx < len(col_widths)
                    ]
                ),
                1,
            )
            for col_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r, column=col_idx, value=val)
                cell.font = self.data_font
                cell.border = self.data_border
                cell.alignment = self.align_center if col_idx == 1 else self.align_left
            r += 1

        ws.freeze_panes = f"A{header_row + 1}"
        self._configure_print(ws, header_row=header_row)

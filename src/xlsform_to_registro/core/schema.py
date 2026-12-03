from dataclasses import dataclass, field
from typing import Any


@dataclass
class Choice:
    """Representa una opción de respuesta proveniente de la hoja choices."""

    name: Any
    label: str
    extra_cols: dict[str, Any] = field(default_factory=dict)


@dataclass
class Variable:
    """Representa una variable (pregunta) del formulario."""

    name: str
    qtype: str
    label: str
    relevant: str | None = None
    universe: str = ""
    choice_list: str | None = None
    choices: list[Choice] = field(default_factory=list)
    has_other: bool = False
    is_external: bool = False
    calculation: str | None = None
    hint: str | None = None
    required: bool = False
    constraint: str | None = None
    constraint_message: str | None = None
    appearance: str | None = None
    choice_filter: str | None = None
    has_skip: bool = False
    is_dynamic_list: bool = False
    dynamic_source: str | None = None
    role: str = "question"
    catalogue_key: str | None = None
    notes: list[str] = field(default_factory=list)


@dataclass
class Section:
    """Representa una sección temática derivada de begin_group."""

    name: str
    title: str
    variables: list[Variable] = field(default_factory=list)
    is_derived: bool = False


@dataclass
class EntitySheet:
    """Representa una tabla/entidad (hoja principal o repeat)."""

    name: str
    title: str
    is_repeat: bool = False
    sections: list[Section] = field(default_factory=list)
    parent_sheet: str | None = None
    repeat_relevant: str | None = None
    universe: str = "Total de registros"
    join_key_parent: str | None = None
    join_key_local: str | None = None


@dataclass
class CatalogueSheet:
    """Representa una hoja complementaria para listas de opciones extensas."""

    sheet_name: str
    list_name: str
    title: str
    headers: list[str]
    rows: list[list[Any]]
    catalogue_key: str | None = None


@dataclass
class FormMetadata:
    """Metadatos generales del formulario provenientes de settings y changelog."""

    form_id: str = ""
    form_title: str = ""
    version: str = ""
    default_language: str = ""
    changelog_headers: list[str] = field(default_factory=list)
    changelog_rows: list[list[Any]] = field(default_factory=list)

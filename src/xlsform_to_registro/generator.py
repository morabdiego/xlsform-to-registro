import os

import openpyxl

from .core.parser import XLSFormParser
from .core.schema import CatalogueSheet, EntitySheet, FormMetadata
from .exporters.excel_styler import ExcelStyler

DEFAULT_HEADER_COLORS = {
    "classic": "333399",
    "indec": "1F4E78",
}


class XLSFormToRegistro:
    """
    Clase principal para transformar un formulario XLSForm en un
    Diseño de Registro institucional en Excel.
    """

    def __init__(
        self,
        xlsform_path: str,
        lang: str | None = None,
        header_color: str | None = None,
        include_calculate: bool = False,
        calculate_mode: str | None = None,
        include_notes: bool = False,
        include_metadata: bool = False,
        catalogue_threshold: int = 30,
        main_sheet_name: str | None = None,
        add_not_applicable_code: bool = True,
        na_code: str | None = None,
        profile: str = "classic",
        custom_replacements: dict[str, str] | None = None,
    ):
        self.xlsform_path = xlsform_path
        self.lang = lang
        self.profile = profile.strip().lower()
        self.header_color = header_color or DEFAULT_HEADER_COLORS.get(self.profile, "333399")
        self.include_calculate = include_calculate
        self.calculate_mode = calculate_mode
        self.include_notes = include_notes
        self.include_metadata = include_metadata
        self.catalogue_threshold = catalogue_threshold
        self.main_sheet_name = main_sheet_name
        self.add_not_applicable_code = add_not_applicable_code
        self.na_code = na_code
        self.custom_replacements = custom_replacements or {}

        self.parser = XLSFormParser(
            filepath=self.xlsform_path,
            lang=self.lang,
            include_calculate=self.include_calculate,
            calculate_mode=self.calculate_mode,
            include_notes=self.include_notes,
            include_metadata=self.include_metadata,
            catalogue_threshold=self.catalogue_threshold,
            main_sheet_name=self.main_sheet_name,
            custom_replacements=self.custom_replacements,
        )

        self.styler = ExcelStyler(
            header_color=self.header_color,
            add_not_applicable_code=self.add_not_applicable_code,
            na_code=self.na_code,
            profile=self.profile,
        )

        self.entity_sheets: list[EntitySheet] = []
        self.catalogue_sheets: list[CatalogueSheet] = []
        self.metadata: FormMetadata = FormMetadata()
        self._parsed = False

    def parse(self) -> None:
        """Parsea el XLSForm y almacena la estructura lógica."""
        self.entity_sheets, self.catalogue_sheets = self.parser.parse()
        self.metadata = self.parser.metadata
        self._parsed = True

    def build_workbook(self) -> openpyxl.Workbook:
        """Construye el Workbook de openpyxl."""
        if not self._parsed:
            self.parse()
        return self.styler.create_workbook(
            self.entity_sheets, self.catalogue_sheets, metadata=self.metadata
        )

    def to_excel(self, output_path: str) -> str:
        """Genera y guarda el archivo Excel en la ruta especificada."""
        dir_name = os.path.dirname(os.path.abspath(output_path))
        if dir_name:
            os.makedirs(dir_name, exist_ok=True)
        wb = self.build_workbook()
        wb.save(output_path)
        return output_path

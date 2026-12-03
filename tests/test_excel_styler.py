import os
import tempfile
import unittest

import openpyxl

from tests.helpers import write_xlsform
from xlsform_to_registro import XLSFormToRegistro
from xlsform_to_registro.exporters.excel_styler import (
    estimate_row_height,
    lighten_hex_color,
    sanitize_sheet_name,
)


class TestExcelStyler(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.xlsx = os.path.join(self.tmpdir.name, "encuesta.xlsx")

        large_choices = [
            {"list_name": "municipios", "name": f"m_{i}", "label": f"Municipio {i}"}
            for i in range(1, 36)
        ]
        write_xlsform(
            self.xlsx,
            survey_rows=[
                {"type": "begin_group", "name": "g1", "label": "Bloque 1"},
                {
                    "type": "select_one si_no_cero",
                    "name": "tiene_deuda",
                    "label": "¿El hogar tiene actualmente deudas pendientes de pago con alguna entidad financiera o familiar?",
                    "required": "yes",
                    "hint": "Incluya préstamos formales e informales.",
                },
                {
                    "type": "select_one si_no_cero",
                    "name": "tiene_atraso",
                    "label": "¿Tuvo atrasos en los últimos 3 meses?",
                    "relevant": "${tiene_deuda} = '1'",
                },
                {
                    "type": "select_one si_no_sin_cero",
                    "name": "acepta_plan",
                    "label": "¿Aceptaría un plan de pagos?",
                    "relevant": "${tiene_atraso} = '1'",
                },
                {
                    "type": "date",
                    "name": "mes_inicio",
                    "label": "Mes y año de inicio",
                    "appearance": "month-year",
                },
                {
                    "type": "select_one municipios",
                    "name": "municipio",
                    "label": "Municipio de residencia",
                },
                {
                    "type": "calculate",
                    "name": "d_saldo",
                    "label": "Saldo adeudado consolidado",
                    "calculation": "${tiene_deuda} * 100",
                },
                {"type": "end_group"},
                {
                    "type": "begin_repeat",
                    "name": "rep_deudas",
                    "label": "Detalle de deudas",
                    "relevant": "${tiene_deuda} = '1'",
                },
                {
                    "type": "integer",
                    "name": "monto_cuota",
                    "label": "Monto mensual de la cuota",
                    "constraint": ". > 0",
                    "required": "yes",
                },
                {"type": "end_repeat"},
            ],
            choices_rows=[
                {"list_name": "si_no_cero", "name": 0, "label": "No"},
                {"list_name": "si_no_cero", "name": 1, "label": "Sí"},
                {"list_name": "si_no_sin_cero", "name": 1, "label": "Sí"},
                {"list_name": "si_no_sin_cero", "name": 2, "label": "No"},
                *large_choices,
            ],
            settings_rows=[
                {
                    "form_id": "encuesta_hogar",
                    "form_title": "Encuesta de Hogares v2",
                    "version": "2.0",
                    "default_language": "es",
                }
            ],
            changelog_rows=[
                {"version": "2.0", "fecha": "2026-12-03", "nota": "Versión inicial v2"}
            ],
        )

    def tearDown(self):
        self.tmpdir.cleanup()

    def test_helpers_color_sheet_name_and_height(self):
        self.assertEqual(lighten_hex_color("1F4E78", 0.8), "D2DBE4")
        used: set[str] = set()
        s1 = sanitize_sheet_name("catalogo:muy/largo*con?caracteres[12345]", used)
        s2 = sanitize_sheet_name("catalogo:muy/largo*con?caracteres[12345]", used)
        self.assertLessEqual(len(s1), 31)
        self.assertNotEqual(s1, s2)
        self.assertGreater(
            estimate_row_height([("Texto muy largo " * 15, 25.0)]),
            20.0,
        )

    def test_classic_profile_keeps_5_columns_and_fixes_b6_b7(self):
        out = os.path.join(self.tmpdir.name, "out_classic.xlsx")
        conv = XLSFormToRegistro(self.xlsx, profile="classic")
        conv.to_excel(out)

        wb = openpyxl.load_workbook(out)
        try:
            self.assertNotIn("Portada", wb.sheetnames)
            ws = wb["encuesta_hogar"]
            headers = [ws.cell(1, c).value for c in range(1, 6)]
            self.assertEqual(
                headers,
                [
                    "Nombre de la variable",
                    "Etiqueta de la variable",
                    "Valor",
                    "Etiqueta de valor",
                    "Universo de referencia",
                ],
            )
            self.assertEqual(ws.freeze_panes, "A2")
            self.assertEqual(ws.print_title_rows, "$1:$1")

            # Verificar que tiene_atraso (que ya tiene código 0) NO duplica el 0 (B6)
            atraso_vals = []
            plan_vals = []
            cat_hyperlink = None
            long_label_height = 0.0
            for r in range(2, ws.max_row + 1):
                vname = ws.cell(r, 1).value
                if vname == "tiene_deuda":
                    long_label_height = ws.row_dimensions[r].height or 0.0
                if vname == "tiene_atraso":
                    # Leer sus 3 filas de valores
                    atraso_vals = [ws.cell(r + i, 3).value for i in range(3)]
                if vname == "acepta_plan":
                    plan_vals = [ws.cell(r + i, 3).value for i in range(3)]
                if vname == "municipio":
                    cat_hyperlink = ws.cell(r, 4).hyperlink

            self.assertEqual(atraso_vals, [0, 1, "Blanco / NA"])
            self.assertEqual(plan_vals, [1, 2, 0])
            self.assertIsNotNone(cat_hyperlink)
            self.assertIn("catalogo_municipios", cat_hyperlink.target)
            self.assertGreater(long_label_height, 20.0)
        finally:
            wb.close()

    def test_indec_profile_generates_portada_8_columns_and_links(self):
        out = os.path.join(self.tmpdir.name, "out_indec.xlsx")
        conv = XLSFormToRegistro(
            self.xlsx,
            profile="indec",
            calculate_mode="derived",
            na_code="blanco",
        )
        conv.to_excel(out)

        wb = openpyxl.load_workbook(out)
        try:
            self.assertEqual(wb.sheetnames[0], "Portada")
            ws_p = wb["Portada"]
            portada_texts = [
                str(ws_p.cell(r, c).value or "")
                for r in range(1, ws_p.max_row + 1)
                for c in range(1, 7)
            ]
            joined_portada = " ".join(portada_texts)
            self.assertIn("Encuesta de Hogares v2", joined_portada)
            self.assertIn("_submission__uuid ↔ _uuid", joined_portada)
            self.assertIn("Versión inicial v2", joined_portada)

            ws = wb["encuesta_hogar"]
            self.assertEqual(ws.freeze_panes, "A3")
            headers = [ws.cell(2, c).value for c in range(1, 9)]
            self.assertEqual(
                headers,
                [
                    "Nombre de la variable",
                    "Tipo / Formato",
                    "Etiqueta de la variable",
                    "Valor",
                    "Etiqueta de valor",
                    "Universo de referencia",
                    "Reglas / Validación",
                    "Observaciones / Notas",
                ],
            )
            # Enlace de regreso a Portada en fila 1
            self.assertEqual(ws.cell(1, 8).hyperlink.target, "#'Portada'!A1")

            # Verificar formato month-year y sección de variables derivadas
            found_month_year = False
            found_derived_sec = False
            for r in range(3, ws.max_row + 1):
                if ws.cell(r, 1).value == "mes_inicio":
                    self.assertEqual(ws.cell(r, 2).value, "Fecha (AAAA-MM)")
                    found_month_year = True
                if ws.cell(r, 1).value == "Variables derivadas / construidas":
                    found_derived_sec = True
            self.assertTrue(found_month_year)
            self.assertTrue(found_derived_sec)
        finally:
            wb.close()


if __name__ == "__main__":
    unittest.main()

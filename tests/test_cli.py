import os
import subprocess
import sys
import tempfile
import unittest

import openpyxl

from tests.helpers import write_xlsform


class TestCLI(unittest.TestCase):
    def test_cli_help(self):
        res = subprocess.run(
            [sys.executable, "-m", "xlsform_to_registro", "--help"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(res.returncode, 0)
        self.assertIn("Generador", res.stdout)
        self.assertIn("--profile", res.stdout)
        self.assertIn("--calculate-mode", res.stdout)
        self.assertIn("--na-code", res.stdout)

    def test_cli_end_to_end_indec_and_main_sheet_name(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            in_xlsx = os.path.join(tmpdir, "form.xlsx")
            out_xlsx = os.path.join(tmpdir, "registro.xlsx")
            write_xlsform(
                in_xlsx,
                survey_rows=[
                    {"type": "integer", "name": "edad", "label": "Edad", "required": "yes"}
                ],
                settings_rows=[{"form_id": "id_original", "form_title": "Mi Encuesta"}],
            )
            res = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "xlsform_to_registro",
                    in_xlsx,
                    "-o",
                    out_xlsx,
                    "--profile",
                    "indec",
                    "--main-sheet-name",
                    "base_custom",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(res.returncode, 0, msg=res.stderr)
            self.assertTrue(os.path.exists(out_xlsx))

            wb = openpyxl.load_workbook(out_xlsx)
            try:
                self.assertEqual(wb.sheetnames, ["Portada", "base_custom"])
            finally:
                wb.close()


if __name__ == "__main__":
    unittest.main()

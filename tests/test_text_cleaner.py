import unittest

from xlsform_to_registro.core.text_cleaner import (
    clean_html,
    clean_label,
    clean_markdown,
    clean_text_placeholders,
)


class TestTextCleaner(unittest.TestCase):
    def test_clean_html_strips_tags_and_breaks(self):
        raw = "<b>¿Cuál es el ingreso?</b><br/>Indique monto <i>mensual</i>"
        self.assertEqual(clean_html(raw), "¿Cuál es el ingreso? Indique monto mensual")

    def test_clean_markdown_strips_emphasis_without_breaking_identifiers_or_math(self):
        raw = "**Importante:** registre *monto* para `d_saldo_total` (2 * 3 = 6) y var_uno_dos"
        cleaned = clean_markdown(raw)
        self.assertEqual(
            cleaned,
            "Importante: registre monto para d_saldo_total (2 * 3 = 6) y var_uno_dos",
        )

    def test_clean_markdown_strips_heading_prefix(self):
        self.assertEqual(clean_markdown("## Sección 2: Deudas"), "Sección 2: Deudas")

    def test_clean_placeholders_default_and_custom(self):
        text = "¿Cuántos años tiene ${nombre} en ${entidad}?"
        self.assertEqual(
            clean_text_placeholders(text, {"entidad": "el banco"}),
            "¿Cuántos años tiene la persona entrevistada en el banco?",
        )
        self.assertEqual(clean_text_placeholders("${otro_campo}"), "[otro_campo]")

    def test_clean_label_end_to_end(self):
        raw = "  **¿Cuánto pagó** <b>${nombre}</b>?<br>  *Solo capital*  "
        self.assertEqual(
            clean_label(raw),
            "¿Cuánto pagó la persona entrevistada? Solo capital",
        )


if __name__ == "__main__":
    unittest.main()

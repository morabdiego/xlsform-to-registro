import unittest

from xlsform_to_registro.core.choice_filter import (
    filter_choices,
    parse_dynamic_list_ref,
)
from xlsform_to_registro.core.schema import Choice


class TestChoiceFilter(unittest.TestCase):
    def setUp(self):
        self.choices = [
            Choice(name="bna", label="Banco Nación", extra_cols={"tipo": "banco", "tags": "publico tarjeta"}),
            Choice(name="galicia", label="Banco Galicia", extra_cols={"tipo": "banco", "tags": "privado tarjeta"}),
            Choice(name="mp", label="Mercado Pago", extra_cols={"tipo": "billetera", "tags": "fintech"}),
            Choice(name="naranja", label="Naranja X", extra_cols={"tipo": "tarjeta", "tags": "fintech tarjeta"}),
        ]

    def test_parse_dynamic_list_ref(self):
        self.assertEqual(parse_dynamic_list_ref("${p_etiqueta}"), "p_etiqueta")
        self.assertIsNone(parse_dynamic_list_ref("entidades_catalogo"))
        self.assertIsNone(parse_dynamic_list_ref(None))

    def test_static_equality_filter(self):
        filtered, note, applied = filter_choices(self.choices, "tipo = 'banco'")
        self.assertTrue(applied)
        self.assertEqual([c.name for c in filtered], ["bna", "galicia"])
        self.assertIn("tipo = 'banco'", note or "")

    def test_static_selected_and_not_equal(self):
        filtered, _, applied = filter_choices(
            self.choices, "selected(tags, 'tarjeta') and tipo != 'tarjeta'"
        )
        self.assertTrue(applied)
        self.assertEqual([c.name for c in filtered], ["bna", "galicia"])

    def test_dynamic_filter_preserves_choices_and_adds_note(self):
        filtered, note, applied = filter_choices(self.choices, "tipo = ${tipo_entidad}")
        self.assertFalse(applied)
        self.assertEqual(len(filtered), 4)
        self.assertIn("Filtrado dinámicamente", note or "")
        self.assertIn("tipo_entidad", note or "")

    def test_mixed_static_and_dynamic_filter(self):
        filtered, note, applied = filter_choices(
            self.choices, "tipo = 'banco' and tags = ${subtipo}"
        )
        self.assertTrue(applied)
        self.assertEqual([c.name for c in filtered], ["bna", "galicia"])
        self.assertIn("subtipo", note or "")


if __name__ == "__main__":
    unittest.main()

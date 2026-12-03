import unittest

from xlsform_to_registro.core.relevant_parser import (
    is_always_false,
    parse_constraint,
    parse_relevant_to_universe,
    translate_constraint_expr,
)
from xlsform_to_registro.core.schema import Choice


class TestRelevantParser(unittest.TestCase):
    def setUp(self):
        self.choices_by_list = {
            "cond_act": [
                Choice(name=1, label="Ocupado/a"),
                Choice(name=2, label="Desocupado/a"),
                Choice(name=3, label="Inactivo/a"),
            ],
            "tipo_deuda": [
                Choice(name=1, label="Banco"),
                Choice(name=6, label="Familiar"),
                Choice(name=7, label="Fiado"),
            ],
        }
        self.var_to_list = {
            "condicion_actividad": "cond_act",
            "d_tipo": "tipo_deuda",
        }

    def test_preserves_less_or_equal_and_greater_or_equal(self):
        res = parse_relevant_to_universe("${edad} >= 18 and ${edad} <= 65")
        self.assertEqual(res, "edad >= 18 y edad <= 65")
        self.assertNotIn("< =", res)
        self.assertNotIn("> =", res)

    def test_semantic_equality_lookup(self):
        res = parse_relevant_to_universe(
            "${condicion_actividad} = '1'",
            choices_by_list=self.choices_by_list,
            var_to_list=self.var_to_list,
        )
        self.assertEqual(res, "condicion_actividad = 1 (Ocupado/a)")

    def test_allowlist_selected_and_negation(self):
        res = parse_relevant_to_universe(
            "selected('1 6 7', ${d_tipo})",
            choices_by_list=self.choices_by_list,
            var_to_list=self.var_to_list,
        )
        self.assertEqual(res, "d_tipo en {1 (Banco), 6 (Familiar), 7 (Fiado)}")

        neg = parse_relevant_to_universe(
            "not(selected('6 7', ${d_tipo}))",
            choices_by_list=self.choices_by_list,
            var_to_list=self.var_to_list,
        )
        self.assertEqual(neg, "d_tipo no está en {6 (Familiar), 7 (Fiado)}")

    def test_standard_selected_and_not_selected(self):
        res = parse_relevant_to_universe(
            "selected(${d_tipo}, '1') and not(selected(${d_tipo}, '6'))",
            choices_by_list=self.choices_by_list,
            var_to_list=self.var_to_list,
        )
        self.assertEqual(res, "d_tipo incluye 1 (Banco) y d_tipo no incluye 6 (Familiar)")

    def test_emptiness_and_count_selected_and_contains(self):
        self.assertEqual(
            parse_relevant_to_universe("${otro} != ''"),
            "otro tiene respuesta",
        )
        self.assertEqual(
            parse_relevant_to_universe("${otro} = ''"),
            "otro está vacío",
        )
        self.assertEqual(
            parse_relevant_to_universe("count-selected(${fuentes}) > 0"),
            "cantidad seleccionada en fuentes > 0",
        )
        self.assertEqual(
            parse_relevant_to_universe("contains(${obs}, 'urgente')"),
            "obs contiene 'urgente'",
        )

    def test_is_always_false(self):
        self.assertTrue(is_always_false("false()"))
        self.assertTrue(is_always_false(" FALSE() "))
        self.assertTrue(is_always_false("0"))
        self.assertFalse(is_always_false("${x} = 0"))

    def test_translate_constraint_expr_and_message(self):
        self.assertEqual(
            translate_constraint_expr(". >= 0 and . <= 120"),
            "Valor entre 0 y 120",
        )
        self.assertEqual(
            translate_constraint_expr("not(selected(., '99')) or count-selected(.) = 1"),
            "Opción '99' excluyente (no combinable con otras)",
        )
        self.assertEqual(
            parse_constraint(". >= 0", "**Debe ser mayor o igual a 0**"),
            "Debe ser mayor o igual a 0",
        )


if __name__ == "__main__":
    unittest.main()

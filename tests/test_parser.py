import os
import tempfile
import unittest

from tests.helpers import write_xlsform
from xlsform_to_registro.core.parser import XLSFormParser, is_derived_calculate


class TestXLSFormParser(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.xlsx = os.path.join(self.tmpdir.name, "sample.xlsx")
        write_xlsform(
            self.xlsx,
            survey_rows=[
                {"type": "start", "name": "start"},
                {"type": "deviceid", "name": "deviceid"},
                {"type": "begin_group", "name": "g_ident", "label": "Identificación"},
                {
                    "type": "select_one cond_act",
                    "name": "condicion_actividad",
                    "label": "**Condición** de actividad",
                    "required": "yes",
                },
                {
                    "type": "integer",
                    "name": "edad",
                    "label": "Edad en años",
                    "constraint": ". >= 0 and . <= 120",
                    "constraint_message": "Ingrese una edad válida",
                },
                {
                    "type": "acknowledge",
                    "name": "ack_edad",
                    "label": "Confirme si la persona supera los 100 años",
                    "relevant": "${edad} > 100",
                },
                {
                    "type": "integer",
                    "name": "helper_oculto",
                    "label": "No debe salir",
                    "relevant": "false()",
                },
                {
                    "type": "select_one entidades",
                    "name": "banco_principal",
                    "label": "Banco principal",
                    "choice_filter": "tipo = 'banco'",
                },
                {
                    "type": "select_one ${p_etiqueta}",
                    "name": "titular_deuda",
                    "label": "¿Quién es titular?",
                },
                {
                    "type": "calculate",
                    "name": "tok_aux",
                    "calculation": "concat(${edad}, '_x')",
                },
                {
                    "type": "calculate",
                    "name": "d_saldo",
                    "label": "Saldo adeudado canónico",
                    "calculation": "${edad} * 10",
                },
                {"type": "end_group"},
                {
                    "type": "begin_repeat",
                    "name": "repeat_trabajos",
                    "label": "Trabajos",
                    "relevant": "${condicion_actividad} = '1'",
                },
                {
                    "type": "integer",
                    "name": "ingreso_lab",
                    "label": "Ingreso laboral mensual",
                    "relevant": "${edad} >= 14",
                },
                {"type": "end_repeat"},
            ],
            choices_rows=[
                {"list_name": "cond_act", "name": 1, "label": "Ocupado/a"},
                {"list_name": "cond_act", "name": 2, "label": "Desocupado/a"},
                {"list_name": "entidades", "name": "bna", "label": "Banco Nación", "tipo": "banco"},
                {"list_name": "entidades", "name": "galicia", "label": "Banco Galicia", "tipo": "banco"},
                {"list_name": "entidades", "name": "mp", "label": "Mercado Pago", "tipo": "billetera"},
            ],
            settings_rows=[
                {
                    "form_id": "encuesta_demo",
                    "form_title": "Encuesta Demo Hogares",
                    "version": "2.6",
                    "default_language": "es",
                }
            ],
            changelog_rows=[
                {"version": "2.6", "fecha": "2026-12-01", "cambio": "Homogeneización de deudas"}
            ],
        )

    def tearDown(self):
        self.tmpdir.cleanup()

    def test_explicit_main_sheet_name_overrides_settings(self):
        parser = XLSFormParser(self.xlsx, main_sheet_name="mi_base_custom")
        entities, _ = parser.parse()
        self.assertEqual(entities[0].name, "mi_base_custom")

        parser_default = XLSFormParser(self.xlsx)
        entities_def, _ = parser_default.parse()
        self.assertEqual(entities_def[0].name, "encuesta_demo")

    def test_repeat_relevant_propagates_to_child_variables(self):
        parser = XLSFormParser(self.xlsx)
        entities, _ = parser.parse()
        rep = [e for e in entities if e.name == "repeat_trabajos"][0]
        self.assertEqual(rep.parent_sheet, "encuesta_demo")
        self.assertEqual(rep.join_key_parent, "_uuid")
        self.assertEqual(rep.join_key_local, "_submission__uuid")
        self.assertEqual(rep.universe, "condicion_actividad = 1 (Ocupado/a)")

        var_ing = rep.sections[0].variables[0]
        self.assertTrue(var_ing.has_skip)
        self.assertEqual(
            var_ing.universe,
            "condicion_actividad = 1 (Ocupado/a) y edad >= 14",
        )

    def test_filters_false_acknowledge_and_system_metadata(self):
        parser = XLSFormParser(self.xlsx)
        entities, _ = parser.parse()
        all_vars = {v.name: v for s in entities[0].sections for v in s.variables}

        self.assertNotIn("helper_oculto", all_vars)
        self.assertNotIn("ack_edad", all_vars)
        self.assertNotIn("start", all_vars)
        self.assertNotIn("deviceid", all_vars)
        self.assertIn("Alerta en campo: Confirme si la persona supera los 100 años", all_vars["edad"].notes)

    def test_include_metadata_emits_spanish_labels(self):
        parser = XLSFormParser(self.xlsx, include_metadata=True)
        entities, _ = parser.parse()
        all_vars = {v.name: v for s in entities[0].sections for v in s.variables}
        self.assertIn("start", all_vars)
        self.assertEqual(all_vars["start"].role, "metadata")
        self.assertIn("inicio", all_vars["start"].label.lower())

    def test_choice_filter_and_dynamic_list_ref(self):
        parser = XLSFormParser(self.xlsx)
        entities, _ = parser.parse()
        all_vars = {v.name: v for s in entities[0].sections for v in s.variables}

        banco = all_vars["banco_principal"]
        self.assertEqual([c.name for c in banco.choices], ["bna", "galicia"])
        self.assertFalse(banco.is_external)

        titular = all_vars["titular_deuda"]
        self.assertTrue(titular.is_dynamic_list)
        self.assertEqual(titular.dynamic_source, "p_etiqueta")
        self.assertFalse(titular.is_external)

    def test_calculate_mode_derived_excludes_plumbing_and_creates_section(self):
        self.assertFalse(is_derived_calculate("tok_aux", "", ""))
        self.assertFalse(is_derived_calculate("d_monto_pregunta", "Pregunta", ""))
        self.assertTrue(is_derived_calculate("d_saldo", "Saldo adeudado", ""))

        parser = XLSFormParser(self.xlsx, calculate_mode="derived")
        entities, _ = parser.parse()
        main_sections = entities[0].sections
        derived_sec = [s for s in main_sections if s.is_derived]
        self.assertEqual(len(derived_sec), 1)
        derived_names = [v.name for v in derived_sec[0].variables]
        self.assertEqual(derived_names, ["d_saldo"])
        self.assertNotIn("tok_aux", derived_names)

    def test_metadata_and_changelog_loaded(self):
        parser = XLSFormParser(self.xlsx)
        parser.parse()
        self.assertEqual(parser.metadata.form_id, "encuesta_demo")
        self.assertEqual(parser.metadata.version, "2.6")
        self.assertEqual(len(parser.metadata.changelog_rows), 1)


if __name__ == "__main__":
    unittest.main()

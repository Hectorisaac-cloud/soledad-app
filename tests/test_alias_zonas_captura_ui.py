# -*- coding: utf-8 -*-
"""Presentation-only zona labels for Captura Paso 1."""
from __future__ import annotations

import ast
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def _load():
    src = (ROOT / "app.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    body = []
    for node in tree.body:
        if isinstance(node, ast.Assign):
            for t in node.targets:
                if isinstance(t, ast.Name) and t.id in {
                    "PREFIJOS_ZONA_CAPTURA",
                    "ETIQUETAS_MACRO_CAPTURA_UI",
                }:
                    body.append(node)
        if isinstance(node, ast.FunctionDef) and node.name == "etiqueta_macro_captura_ui":
            body.append(node)
    mod = ast.Module(body=body, type_ignores=[])
    ast.fix_missing_locations(mod)
    ns: dict = {}
    exec(compile(mod, "alias_zonas.py", "exec"), ns)
    return ns


class AliasZonasCapturaUiTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.h = _load()

    def test_largas_a_sigla(self):
        fn = self.h["etiqueta_macro_captura_ui"]
        self.assertEqual(fn("PS Soledad"), "PS")
        self.assertEqual(fn("PA Aragón"), "PA")
        self.assertEqual(fn("PGA Gallo"), "PGA")

    def test_ya_cortas_iguales(self):
        fn = self.h["etiqueta_macro_captura_ui"]
        self.assertEqual(fn("PSN"), "PSN")
        self.assertEqual(fn("PPB"), "PPB")
        self.assertEqual(fn("PC"), "PC")

    def test_otras_macros_intactas(self):
        fn = self.h["etiqueta_macro_captura_ui"]
        self.assertEqual(fn("AOPS"), "AOPS")
        self.assertEqual(fn("Base PJP4"), "Base PJP4")

    def test_valor_canonico_sigue_en_opciones(self):
        text = (ROOT / "app.py").read_text(encoding="utf-8")
        self.assertIn('"PS Soledad"', text)
        self.assertIn("format_func=etiqueta_macro_captura_ui", text)
        # No se reescribe el catálogo database/ en este cambio
        self.assertIn("def render_selector_ubicacion_captura", text)


if __name__ == "__main__":
    unittest.main()

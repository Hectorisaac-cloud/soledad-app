# -*- coding: utf-8 -*-
"""Helpers for single-OT photographic report from Edición de actividades."""
from __future__ import annotations

import ast
import sys
import unittest
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def _load_nombre_helpers():
    src = (ROOT / "app.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    wanted = {"_slug_nombre_reporte_ot", "nombre_archivo_reporte_fotografico_ot"}
    body = []
    for node in tree.body:
        if isinstance(node, ast.FunctionDef) and node.name in wanted:
            body.append(node)
    mod = ast.Module(body=body, type_ignores=[])
    ast.fix_missing_locations(mod)
    ns = {"re": __import__("re"), "date": date, "datetime": __import__("datetime").datetime}
    # clave_cuadrilla_oficial is used inside nombre_archivo — stub it
    ns["clave_cuadrilla_oficial"] = lambda x: str(x or "").strip()
    exec(compile(mod, "nombre_helpers.py", "exec"), ns)
    return ns


class NombreReporteOtTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.h = _load_nombre_helpers()

    def test_slug_limpia_ubicacion(self):
        slug = self.h["_slug_nombre_reporte_ot"]("Pozo 12 / Norte*")
        self.assertNotIn("/", slug)
        self.assertNotIn("*", slug)
        self.assertTrue(slug)

    def test_nombre_archivo_incluye_fecha_cuad_sec_ubic(self):
        nombre = self.h["nombre_archivo_reporte_fotografico_ot"](
            {
                "fecha": date(2026, 12, 15),
                "cuadrilla": "Mecanico 1",
                "secuencia": 3,
                "ubicacion": "Pozo Alpha",
            }
        )
        self.assertTrue(nombre.startswith("reporte_fotografico_20261215_"))
        self.assertIn("Sec03", nombre)
        self.assertIn("Pozo_Alpha", nombre)
        self.assertNotIn(" ", nombre)


class RutaEdicionTests(unittest.TestCase):
    def test_edicion_llama_descarga_despues_de_guardar(self):
        text = (ROOT / "app.py").read_text(encoding="utf-8")
        idx = text.find("def render_edicion_registro_bitacora")
        self.assertGreater(idx, 0)
        chunk = text[idx : idx + 25000]
        pos_guardar = chunk.find('💾 Guardar Cambios en Bitácora')
        pos_descarga = chunk.find("render_descarga_reporte_fotografico_registro")
        pos_return = chunk.find("if not guardar:")
        self.assertGreater(pos_guardar, 0)
        self.assertGreater(pos_descarga, pos_guardar)
        self.assertGreater(pos_return, pos_descarga)
        self.assertIn("rev_foto_ot_", chunk)
        self.assertIn("def render_descarga_reporte_fotografico_registro", text)
        self.assertIn("Borrar imágenes cargadas", text)  # prior feature still present


if __name__ == "__main__":
    unittest.main()

# -*- coding: utf-8 -*-
"""Prove Eliminar frees slots in the same session-state model the UI uses."""
from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

# Streamlit runs at import — stub before importing app helpers via exec of isolated bits.
st = MagicMock()
st.session_state = {}
sys.modules["streamlit"] = st
sys.modules["streamlit.components"] = MagicMock()
sys.modules["streamlit.components.v1"] = MagicMock()


def _load_helpers():
    """Load only the foto-edicion helpers without executing app startup."""
    import ast

    src = (ROOT / "app.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    wanted = {
        "_clave_foto_edicion",
        "_clave_estado_fotos_registro",
        "_sembrar_fotos_edicion",
        "_fotos_conservadas_edicion",
        "_descartar_foto_guardada_edicion",
        "_descartar_todas_fotos_guardadas_edicion",
        "_idx_desde_form_id",
        "_limpiar_estado_fotos_edicion",
        "_id_archivo_foto_nueva",
        "_nuevas_fotos_efectivas_edicion",
        "limitar_fotos",
        "fotos_vacias",
        "MAX_FOTOS",
    }
    # Pull MAX_FOTOS assignment and helper defs.
    body = []
    for node in tree.body:
        if isinstance(node, ast.Assign):
            for t in node.targets:
                if isinstance(t, ast.Name) and t.id == "MAX_FOTOS":
                    body.append(node)
        if isinstance(node, ast.FunctionDef) and node.name in wanted:
            body.append(node)
    mod = ast.Module(body=body, type_ignores=[])
    ast.fix_missing_locations(mod)
    ns = {
        "st": st,
        "os": os,
        "hashlib": __import__("hashlib"),
        "resolver_ruta_foto": lambda r: r if r and os.path.isfile(str(r)) else "",
        "ruta_foto_persistente": lambda r: str(r or "").replace("\\", "/"),
    }
    exec(compile(mod, "app_helpers.py", "exec"), ns)
    return ns


class SessionDiscardTests(unittest.TestCase):
    def setUp(self):
        st.session_state.clear()
        self.h = _load_helpers()

    def test_eliminar_una_libera_cupo_sin_resembrar(self):
        idx = 42
        rutas = [f"evidencias/foto_{i}.jpg" for i in range(1, 10)]
        self.h["_sembrar_fotos_edicion"]("rev42_0", idx, rutas)
        keep = self.h["_fotos_conservadas_edicion"](idx=idx)
        self.assertEqual(len(keep), 9)
        self.h["_descartar_foto_guardada_edicion"](ruta=rutas[2], idx=idx)
        # Re-call seed as the UI does every rerun — must NOT restore the deleted photo.
        self.h["_sembrar_fotos_edicion"]("rev42_0", idx, rutas)
        keep2 = self.h["_fotos_conservadas_edicion"](idx=idx)
        self.assertEqual(len(keep2), 8)
        self.assertNotIn(rutas[2].replace("\\", "/"), keep2)
        self.assertEqual(9 - len(keep2), 1)

    def test_eliminar_todas(self):
        idx = 7
        rutas = [f"evidencias/foto_{i}.jpg" for i in range(1, 10)]
        self.h["_sembrar_fotos_edicion"]("rev7_0", idx, rutas)
        self.h["_descartar_todas_fotos_guardadas_edicion"](idx=idx)
        self.h["_sembrar_fotos_edicion"]("rev7_0", idx, rutas)
        self.assertEqual(self.h["_fotos_conservadas_edicion"](idx=idx), [])

    def test_ver_change_does_not_wipe_keep(self):
        idx = 3
        rutas = [f"evidencias/foto_{i}.jpg" for i in range(1, 4)]
        self.h["_sembrar_fotos_edicion"]("rev3_0", idx, rutas)
        self.h["_descartar_foto_guardada_edicion"](ruta=rutas[0], idx=idx)
        # Simulate _rev_ver bump → new form_id; seed must still respect keep.
        self.h["_sembrar_fotos_edicion"]("rev3_1", idx, rutas)
        keep = self.h["_fotos_conservadas_edicion"](idx=idx)
        self.assertEqual(len(keep), 2)
        self.assertNotIn(rutas[0].replace("\\", "/"), keep)


if __name__ == "__main__":
    unittest.main()

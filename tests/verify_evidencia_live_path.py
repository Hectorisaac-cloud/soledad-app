# -*- coding: utf-8 -*-
"""Verify the on-disk app.py Edición path exposes remove-chips (not main's old UI)."""
from __future__ import annotations

import ast
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "app.py"


def main() -> int:
    text = APP.read_text(encoding="utf-8")
    ast.parse(text)

    branch = subprocess.check_output(
        ["git", "rev-parse", "--abbrev-ref", "HEAD"],
        cwd=ROOT,
        text=True,
    ).strip()
    commit = subprocess.check_output(
        ["git", "rev-parse", "--short", "HEAD"],
        cwd=ROOT,
        text=True,
    ).strip()

    checks = {
        "has_eliminar_button": 'st.button(\n                            "Eliminar"' in text
        or '"Eliminar"' in text and "rev_ev_eliminar_" in text,
        "has_eliminar_todas": "Eliminar todas las fotos" in text,
        "no_old_replace_warning": "Las nuevas no reemplazan a las guardadas" not in text,
        "no_old_full_caption": "Se conservan al guardar; no se agregan más" not in text,
        "edit_persists_discards": "persistir_fotos_edicion_registro" in text,
        "edit_discards_one": "_descartar_foto_guardada_edicion" in text,
    }

    idx = text.find("def render_edicion_registro_bitacora")
    chunk = text[idx : idx + 16000] if idx >= 0 else ""
    checks["edit_fn_found"] = idx >= 0
    checks["edit_has_eliminar_under_photos"] = (
        'key=f"rev_ev_eliminar_{form_id}_{firma}"' in chunk
        or "rev_ev_eliminar_" in chunk
    )
    checks["edit_has_eliminar_todas"] = "Eliminar todas las fotos" in chunk
    checks["edit_no_old_replace_warning"] = (
        "Las nuevas no reemplazan a las guardadas" not in chunk
    )

    print(f"cwd={ROOT}")
    print(f"branch={branch}")
    print(f"commit={commit}")
    print(f"app={APP} bytes={APP.stat().st_size}")
    failed = [name for name, ok in checks.items() if not ok]
    for name, ok in checks.items():
        print(f"{'OK' if ok else 'FAIL'}: {name}")
    if failed:
        print("FAILED:", ", ".join(failed))
        return 1
    print("LIVE PATH OK — Eliminar / Eliminar todas are in the Edición evidencia path.")
    print(
        "Litmus in UI: buttons «Eliminar» under each saved photo + «Eliminar todas las fotos»; "
        "must NOT show «Las nuevas no reemplazan a las guardadas»."
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())

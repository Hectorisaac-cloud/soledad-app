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
        "has_interactive_gallery": "def renderizar_galeria_edicion_interactiva" in text,
        "has_chip_renderer": "def _render_chips_edicion" in text,
        "has_new_caption": "Quita con ✕ las fotos ya cargadas" in text,
        "no_old_full_caption": "Se conservan al guardar; no se agregan más" not in text,
        "edit_calls_keep_chips": '_render_chips_edicion(form_id, ocupadas_previas' in text,
        "edit_persists_discards": "persistir_fotos_edicion_registro" in text,
    }

    idx = text.find("def render_edicion_registro_bitacora")
    chunk = text[idx : idx + 12000] if idx >= 0 else ""
    checks["edit_fn_found"] = idx >= 0
    checks["edit_uses_con_evidencia_chips"] = (
        "con_evidencia" in chunk and "_render_chips_edicion" in chunk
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
    print("LIVE PATH OK — this checkout is the remove-chips build.")
    print("Litmus in UI: caption must say 'Quita con ✕', NOT 'Se conservan al guardar; no se agregan más'.")
    return 0


if __name__ == "__main__":
    sys.exit(main())

# -*- coding: utf-8 -*-
"""Verify the on-disk app.py Edición path exposes Eliminar and stable per-record keep state."""
from __future__ import annotations

import ast
import hashlib
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "app.py"


def main() -> int:
    text = APP.read_text(encoding="utf-8")
    ast.parse(text)
    digest = hashlib.sha256(text.encode("utf-8")).hexdigest()[:16]

    branch = subprocess.check_output(
        ["git", "rev-parse", "--abbrev-ref", "HEAD"], cwd=ROOT, text=True
    ).strip()
    commit = subprocess.check_output(
        ["git", "rev-parse", "--short", "HEAD"], cwd=ROOT, text=True
    ).strip()

    idx = text.find("def render_edicion_registro_bitacora")
    chunk = text[idx : idx + 20000] if idx >= 0 else ""

    checks = {
        "has_borrar_imagenes_cargadas": 'st.button(\n            "Borrar imágenes cargadas"' in chunk
        or '"Borrar imágenes cargadas"' in chunk,
        "has_borrar_key": "rev_ev_borrar_imagenes_cargadas_" in chunk,
        "has_eliminar_one": "rev_ev_eliminar_idx_" in chunk,
        "evidencia_before_insumos": chunk.find("Evidencia fotográfica") < chunk.find(
            "Insumos utilizados"
        ),
        "stable_keep_key": "_clave_estado_fotos_registro" in text,
        "no_old_replace_warning": "Las nuevas no reemplazan a las guardadas" not in text,
        "no_old_full_caption": "Se conservan al guardar; no se agregan más" not in text,
        "no_old_9_block_only": "Este registro ya tiene 9 fotografías. Las nuevas no reemplazan" not in text,
        "persist_on_guardar": "persistir_fotos_edicion_registro" in chunk,
    }

    print(f"cwd={ROOT}")
    print(f"branch={branch}")
    print(f"commit={commit}")
    print(f"app_sha256_16={digest}")
    print(f"app={APP} bytes={APP.stat().st_size}")
    failed = [name for name, ok in checks.items() if not ok]
    for name, ok in checks.items():
        print(f"{'OK' if ok else 'FAIL'}: {name}")
    if failed:
        print("FAILED:", ", ".join(failed))
        return 1
    print("LIVE PATH OK")
    print('Litmus: botón exacto «Borrar imágenes cargadas» + Eliminar por foto, above Insumos.')
    return 0


if __name__ == "__main__":
    sys.exit(main())

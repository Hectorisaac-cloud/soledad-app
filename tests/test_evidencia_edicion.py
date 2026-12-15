# -*- coding: utf-8 -*-
"""Focused checks for Edición de actividades evidencia discard/keep/cap."""
from __future__ import annotations

import os
import tempfile
import unittest
from types import SimpleNamespace


MAX_FOTOS = 9


def clave_foto(ruta: str) -> str:
    return str(ruta or "").replace("\\", "/").strip().casefold()


def descartar_una(keep: list[str], ruta: str) -> list[str]:
    objetivo = clave_foto(ruta)
    return [actual for actual in keep if clave_foto(actual) != objetivo]


def descartar_todas(_keep: list[str]) -> list[str]:
    return []


def nuevas_efectivas(archivos: list, descartadas: set[str], huecos: int) -> list:
    efectivas = []
    for indice, archivo in enumerate(list(archivos)[:MAX_FOTOS]):
        aid = f"{indice}:{getattr(archivo, 'name', '')}:{int(getattr(archivo, 'size', 0) or 0)}"
        if aid in descartadas:
            continue
        efectivas.append(archivo)
        if len(efectivas) >= max(0, int(huecos)):
            break
    return efectivas


def finales_tras_guardar(conservadas: list[str], nuevas_rutas: list[str]) -> list[str]:
    return (list(conservadas) + list(nuevas_rutas))[:MAX_FOTOS]


def borrar_descartadas(todas: list[str], conservadas: list[str]) -> list[str]:
    keep = {clave_foto(r) for r in conservadas}
    borradas = []
    for ruta in todas:
        if clave_foto(ruta) in keep:
            continue
        if os.path.isfile(ruta):
            os.remove(ruta)
            borradas.append(ruta)
    return borradas


class EvidenciaEdicionTests(unittest.TestCase):
    def test_quitar_una_libera_cupo(self):
        keep = [f"evidencias/foto_{i}.jpg" for i in range(1, 10)]
        self.assertEqual(len(keep), 9)
        keep = descartar_una(keep, "evidencias/foto_3.jpg")
        self.assertEqual(len(keep), 8)
        self.assertNotIn("evidencias/foto_3.jpg", keep)
        self.assertEqual(MAX_FOTOS - len(keep), 1)

    def test_quitar_todas(self):
        keep = [f"evidencias/foto_{i}.jpg" for i in range(1, 10)]
        self.assertEqual(descartar_todas(keep), [])

    def test_nuevas_respetan_huecos_y_descartes(self):
        archivos = [SimpleNamespace(name=f"n{i}.jpg", size=100 + i) for i in range(5)]
        descartadas = {"1:n1.jpg:101"}
        efectivas = nuevas_efectivas(archivos, descartadas, huecos=2)
        self.assertEqual([a.name for a in efectivas], ["n0.jpg", "n2.jpg"])

    def test_guardar_borra_descartadas_y_reescribe_cupo(self):
        with tempfile.TemporaryDirectory() as tmp:
            todas = []
            for i in range(1, 5):
                ruta = os.path.join(tmp, f"foto_{i}.jpg")
                with open(ruta, "wb") as fh:
                    fh.write(b"img" + bytes([i]))
                todas.append(ruta)
            conservadas = [todas[0], todas[2]]
            borradas = borrar_descartadas(todas, conservadas)
            self.assertEqual(len(borradas), 2)
            self.assertTrue(os.path.isfile(todas[0]))
            self.assertFalse(os.path.isfile(todas[1]))
            self.assertTrue(os.path.isfile(todas[2]))
            self.assertFalse(os.path.isfile(todas[3]))
            nuevas = [os.path.join(tmp, "foto_nueva.jpg")]
            with open(nuevas[0], "wb") as fh:
                fh.write(b"nueva")
            finales = finales_tras_guardar(conservadas, nuevas)
            self.assertEqual(finales, [todas[0], todas[2], nuevas[0]])
            self.assertLessEqual(len(finales), MAX_FOTOS)


if __name__ == "__main__":
    unittest.main()

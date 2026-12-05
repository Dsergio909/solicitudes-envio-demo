"""
DATOS FICTICIOS — Prueba de privacidad contra lista externa de términos prohibidos.

La ruta a la lista se recibe exclusivamente por la variable de entorno
`LISTA_PROHIBIDA`. Si no está definida, la prueba se salta con aviso.
El contenido de esa lista nunca se copia al repositorio ni se imprime en logs.
"""

from __future__ import annotations

import json
import os
import sys
import unicodedata
from pathlib import Path

import pytest

RAIZ_REPO = Path(__file__).resolve().parent.parent
if str(RAIZ_REPO) not in sys.path:
    sys.path.insert(0, str(RAIZ_REPO))

from datos.generar_datos import generar_dataset  # noqa: E402


def _normalizar_texto(texto: str) -> str:
    sin_tildes = "".join(
        c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn"
    )
    return sin_tildes.casefold()


def _cargar_terminos_prohibidos() -> list[tuple[int, str]]:
    ruta_env = os.environ.get("LISTA_PROHIBIDA", "").strip()
    if not ruta_env:
        pytest.skip(
            "Variable de entorno LISTA_PROHIBIDA no definida; se omite la verificación de lista privada."
        )
    ruta = Path(ruta_env)
    if not ruta.exists():
        pytest.skip(
            f"El archivo indicado en LISTA_PROHIBIDA no existe ({ruta}); se omite la verificación."
        )
    terminos: list[tuple[int, str]] = []
    for num_linea, linea in enumerate(ruta.read_text(encoding="utf-8-sig").splitlines(), start=1):
        limpia = linea.strip()
        if not limpia or limpia.startswith("#"):
            continue
        terminos.append((num_linea, _normalizar_texto(limpia)))
    return terminos


def test_datos_generados_sin_terminos_prohibidos() -> None:
    terminos = _cargar_terminos_prohibidos()
    ds = generar_dataset()
    texto_datos = _normalizar_texto(json.dumps(ds, default=str, ensure_ascii=False))

    coincidencias = [num for num, termino in terminos if termino in texto_datos]
    assert not coincidencias, (
        f"Se detectaron {len(coincidencias)} coincidencia(s) con la lista privada "
        f"en el dataset generado (líneas: {coincidencias})."
    )


def test_archivos_del_repositorio_sin_terminos_prohibidos() -> None:
    terminos = _cargar_terminos_prohibidos()
    extensiones_texto = {".py", ".ts", ".md", ".txt", ".csv", ".json", ".toml"}
    exclusiones = {"__pycache__", ".git", ".pytest_cache", "_privado"}

    hallazgos: list[tuple[str, int]] = []
    for ruta in sorted(RAIZ_REPO.rglob("*")):
        if any(parte in exclusiones for parte in ruta.parts):
            continue
        if not ruta.is_file():
            continue
        if ruta.suffix.lower() in extensiones_texto or ruta.name in {"LICENSE", ".gitignore"}:
            texto = _normalizar_texto(ruta.read_text(encoding="utf-8-sig", errors="ignore"))
            for num_linea, termino in terminos:
                if termino in texto:
                    hallazgos.append((str(ruta.relative_to(RAIZ_REPO)), num_linea))
        elif ruta.suffix.lower() == ".xlsx":
            try:
                import openpyxl  # type: ignore
            except ImportError:
                continue
            wb = openpyxl.load_workbook(ruta, data_only=False)
            trozos: list[str] = []
            for ws in wb.worksheets:
                trozos.append(ws.title)
                for fila in ws.iter_rows(values_only=True):
                    for celda in fila:
                        if isinstance(celda, str):
                            trozos.append(celda)
            wb.close()
            texto_xlsx = _normalizar_texto("\n".join(trozos))
            for num_linea, termino in terminos:
                if termino in texto_xlsx:
                    hallazgos.append((str(ruta.relative_to(RAIZ_REPO)), num_linea))

    assert not hallazgos, (
        f"Se detectaron {len(hallazgos)} coincidencia(s) con la lista privada "
        f"en archivos del repositorio (archivo, línea de lista): {hallazgos[:10]}"
    )

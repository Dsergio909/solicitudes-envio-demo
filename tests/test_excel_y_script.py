"""
DATOS FICTICIOS — Pruebas estructurales del libro Excel, fórmulas en inglés,
verificador COM (lógica auxiliar) y Office Script en TypeScript.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

import pytest

RAIZ_REPO = Path(__file__).resolve().parent.parent
if str(RAIZ_REPO) not in sys.path:
    sys.path.insert(0, str(RAIZ_REPO))

from excel.verificar_con_excel import (  # noqa: E402
    EXCEL_CVERR_CODES,
    _detectar_error_celda,
)

HOJAS_ESPERADAS = [
    "LEEME",
    "Respuestas",
    "Por tienda",
    "Directorio",
    "Ciudades",
    "Tarifas",
    "Parametros",
    "Calculo",
    "Gestion Masiva",
    "Historico",
    "BaseBI",
]

FUNCIONES_ESPANOL_PROHIBIDAS = re.compile(
    r"(?<![A-Z0-9_])(COINCIDIR|INDICE|BUSCARV|BUSCARX|SI\.ERROR|CONTAR\.SI|SUMAR\.SI|HOY)\s*\(",
    re.IGNORECASE,
)


def _cargar_libro():
    openpyxl = pytest.importorskip("openpyxl")
    ruta_xlsx = RAIZ_REPO / "excel" / "Solicitudes_envio_DEMO.xlsx"
    assert ruta_xlsx.exists(), f"Falta el libro generado: {ruta_xlsx}"
    return openpyxl.load_workbook(ruta_xlsx, data_only=False)


def test_libro_tiene_las_11_hojas_y_marca_datos_ficticios() -> None:
    wb = _cargar_libro()
    try:
        assert wb.sheetnames == HOJAS_ESPERADAS
        for nombre in HOJAS_ESPERADAS:
            ws = wb[nombre]
            banner = str(ws["A1"].value or "")
            assert "DATOS FICTICIOS" in banner, f"Hoja {nombre} sin marca DATOS FICTICIOS"
    finally:
        wb.close()


def test_por_tienda_lee_respuestas_por_titulo_y_no_por_posicion() -> None:
    wb = _cargar_libro()
    try:
        ws = wb["Por tienda"]
        # Fila 3 del bloque índice y de la tabla de salida
        formula_id = str(ws["N3"].value or "")
        formula_tienda = str(ws["F3"].value or "")
        formula_tipo = str(ws["G3"].value or "")
        formula_excl = str(ws["O3"].value or "")

        assert 'MATCH("ID",Respuestas!$2:$2,0)' in formula_id
        assert "INDEX(Respuestas!$1:$200" in formula_id
        assert 'MATCH("Tienda "&E3,Respuestas!$2:$2,0)' in formula_tienda
        assert 'MATCH("Tipo de envío "&E3,Respuestas!$2:$2,0)' in formula_tipo
        assert "COUNTIF(Parametros!$A$10:$A$30" in formula_excl

        # Ninguna fórmula en Por tienda debe referenciar una letra fija de columna en Respuestas
        patron_col_fija = re.compile(r"Respuestas!\$?[A-Z]+\$?\d+")
        for fila in ws.iter_rows(values_only=True):
            for celda in fila:
                if isinstance(celda, str) and celda.startswith("="):
                    assert not patron_col_fija.search(celda), (
                        f"Referencia por columna fija a Respuestas detectada: {celda}"
                    )
    finally:
        wb.close()


def test_gestion_masiva_columnas_y_formato_condicional() -> None:
    wb = _cargar_libro()
    try:
        ws = wb["Gestion Masiva"]
        encabezados = [ws.cell(row=2, column=c).value for c in range(1, 24)]
        assert encabezados[:13] == [
            "Destinatario",
            "Dirección",
            "Ciudad",
            "Teléfono",
            "Tipo",
            "Unidades",
            "Peso (kg)",
            "Largo (cm)",
            "Ancho (cm)",
            "Alto (cm)",
            "Valor declarado",
            "Contenido",
            "Referencia",
        ]
        assert encabezados[13:] == [
            "N.º",
            "Número de guía",
            "Fecha y hora registro",
            "Jornada",
            "Zona",
            "Tipo envío",
            "Valor",
            "Fecha atendida",
            "Estado",
            "Observación",
        ]

        # Verificar formato condicional para Pendiente y Completada en columna Estado (V)
        reglas = []
        for cf in ws.conditional_formatting:
            for r in cf.rules:
                reglas.extend(r.formula or [])
        assert '"Pendiente"' in reglas
        assert '"Completada"' in reglas
    finally:
        wb.close()


def test_todas_las_formulas_en_ingles_y_con_parentesis_balanceados() -> None:
    wb = _cargar_libro()
    try:
        total_formulas = 0
        for ws in wb.worksheets:
            for fila in ws.iter_rows(values_only=True):
                for celda in fila:
                    if isinstance(celda, str) and celda.startswith("="):
                        total_formulas += 1
                        assert celda.count("(") == celda.count(")"), (
                            f"Paréntesis desbalanceados en {ws.title}: {celda}"
                        )
                        assert "_xlfn." not in celda, f"Función _xlfn detectada: {celda}"
                        assert not FUNCIONES_ESPANOL_PROHIBIDAS.search(celda), (
                            f"Función en español en archivo OOXML ({ws.title}): {celda}"
                        )
        assert total_formulas > 1000
    finally:
        wb.close()


def test_detector_de_errores_com() -> None:
    for codigo, etiqueta in EXCEL_CVERR_CODES.items():
        assert _detectar_error_celda(codigo) == etiqueta
    assert _detectar_error_celda("#REF!") == "#REF!"
    assert _detectar_error_celda("#N/A") == "#N/A"
    assert _detectar_error_celda("Completada") is None
    assert _detectar_error_celda(35000) is None


def test_office_script_estructura_y_comentarios_espanol() -> None:
    ruta_ts = RAIZ_REPO / "office-scripts" / "fijar_fecha_atendida.ts"
    assert ruta_ts.exists()
    contenido = ruta_ts.read_text(encoding="utf-8")
    assert "DATOS FICTICIOS" in contenido
    assert "function main(workbook: ExcelScript.Workbook)" in contenido
    assert "Gestion Masiva" in contenido
    assert 'indexOf("estado")' in contenido
    assert 'indexOf("fecha atendida")' in contenido
    assert "completada" in contenido
    assert "convertirFechaASerialExcel" in contenido

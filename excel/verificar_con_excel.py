"""
DATOS FICTICIOS — Verificador de fórmulas con Microsoft Excel vía COM (pywin32).

Trabaja SIEMPRE sobre una copia temporal del libro, nunca sobre el original,
y cierra Excel con Close(0) y Quit() usando una instancia aislada (DispatchEx)
para no afectar ventanas abiertas del usuario.

Comprobaciones:
1. Cero celdas con error (#REF!, #N/A, #VALUE!, #NAME?, #DIV/0!, #NUM!, #NULL!)
   en las 11 hojas tras recalcular.
2. El número de filas activas en «Gestion Masiva» coincide con el total de
   tiendas de las respuestas válidas (sin los IDs excluidos en «Parametros»).
3. Al insertar una columna vacía en medio de «Respuestas» y recalcular,
   «Gestion Masiva» conserva exactamente los mismos valores y cero errores
   (prueba del arreglo de lectura por título con MATCH/INDEX).
4. Los indicadores clave de «BaseBI» coinciden con «Gestion Masiva» e «Historico».
"""

from __future__ import annotations

import shutil
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path
from typing import Any

EXCEL_CVERR_CODES: dict[int, str] = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
}

EXCEL_ERROR_STRINGS: set[str] = set(EXCEL_CVERR_CODES.values()) | {
    "#SPILL!",
    "#CALC!",
    "#GETTING_DATA",
}


def _normalizar_celda(valor: Any) -> Any:
    """Normaliza valores devueltos por COM para comparaciones deterministas."""
    if valor is None:
        return ""
    if hasattr(valor, "year") and hasattr(valor, "month") and hasattr(valor, "day"):
        if hasattr(valor, "hour"):
            return (
                valor.year,
                valor.month,
                valor.day,
                valor.hour,
                valor.minute,
                valor.second,
            )
        return (valor.year, valor.month, valor.day)
    if isinstance(valor, float):
        return round(valor, 6)
    return valor


def _detectar_error_celda(valor: Any) -> str | None:
    """Devuelve el código de error de Excel si la celda contiene error; si no, None."""
    if isinstance(valor, int) and valor in EXCEL_CVERR_CODES:
        return EXCEL_CVERR_CODES[valor]
    if isinstance(valor, str) and valor.strip().upper() in EXCEL_ERROR_STRINGS:
        return valor.strip().upper()
    return None


def _asegurar_matriz(valores: Any) -> list[list[Any]]:
    """Convierte el retorno de Range.Value en una matriz 2D consistente."""
    if valores is None:
        return []
    if not isinstance(valores, tuple):
        return [[valores]]
    if valores and not isinstance(valores[0], tuple):
        return [list(valores)]
    return [list(fila) for fila in valores]


def _buscar_errores_libro(wb: Any) -> list[tuple[str, int, int, str]]:
    """Recorre todas las hojas del libro y lista las celdas con error."""
    errores: list[tuple[str, int, int, str]] = []
    for ws in wb.Worksheets:
        rango = ws.UsedRange
        fila_base = int(rango.Row)
        col_base = int(rango.Column)
        matriz = _asegurar_matriz(rango.Value)
        for r_idx, fila in enumerate(matriz):
            for c_idx, val in enumerate(fila):
                err = _detectar_error_celda(val)
                if err is not None:
                    errores.append((ws.Name, fila_base + r_idx, col_base + c_idx, err))
    return errores


def _esperar_calculo(excel: Any, segundos_max: float = 15.0) -> None:
    inicio = time.time()
    while time.time() - inicio < segundos_max:
        # 0 == xlDone
        if int(excel.CalculationState) == 0:
            return
        time.sleep(0.1)


def _contar_tiendas_validas_en_libro(wb: Any) -> tuple[int, set[int]]:
    """Lee Parametros y Respuestas desde el libro abierto y calcula el total esperado."""
    ws_param = wb.Worksheets("Parametros")
    vals_excl = _asegurar_matriz(ws_param.Range("A10:A30").Value)
    ids_excluidos: set[int] = set()
    for fila in vals_excl:
        val = fila[0]
        if isinstance(val, (int, float)) and val != 0:
            ids_excluidos.add(int(round(val)))

    ws_resp = wb.Worksheets("Respuestas")
    matriz = _asegurar_matriz(ws_resp.UsedRange.Value)
    if len(matriz) < 2:
        return 0, ids_excluidos

    encabezados = [str(v).strip() if v is not None else "" for v in matriz[1]]
    col_id = encabezados.index("ID")
    cols_tiendas = [
        encabezados.index("Tienda 1"),
        encabezados.index("Tienda 2"),
        encabezados.index("Tienda 3"),
    ]

    tiendas_validas = 0
    for fila in matriz[2:]:
        val_id = fila[col_id] if col_id < len(fila) else None
        if val_id in (None, ""):
            continue
        id_num = int(round(float(val_id)))
        if id_num in ids_excluidos:
            continue
        for c_t in cols_tiendas:
            val_t = fila[c_t] if c_t < len(fila) else None
            if val_t not in (None, ""):
                tiendas_validas += 1

    return tiendas_validas, ids_excluidos


def _leer_gestion_masiva(wb: Any) -> list[list[Any]]:
    """Lee y normaliza el bloque completo A3:W122 de «Gestion Masiva»."""
    ws_gm = wb.Worksheets("Gestion Masiva")
    matriz = _asegurar_matriz(ws_gm.Range("A3:W122").Value)
    return [[_normalizar_celda(celda) for celda in fila] for fila in matriz]


def verificar_excel(ruta_original: Path) -> int:
    """
    Ejecuta las 4 pruebas sobre una copia temporal del libro usando Excel COM.
    Devuelve 0 si todas pasan, 1 si alguna falla o si Excel COM no está disponible.
    """
    if not ruta_original.exists():
        print(f"RESULTADO: FALLA no existe el archivo {ruta_original}")
        return 1

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        print(f"RESULTADO: FALLA pywin32 no disponible ({exc})")
        return 1

    # Copia temporal en %TEMP% (nunca modifica el original ni borra archivos existentes)
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")
    carpeta_tmp = Path(tempfile.gettempdir()) / "verif_solicitudes_envio_demo"
    carpeta_tmp.mkdir(parents=True, exist_ok=True)
    ruta_copia = carpeta_tmp / f"copia_{marca}_{ruta_original.name}"
    shutil.copy2(ruta_original, ruta_copia)

    total_pruebas = 4
    aprobadas = 0
    fallos: list[str] = []

    excel = None
    wb = None
    pythoncom.CoInitialize()
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False

        wb = excel.Workbooks.Open(str(ruta_copia.resolve()), UpdateLinks=0, ReadOnly=False)
        excel.CalculateFullRebuild()
        _esperar_calculo(excel)

        # Prueba 1: 0 celdas con error en todo el libro
        errores_antes = _buscar_errores_libro(wb)
        if not errores_antes:
            aprobadas += 1
            print("[OK] Prueba 1/4: 0 celdas con error en las 11 hojas.")
        else:
            detalle = ", ".join(f"{h}!F{f}C{c}={e}" for h, f, c, e in errores_antes[:5])
            msg = f"errores iniciales ({len(errores_antes)}): {detalle}"
            fallos.append(msg)
            print(f"[FALLA] Prueba 1/4: {msg}")

        # Prueba 2: filas activas en Gestion Masiva == tiendas válidas sin pruebas
        tiendas_esperadas, ids_excluidos = _contar_tiendas_validas_en_libro(wb)
        snapshot_antes = _leer_gestion_masiva(wb)
        # Columna N es el índice 13 (0-based) dentro de A:W
        filas_activas = [fila for fila in snapshot_antes if fila[13] != ""]
        if len(filas_activas) == tiendas_esperadas and tiendas_esperadas > 0:
            aprobadas += 1
            print(
                f"[OK] Prueba 2/4: Gestion Masiva tiene {len(filas_activas)} filas activas "
                f"(= {tiendas_esperadas} tiendas válidas; excluidos={sorted(ids_excluidos)})."
            )
        else:
            msg = (
                f"filas activas={len(filas_activas)} != tiendas válidas={tiendas_esperadas}"
            )
            fallos.append(msg)
            print(f"[FALLA] Prueba 2/4: {msg}")

        # Prueba 3: insertar columna vacía en medio de Respuestas y recalcular
        ws_resp = wb.Worksheets("Respuestas")
        # Columna 9 (I): justo en medio de Respuestas (entre Tienda 1 y Tipo de envío 1)
        ws_resp.Columns(9).Insert()
        excel.CalculateFullRebuild()
        _esperar_calculo(excel)

        errores_despues = _buscar_errores_libro(wb)
        snapshot_despues = _leer_gestion_masiva(wb)
        diferencias = []
        for idx_f, (fila_a, fila_d) in enumerate(zip(snapshot_antes, snapshot_despues), start=3):
            if fila_a != fila_d:
                for idx_c, (va, vd) in enumerate(zip(fila_a, fila_d), start=1):
                    if va != vd:
                        diferencias.append((idx_f, idx_c, va, vd))
                        if len(diferencias) >= 5:
                            break
            if len(diferencias) >= 5:
                break

        if not errores_despues and not diferencias:
            aprobadas += 1
            print(
                "[OK] Prueba 3/4: tras insertar columna vacía en Respuestas (col 9) y "
                "recalcular, Gestion Masiva dio exactamente los mismos valores y 0 errores."
            )
        else:
            msg = (
                f"errores tras inserción={len(errores_despues)}, "
                f"diferencias={diferencias[:3]}"
            )
            fallos.append(msg)
            print(f"[FALLA] Prueba 3/4: {msg}")

        # Prueba 4: consistencia básica de BaseBI (KPI 1 y KPI 9)
        ws_bi = wb.Worksheets("BaseBI")
        kpi_total_actual = _normalizar_celda(ws_bi.Range("B3").Value)
        kpi_completados = _normalizar_celda(ws_bi.Range("B4").Value)
        kpi_pendientes = _normalizar_celda(ws_bi.Range("B5").Value)
        kpi_historico = _normalizar_celda(ws_bi.Range("B11").Value)
        if (
            kpi_total_actual == tiendas_esperadas
            and (kpi_completados + kpi_pendientes) == tiendas_esperadas
            and kpi_historico == 300
        ):
            aprobadas += 1
            print(
                f"[OK] Prueba 4/4: BaseBI consistente "
                f"(actual={int(kpi_total_actual)}, completados={int(kpi_completados)}, "
                f"pendientes={int(kpi_pendientes)}, histórico={int(kpi_historico)})."
            )
        else:
            msg = (
                f"BaseBI inconsistente (actual={kpi_total_actual}, "
                f"comp={kpi_completados}, pend={kpi_pendientes}, hist={kpi_historico})"
            )
            fallos.append(msg)
            print(f"[FALLA] Prueba 4/4: {msg}")

    except Exception as exc:
        fallos.append(f"excepción COM: {exc}")
        print(f"[FALLA] Error al ejecutar Excel por COM: {exc}")
    finally:
        if wb is not None:
            try:
                wb.Close(0)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    if aprobadas == total_pruebas and not fallos:
        print(f"RESULTADO: OK {aprobadas}/{total_pruebas}")
        return 0
    print(f"RESULTADO: FALLA {aprobadas}/{total_pruebas} — {'; '.join(fallos)}")
    return 1


def main() -> None:
    ruta_libro = (
        Path(sys.argv[1])
        if len(sys.argv) > 1
        else Path(__file__).resolve().parent / "Solicitudes_envio_DEMO.xlsx"
    )
    sys.exit(verificar_excel(ruta_libro))


if __name__ == "__main__":
    main()

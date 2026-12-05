"""
DATOS FICTICIOS — Constructor del libro «Solicitudes_envio_DEMO.xlsx» con openpyxl
y fórmulas reales de Excel (en inglés, estándar OOXML).

Genera las 11 hojas del sistema de muestra:
LEEME, Respuestas, Por tienda, Directorio, Ciudades, Tarifas,
Parametros, Calculo, Gestion Masiva, Historico, BaseBI.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

RAIZ_REPO = Path(__file__).resolve().parent.parent
if str(RAIZ_REPO) not in sys.path:
    sys.path.insert(0, str(RAIZ_REPO))

from datos.generar_datos import AVISO_FICTICIO, generar_dataset  # noqa: E402

# Capacidad de filas con fórmulas (margen para nuevas respuestas sin tocar fórmulas)
MAX_RESPUESTAS = 50      # filas 3..52 en Respuestas y bloque índice de Por tienda
MAX_FILAS_ENVIO = 120    # filas 3..122 en Por tienda, Calculo y Gestion Masiva
FILA_EXCL_INICIO = 10    # Parametros!A10:A30
FILA_EXCL_FIN = 30

# Paleta sobria de oficina (verde oscuro #1d4a35 + estados Pendiente/Completada)
COLOR_ENCABEZADO = "1D4A35"
COLOR_BANNER = "F2F4F3"
COLOR_BORDE = "D0D7DE"
COLOR_TEXTO = "1F2328"
COLOR_PENDIENTE_BG = "FFF3CD"
COLOR_PENDIENTE_FG = "7A4F01"
COLOR_COMPLETADA_BG = "D1E7DD"
COLOR_COMPLETADA_FG = "0F5132"

FUENTE_BASE = Font(name="Segoe UI", size=10, color=COLOR_TEXTO)
FUENTE_NEGRITA = Font(name="Segoe UI", size=10, bold=True, color=COLOR_TEXTO)
FUENTE_BANNER = Font(name="Segoe UI", size=10, bold=True, italic=True, color=COLOR_TEXTO)
FUENTE_ENCABEZADO = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")

RELLENO_ENCABEZADO = PatternFill(fill_type="solid", fgColor=COLOR_ENCABEZADO)
RELLENO_BANNER = PatternFill(fill_type="solid", fgColor=COLOR_BANNER)
RELLENO_PENDIENTE = PatternFill(fill_type="solid", fgColor=COLOR_PENDIENTE_BG)
RELLENO_COMPLETADA = PatternFill(fill_type="solid", fgColor=COLOR_COMPLETADA_BG)

FUENTE_PENDIENTE = Font(name="Segoe UI", size=10, bold=True, color=COLOR_PENDIENTE_FG)
FUENTE_COMPLETADA = Font(name="Segoe UI", size=10, bold=True, color=COLOR_COMPLETADA_FG)

LADO_FINO = Side(style="thin", color=COLOR_BORDE)
BORDE_FINO = Border(left=LADO_FINO, right=LADO_FINO, top=LADO_FINO, bottom=LADO_FINO)

ALIN_IZQ = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIN_IZQ_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIN_CENTRO = Alignment(horizontal="center", vertical="center", wrap_text=False)
ALIN_DER = Alignment(horizontal="right", vertical="center", wrap_text=False)
ALIN_ENCABEZADO = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _aplicar_banner(ws: Worksheet, texto: str, hasta_col: int) -> None:
    ws.cell(row=1, column=1, value=texto)
    for col in range(1, hasta_col + 1):
        celda = ws.cell(row=1, column=col)
        celda.fill = RELLENO_BANNER
        celda.font = FUENTE_BANNER
        celda.alignment = ALIN_IZQ
    ws.row_dimensions[1].height = 22


def _aplicar_encabezados(
    ws: Worksheet, fila: int, encabezados: list[str], col_inicio: int = 1
) -> None:
    ws.row_dimensions[fila].height = 26
    for offset, titulo in enumerate(encabezados):
        celda = ws.cell(row=fila, column=col_inicio + offset, value=titulo)
        celda.font = FUENTE_ENCABEZADO
        celda.fill = RELLENO_ENCABEZADO
        celda.alignment = ALIN_ENCABEZADO
        celda.border = BORDE_FINO


def _estilizar_celda(
    ws: Worksheet,
    fila: int,
    col: int,
    valor: Any,
    alineacion: Alignment = ALIN_IZQ,
    formato: str | None = None,
    negrita: bool = False,
) -> None:
    celda = ws.cell(row=fila, column=col, value=valor)
    celda.font = FUENTE_NEGRITA if negrita else FUENTE_BASE
    celda.alignment = alineacion
    celda.border = BORDE_FINO
    if formato:
        celda.number_format = formato


def _ajustar_anchos(ws: Worksheet, anchos: dict[int, float]) -> None:
    for col_idx, ancho in anchos.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho


def _construir_leeme(ws: Worksheet, dataset: dict[str, Any]) -> None:
    _aplicar_banner(
        ws,
        "DATOS FICTICIOS — Sistema de solicitudes de envío (Copia de muestra pública)",
        4,
    )
    ws.views.sheetView[0].showGridLines = True

    filas_intro = [
        (
            "Aviso importante",
            "Proyecto independiente para un usuario real. Esta es una copia de muestra con "
            "datos ficticios: no contiene nada del sistema en uso.",
        ),
        (
            "Flujo completo",
            "Microsoft Forms (Respuestas) -> Por tienda (1 fila por tienda) -> Calculo "
            "(Directorio, Ciudades, Tarifas, Parametros) -> Gestion Masiva (plantilla de 13 "
            "columnas + control operativo) -> BaseBI (9 indicadores para Power BI).",
        ),
        (
            "Lectura por título",
            "La hoja «Por tienda» ubica cada columna de «Respuestas» mediante MATCH sobre la "
            "fila de encabezados ($2:$2) e INDEX sobre la tabla ($1:$200). Si el formulario "
            "inserta una columna en medio de «Respuestas», las fórmulas siguen leyendo los "
            "datos correctos sin romperse.",
        ),
        (
            "Exclusión de pruebas",
            f"Los IDs de prueba ({', '.join(str(x) for x in dataset['ids_excluidos'])}) se "
            "listan en Parametros!A10:A30 y quedan excluidos automáticamente sin borrar filas.",
        ),
        (
            "Botón de fecha atendida",
            "El script office-scripts/fijar_fecha_atendida.ts recorre «Gestion Masiva» y fija "
            "la fecha actual en las filas con Estado = «Completada» cuya «Fecha atendida» está "
            "vacía (en esta demo se dejaron 2 filas listas para probarlo).",
        ),
    ]

    _aplicar_encabezados(ws, 3, ["Tema", "Descripción"], col_inicio=1)
    ws.merge_cells("B3:D3")
    for c in range(2, 5):
        ws.cell(row=3, column=c).fill = RELLENO_ENCABEZADO
        ws.cell(row=3, column=c).border = BORDE_FINO

    for offset, (tema, desc) in enumerate(filas_intro):
        fila = 4 + offset
        ws.row_dimensions[fila].height = 38
        _estilizar_celda(ws, fila, 1, tema, ALIN_IZQ_WRAP, negrita=True)
        _estilizar_celda(ws, fila, 2, desc, ALIN_IZQ_WRAP)
        ws.merge_cells(start_row=fila, start_column=2, end_row=fila, end_column=4)
        for c in range(2, 5):
            ws.cell(row=fila, column=c).border = BORDE_FINO

    fila_tabla = 10
    _aplicar_encabezados(
        ws,
        fila_tabla,
        ["Hoja", "Rol en el flujo", "Origen de datos", "Qué demuestra"],
        col_inicio=1,
    )
    catalogo = [
        ("LEEME", "Guía rápida", "Documentación", "Contexto general y marca de DATOS FICTICIOS"),
        ("Respuestas", "Entrada (Forms)", "40 respuestas ficticias", "Bloques de hasta 3 tiendas y 3 IDs de prueba"),
        ("Por tienda", "Normalización", "Fórmulas sobre Respuestas", "1 fila por tienda, lectura por título (MATCH/INDEX) y exclusión de pruebas"),
        ("Directorio", "Catálogo maestro", "20 tiendas ficticias", "Ciudad, dirección ficticia, teléfono 300 000 0000 y destinatario"),
        ("Ciudades", "Catálogo maestro", "10 ciudades de Colombia", "Asignación a 3 zonas tarifarias y días estimados"),
        ("Tarifas", "Catálogo maestro", "3 tipos x 3 zonas", "Tarifas redondas en COP, dimensiones y peso volumétrico de Caja (30)"),
        ("Parametros", "Configuración", "Valores controlados", "Corte 12:00, peso Caja 30, fecha de referencia e IDs excluidos"),
        ("Calculo", "Motor de cálculo", "Fórmulas sobre Por tienda", "Cruza Directorio, Ciudades y Tarifas; calcula peso total, tarifa y valor"),
        ("Gestion Masiva", "Operación diaria", "Fórmulas + guía manual", "13 columnas de plantilla de carga + 10 de control (jornada, estado, observación)"),
        ("Historico", "Línea base", "300 envíos ficticios", "Envíos previos gestionados a mano para comparar antes y después"),
        ("BaseBI", "Capa analítica", "Fórmulas sobre GM e Histórico", "9 indicadores KPI, desgloses y tabla unificada para Power BI"),
    ]
    for offset, (hoja, rol, origen, demo) in enumerate(catalogo):
        fila = fila_tabla + 1 + offset
        ws.row_dimensions[fila].height = 24
        _estilizar_celda(ws, fila, 1, hoja, ALIN_IZQ, negrita=True)
        _estilizar_celda(ws, fila, 2, rol, ALIN_IZQ)
        _estilizar_celda(ws, fila, 3, origen, ALIN_IZQ)
        _estilizar_celda(ws, fila, 4, demo, ALIN_IZQ_WRAP)

    _ajustar_anchos(ws, {1: 24, 2: 24, 3: 28, 4: 64})


def _construir_respuestas(ws: Worksheet, dataset: dict[str, Any]) -> None:
    encabezados = [
        "ID",
        "Hora de inicio",
        "Hora de finalización",
        "Solicitante",
        "Es prueba",
        "Comentarios",
        "Cantidad de tiendas",
        "Tienda 1",
        "Tipo de envío 1",
        "Unidades 1",
        "Contenido 1",
        "Valor declarado 1",
        "Tienda 2",
        "Tipo de envío 2",
        "Unidades 2",
        "Contenido 2",
        "Valor declarado 2",
        "Tienda 3",
        "Tipo de envío 3",
        "Unidades 3",
        "Contenido 3",
        "Valor declarado 3",
    ]
    _aplicar_banner(
        ws,
        "DATOS FICTICIOS — Respuestas del formulario (estructura simulada de Microsoft Forms)",
        len(encabezados),
    )
    _aplicar_encabezados(ws, 2, encabezados)
    ws.freeze_panes = "A3"

    for idx, resp in enumerate(dataset["respuestas"], start=3):
        ws.row_dimensions[idx].height = 20
        _estilizar_celda(ws, idx, 1, resp["id"], ALIN_CENTRO, "0")
        _estilizar_celda(ws, idx, 2, resp["hora_inicio"], ALIN_CENTRO, "yyyy-mm-dd hh:mm")
        _estilizar_celda(ws, idx, 3, resp["hora_finalizacion"], ALIN_CENTRO, "yyyy-mm-dd hh:mm")
        _estilizar_celda(ws, idx, 4, resp["solicitante"], ALIN_IZQ)
        _estilizar_celda(ws, idx, 5, resp["es_prueba"], ALIN_CENTRO)
        _estilizar_celda(ws, idx, 6, resp["comentarios"], ALIN_IZQ)
        _estilizar_celda(ws, idx, 7, resp["cantidad_tiendas"], ALIN_CENTRO, "0")

        col_actual = 8
        for bloque in resp["bloques"]:
            if bloque is None:
                for offset in range(5):
                    _estilizar_celda(ws, idx, col_actual + offset, None, ALIN_IZQ)
            else:
                _estilizar_celda(ws, idx, col_actual, bloque["tienda"], ALIN_IZQ)
                _estilizar_celda(ws, idx, col_actual + 1, bloque["tipo"], ALIN_CENTRO)
                _estilizar_celda(ws, idx, col_actual + 2, bloque["unidades"], ALIN_CENTRO, "0")
                _estilizar_celda(ws, idx, col_actual + 3, bloque["contenido"], ALIN_IZQ)
                _estilizar_celda(
                    ws, idx, col_actual + 4, bloque["valor_declarado"], ALIN_DER, "#,##0"
                )
            col_actual += 5

    anchos = {
        1: 7,
        2: 18,
        3: 18,
        4: 20,
        5: 11,
        6: 36,
        7: 13,
        8: 20,
        9: 15,
        10: 11,
        11: 28,
        12: 16,
        13: 20,
        14: 15,
        15: 11,
        16: 28,
        17: 16,
        18: 20,
        19: 15,
        20: 11,
        21: 28,
        22: 16,
    }
    _ajustar_anchos(ws, anchos)


def _construir_directorio(ws: Worksheet, dataset: dict[str, Any]) -> None:
    encabezados = ["Tienda", "Ciudad", "Dirección", "Teléfono", "Destinatario"]
    _aplicar_banner(ws, "DATOS FICTICIOS — Directorio de 20 tiendas ficticias", len(encabezados))
    _aplicar_encabezados(ws, 2, encabezados)
    ws.freeze_panes = "A3"

    for fila, item in enumerate(dataset["directorio"], start=3):
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 1, item["tienda"], ALIN_IZQ)
        _estilizar_celda(ws, fila, 2, item["ciudad"], ALIN_IZQ)
        _estilizar_celda(ws, fila, 3, item["direccion"], ALIN_IZQ)
        _estilizar_celda(ws, fila, 4, item["telefono"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 5, item["destinatario"], ALIN_IZQ)

    _ajustar_anchos(ws, {1: 22, 2: 18, 3: 26, 4: 16, 5: 28})


def _construir_ciudades(ws: Worksheet, dataset: dict[str, Any]) -> None:
    encabezados = ["Ciudad", "Zona", "Días estimados"]
    _aplicar_banner(
        ws, "DATOS FICTICIOS — Ciudades reales de Colombia asignadas a 3 zonas", len(encabezados)
    )
    _aplicar_encabezados(ws, 2, encabezados)
    ws.freeze_panes = "A3"

    for fila, item in enumerate(dataset["ciudades"], start=3):
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 1, item["ciudad"], ALIN_IZQ)
        _estilizar_celda(ws, fila, 2, item["zona"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 3, item["dias_estimados"], ALIN_CENTRO, "0")

    _ajustar_anchos(ws, {1: 20, 2: 14, 3: 16})


def _construir_tarifas(ws: Worksheet, dataset: dict[str, Any]) -> None:
    encabezados = [
        "Clave",
        "Tipo de envío",
        "Zona",
        "Tarifa unitaria (COP)",
        "Peso estándar (kg)",
        "Largo (cm)",
        "Ancho (cm)",
        "Alto (cm)",
    ]
    _aplicar_banner(
        ws, "DATOS FICTICIOS — Tarifas ficticias por tipo y zona (pesos redondos)", len(encabezados)
    )
    _aplicar_encabezados(ws, 2, encabezados)
    ws.freeze_panes = "A3"

    for fila, item in enumerate(dataset["tarifas"], start=3):
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 1, f'=B{fila}&"|"&C{fila}', ALIN_IZQ)
        _estilizar_celda(ws, fila, 2, item["tipo"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 3, item["zona"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 4, item["tarifa"], ALIN_DER, "#,##0")
        _estilizar_celda(
            ws,
            fila,
            5,
            f'=IF(B{fila}="Caja",Parametros!$B$4,IF(B{fila}="Paquete",Parametros!$B$6,Parametros!$B$7))',
            ALIN_CENTRO,
            "0",
        )
        _estilizar_celda(ws, fila, 6, item["largo_cm"], ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 7, item["ancho_cm"], ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 8, item["alto_cm"], ALIN_CENTRO, "0")

    _ajustar_anchos(ws, {1: 20, 2: 16, 3: 12, 4: 22, 5: 18, 6: 12, 7: 12, 8: 12})


def _construir_parametros(ws: Worksheet, dataset: dict[str, Any]) -> None:
    _aplicar_banner(
        ws, "DATOS FICTICIOS — Parámetros operativos y lista de IDs excluidos", 3
    )
    _aplicar_encabezados(ws, 2, ["Parámetro", "Valor", "Descripción"])

    params = [
        ("Hora de corte", 0.5, "hh:mm", "Corte entre jornada Mañana (< 12:00) y Tarde (>= 12:00)"),
        ("Peso volumétrico Caja (kg)", 30, "0", "Peso fijo por volumen aplicado a envíos tipo Caja"),
        (
            "Fecha de referencia (demo)",
            dataset["fecha_referencia"],
            "yyyy-mm-dd",
            "Fecha fija para reproducibilidad de la demo; en uso real se usa =TODAY()",
        ),
        ("Peso estándar Paquete (kg)", 5, "0", "Peso base para envíos tipo Paquete"),
        ("Peso estándar Documento (kg)", 1, "0", "Peso base para envíos tipo Documento"),
    ]
    for fila, (nombre, valor, formato, desc) in enumerate(params, start=3):
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 1, nombre, ALIN_IZQ, negrita=True)
        _estilizar_celda(ws, fila, 2, valor, ALIN_CENTRO, formato)
        _estilizar_celda(ws, fila, 3, desc, ALIN_IZQ)

    _aplicar_encabezados(ws, 9, ["ID excluido", "Motivo", "Estado de exclusión"])
    ids_excluidos = dataset["ids_excluidos"]
    for fila in range(FILA_EXCL_INICIO, FILA_EXCL_FIN + 1):
        ws.row_dimensions[fila].height = 20
        pos = fila - FILA_EXCL_INICIO
        if pos < len(ids_excluidos):
            _estilizar_celda(ws, fila, 1, ids_excluidos[pos], ALIN_CENTRO, "0")
            _estilizar_celda(ws, fila, 2, "Respuesta de prueba (datos ficticios)", ALIN_IZQ)
            _estilizar_celda(ws, fila, 3, "Excluido sin borrar", ALIN_CENTRO)
        else:
            _estilizar_celda(ws, fila, 1, None, ALIN_CENTRO, "0")
            _estilizar_celda(ws, fila, 2, None, ALIN_IZQ)
            _estilizar_celda(ws, fila, 3, None, ALIN_CENTRO)

    _ajustar_anchos(ws, {1: 28, 2: 34, 3: 58})


def _construir_por_tienda(ws: Worksheet) -> None:
    enc_salida = [
        "N.º",
        "ID Solicitud",
        "Fecha y hora registro",
        "Solicitante",
        "Bloque",
        "Tienda",
        "Tipo de envío",
        "Unidades",
        "Contenido",
        "Valor declarado",
        "Comentarios",
    ]
    enc_indice = [
        "Fila Respuestas",
        "ID detectado",
        "Excluido",
        "Tiendas válidas",
        "Inicio acumulado",
    ]
    _aplicar_banner(
        ws,
        "DATOS FICTICIOS — Expansión 1 fila por tienda (lectura por título con MATCH/INDEX sobre Respuestas!$2:$2)",
        17,
    )
    _aplicar_encabezados(ws, 2, enc_salida, col_inicio=1)
    _aplicar_encabezados(ws, 2, enc_indice, col_inicio=13)
    ws.freeze_panes = "A3"

    fin_idx = 2 + MAX_RESPUESTAS  # 52

    # Bloque índice auxiliar (M3:Q52): una fila por fila potencial de Respuestas
    for fila in range(3, fin_idx + 1):
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 13, fila, ALIN_CENTRO, "0")
        _estilizar_celda(
            ws,
            fila,
            14,
            (
                f'=IF(LEN(INDEX(Respuestas!$1:$200,M{fila},MATCH("ID",Respuestas!$2:$2,0)))=0,"",'
                f'INDEX(Respuestas!$1:$200,M{fila},MATCH("ID",Respuestas!$2:$2,0)))'
            ),
            ALIN_CENTRO,
            "0",
        )
        _estilizar_celda(
            ws,
            fila,
            15,
            f'=IF(N{fila}="",TRUE,COUNTIF(Parametros!$A${FILA_EXCL_INICIO}:$A${FILA_EXCL_FIN},N{fila})>0)',
            ALIN_CENTRO,
        )
        _estilizar_celda(
            ws,
            fila,
            16,
            (
                f'=IF(OR(N{fila}="",O{fila}),0,'
                f'IF(LEN(INDEX(Respuestas!$1:$200,M{fila},MATCH("Tienda 1",Respuestas!$2:$2,0)))>0,1,0)+'
                f'IF(LEN(INDEX(Respuestas!$1:$200,M{fila},MATCH("Tienda 2",Respuestas!$2:$2,0)))>0,1,0)+'
                f'IF(LEN(INDEX(Respuestas!$1:$200,M{fila},MATCH("Tienda 3",Respuestas!$2:$2,0)))>0,1,0))'
            ),
            ALIN_CENTRO,
            "0",
        )
        formula_acum = "=1" if fila == 3 else f"=Q{fila - 1}+P{fila - 1}"
        _estilizar_celda(ws, fila, 17, formula_acum, ALIN_CENTRO, "0")

    # Tabla principal expandida (A3:K122): compacta, sin huecos y sin respuestas excluidas
    rango_m = f"$M$3:$M${fin_idx}"
    rango_n = f"$N$3:$N${fin_idx}"
    rango_p = f"$P$3:$P${fin_idx}"
    rango_q = f"$Q$3:$Q${fin_idx}"

    for fila in range(3, 3 + MAX_FILAS_ENVIO):
        ws.row_dimensions[fila].height = 20
        fila_resp_expr = f"INDEX({rango_m},MATCH(A{fila},{rango_q},1))"

        _estilizar_celda(
            ws, fila, 1, f'=IF(ROW()-2>SUM({rango_p}),"",ROW()-2)', ALIN_CENTRO, "0"
        )
        _estilizar_celda(
            ws,
            fila,
            2,
            f'=IF(A{fila}="","",INDEX({rango_n},MATCH(A{fila},{rango_q},1)))',
            ALIN_CENTRO,
            "0",
        )
        _estilizar_celda(
            ws,
            fila,
            3,
            f'=IF(A{fila}="","",INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Hora de finalización",Respuestas!$2:$2,0)))',
            ALIN_CENTRO,
            "yyyy-mm-dd hh:mm",
        )
        _estilizar_celda(
            ws,
            fila,
            4,
            f'=IF(A{fila}="","",INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Solicitante",Respuestas!$2:$2,0)))',
            ALIN_IZQ,
        )
        _estilizar_celda(
            ws,
            fila,
            5,
            f'=IF(A{fila}="","",A{fila}-INDEX({rango_q},MATCH(A{fila},{rango_q},1))+1)',
            ALIN_CENTRO,
            "0",
        )
        _estilizar_celda(
            ws,
            fila,
            6,
            f'=IF(A{fila}="","",INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Tienda "&E{fila},Respuestas!$2:$2,0)))',
            ALIN_IZQ,
        )
        _estilizar_celda(
            ws,
            fila,
            7,
            f'=IF(A{fila}="","",INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Tipo de envío "&E{fila},Respuestas!$2:$2,0)))',
            ALIN_CENTRO,
        )
        _estilizar_celda(
            ws,
            fila,
            8,
            f'=IF(A{fila}="","",INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Unidades "&E{fila},Respuestas!$2:$2,0)))',
            ALIN_CENTRO,
            "0",
        )
        _estilizar_celda(
            ws,
            fila,
            9,
            f'=IF(A{fila}="","",INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Contenido "&E{fila},Respuestas!$2:$2,0)))',
            ALIN_IZQ,
        )
        _estilizar_celda(
            ws,
            fila,
            10,
            f'=IF(A{fila}="","",INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Valor declarado "&E{fila},Respuestas!$2:$2,0)))',
            ALIN_DER,
            "#,##0",
        )
        coment_expr = f'INDEX(Respuestas!$1:$200,{fila_resp_expr},MATCH("Comentarios",Respuestas!$2:$2,0))'
        _estilizar_celda(
            ws,
            fila,
            11,
            f'=IF(A{fila}="","",IF(LEN({coment_expr})=0,"",{coment_expr}))',
            ALIN_IZQ,
        )

    anchos = {
        1: 7,
        2: 12,
        3: 19,
        4: 20,
        5: 9,
        6: 20,
        7: 14,
        8: 10,
        9: 28,
        10: 16,
        11: 34,
        12: 3,
        13: 15,
        14: 13,
        15: 10,
        16: 15,
        17: 16,
    }
    _ajustar_anchos(ws, anchos)


def _construir_calculo(ws: Worksheet) -> None:
    encabezados = [
        "N.º",
        "ID Solicitud",
        "Fecha y hora registro",
        "Tienda",
        "Ciudad",
        "Dirección",
        "Teléfono",
        "Destinatario",
        "Zona",
        "Tipo de envío",
        "Unidades",
        "Peso unitario (kg)",
        "Peso total (kg)",
        "Largo (cm)",
        "Ancho (cm)",
        "Alto (cm)",
        "Tarifa unitaria (COP)",
        "Valor envío (COP)",
        "Contenido",
        "Valor declarado",
        "Referencia",
    ]
    _aplicar_banner(
        ws,
        "DATOS FICTICIOS — Cálculo de ciudad, zona, peso volumétrico (Caja=30) y tarifa",
        len(encabezados),
    )
    _aplicar_encabezados(ws, 2, encabezados)
    ws.freeze_panes = "A3"

    for fila in range(3, 3 + MAX_FILAS_ENVIO):
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 1, f"=IF('Por tienda'!A{fila}=\"\",\"\",'Por tienda'!A{fila})", ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 2, f"=IF(A{fila}=\"\",\"\",'Por tienda'!B{fila})", ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 3, f"=IF(A{fila}=\"\",\"\",'Por tienda'!C{fila})", ALIN_CENTRO, "yyyy-mm-dd hh:mm")
        _estilizar_celda(ws, fila, 4, f"=IF(A{fila}=\"\",\"\",'Por tienda'!F{fila})", ALIN_IZQ)
        _estilizar_celda(ws, fila, 5, f'=IF(A{fila}="","",INDEX(Directorio!$B$3:$B$22,MATCH(D{fila},Directorio!$A$3:$A$22,0)))', ALIN_IZQ)
        _estilizar_celda(ws, fila, 6, f'=IF(A{fila}="","",INDEX(Directorio!$C$3:$C$22,MATCH(D{fila},Directorio!$A$3:$A$22,0)))', ALIN_IZQ)
        _estilizar_celda(ws, fila, 7, f'=IF(A{fila}="","",INDEX(Directorio!$D$3:$D$22,MATCH(D{fila},Directorio!$A$3:$A$22,0)))', ALIN_CENTRO)
        _estilizar_celda(ws, fila, 8, f'=IF(A{fila}="","",INDEX(Directorio!$E$3:$E$22,MATCH(D{fila},Directorio!$A$3:$A$22,0)))', ALIN_IZQ)
        _estilizar_celda(ws, fila, 9, f'=IF(A{fila}="","",INDEX(Ciudades!$B$3:$B$12,MATCH(E{fila},Ciudades!$A$3:$A$12,0)))', ALIN_CENTRO)
        _estilizar_celda(ws, fila, 10, f"=IF(A{fila}=\"\",\"\",'Por tienda'!G{fila})", ALIN_CENTRO)
        _estilizar_celda(ws, fila, 11, f"=IF(A{fila}=\"\",\"\",'Por tienda'!H{fila})", ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 12, f'=IF(A{fila}="","",INDEX(Tarifas!$E$3:$E$11,MATCH(J{fila}&"|"&I{fila},Tarifas!$A$3:$A$11,0)))', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 13, f'=IF(A{fila}="","",K{fila}*L{fila})', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 14, f'=IF(A{fila}="","",INDEX(Tarifas!$F$3:$F$11,MATCH(J{fila}&"|"&I{fila},Tarifas!$A$3:$A$11,0)))', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 15, f'=IF(A{fila}="","",INDEX(Tarifas!$G$3:$G$11,MATCH(J{fila}&"|"&I{fila},Tarifas!$A$3:$A$11,0)))', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 16, f'=IF(A{fila}="","",INDEX(Tarifas!$H$3:$H$11,MATCH(J{fila}&"|"&I{fila},Tarifas!$A$3:$A$11,0)))', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 17, f'=IF(A{fila}="","",INDEX(Tarifas!$D$3:$D$11,MATCH(J{fila}&"|"&I{fila},Tarifas!$A$3:$A$11,0)))', ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila, 18, f'=IF(A{fila}="","",K{fila}*Q{fila})', ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila, 19, f"=IF(A{fila}=\"\",\"\",'Por tienda'!I{fila})", ALIN_IZQ)
        _estilizar_celda(ws, fila, 20, f"=IF(A{fila}=\"\",\"\",'Por tienda'!J{fila})", ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila, 21, f'=IF(A{fila}="","","SOL-"&TEXT(B{fila},"000")&"-T"&\'Por tienda\'!E{fila})', ALIN_CENTRO)

    anchos = {
        1: 7,
        2: 12,
        3: 19,
        4: 20,
        5: 16,
        6: 25,
        7: 15,
        8: 26,
        9: 10,
        10: 14,
        11: 10,
        12: 16,
        13: 15,
        14: 11,
        15: 11,
        16: 11,
        17: 20,
        18: 18,
        19: 28,
        20: 16,
        21: 16,
    }
    _ajustar_anchos(ws, anchos)


def _construir_gestion_masiva(ws: Worksheet, dataset: dict[str, Any]) -> None:
    encabezados = [
        # Plantilla genérica de carga masiva (13 columnas: A..M)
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
        # Control operativo (10 columnas: N..W)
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
    _aplicar_banner(
        ws,
        "DATOS FICTICIOS — Gestión Masiva (A-M: plantilla genérica de 13 columnas | N-W: control operativo)",
        len(encabezados),
    )
    _aplicar_encabezados(ws, 2, encabezados)
    ws.freeze_panes = "A3"

    filas_demo = dataset["gestion_masiva"]
    for idx_fila in range(MAX_FILAS_ENVIO):
        fila = 3 + idx_fila
        ws.row_dimensions[fila].height = 20

        # 13 columnas de plantilla de carga masiva (A..M)
        _estilizar_celda(ws, fila, 1, f'=IF(Calculo!A{fila}="","",Calculo!H{fila})', ALIN_IZQ)
        _estilizar_celda(ws, fila, 2, f'=IF(Calculo!A{fila}="","",Calculo!F{fila})', ALIN_IZQ)
        _estilizar_celda(ws, fila, 3, f'=IF(Calculo!A{fila}="","",Calculo!E{fila})', ALIN_IZQ)
        _estilizar_celda(ws, fila, 4, f'=IF(Calculo!A{fila}="","",Calculo!G{fila})', ALIN_CENTRO)
        _estilizar_celda(ws, fila, 5, f'=IF(Calculo!A{fila}="","",Calculo!J{fila})', ALIN_CENTRO)
        _estilizar_celda(ws, fila, 6, f'=IF(Calculo!A{fila}="","",Calculo!K{fila})', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 7, f'=IF(Calculo!A{fila}="","",Calculo!M{fila})', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 8, f'=IF(Calculo!A{fila}="","",Calculo!N{fila})', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 9, f'=IF(Calculo!A{fila}="","",Calculo!O{fila})', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 10, f'=IF(Calculo!A{fila}="","",Calculo!P{fila})', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 11, f'=IF(Calculo!A{fila}="","",Calculo!T{fila})', ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila, 12, f'=IF(Calculo!A{fila}="","",Calculo!S{fila})', ALIN_IZQ)
        _estilizar_celda(ws, fila, 13, f'=IF(Calculo!A{fila}="","",Calculo!U{fila})', ALIN_CENTRO)

        # Control operativo (N..W)
        _estilizar_celda(ws, fila, 14, f'=IF(Calculo!A{fila}="","",Calculo!A{fila})', ALIN_CENTRO, "0")

        guia_manual = filas_demo[idx_fila]["numero_guia"] if idx_fila < len(filas_demo) else ""
        fecha_atendida = filas_demo[idx_fila]["fecha_atendida"] if idx_fila < len(filas_demo) else None

        _estilizar_celda(ws, fila, 15, guia_manual or None, ALIN_CENTRO)
        _estilizar_celda(ws, fila, 16, f'=IF(N{fila}="","",Calculo!C{fila})', ALIN_CENTRO, "yyyy-mm-dd hh:mm")
        _estilizar_celda(
            ws,
            fila,
            17,
            f'=IF(N{fila}="","",IF(ROUND(MOD(P{fila},1)*1440,0)<ROUND(Parametros!$B$3*1440,0),"Mañana","Tarde"))',
            ALIN_CENTRO,
        )
        _estilizar_celda(ws, fila, 18, f'=IF(N{fila}="","",Calculo!I{fila})', ALIN_CENTRO)
        _estilizar_celda(ws, fila, 19, f'=IF(N{fila}="","",Calculo!J{fila})', ALIN_CENTRO)
        _estilizar_celda(ws, fila, 20, f'=IF(N{fila}="","",Calculo!R{fila})', ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila, 21, fecha_atendida, ALIN_CENTRO, "yyyy-mm-dd")
        _estilizar_celda(
            ws,
            fila,
            22,
            f'=IF(N{fila}="","",IF(LEN(TRIM(O{fila}))>0,"Completada","Pendiente"))',
            ALIN_CENTRO,
        )
        _estilizar_celda(
            ws,
            fila,
            23,
            (
                f'=IF(N{fila}="","",IF(V{fila}="Completada","",'
                f'IF(INT(P{fila})<Parametros!$B$5,"Pendiente de día anterior",'
                f'IF(Q{fila}="Tarde","Pendiente envío después de corte","Pendiente hoy"))))'
            ),
            ALIN_IZQ,
        )

    # Formato condicional solo para la columna Estado (Pendiente: ámbar claro, Completada: verde claro)
    rango_estado = f"V3:V{2 + MAX_FILAS_ENVIO}"
    ws.conditional_formatting.add(
        rango_estado,
        CellIsRule(
            operator="equal",
            formula=['"Pendiente"'],
            fill=RELLENO_PENDIENTE,
            font=FUENTE_PENDIENTE,
        ),
    )
    ws.conditional_formatting.add(
        rango_estado,
        CellIsRule(
            operator="equal",
            formula=['"Completada"'],
            fill=RELLENO_COMPLETADA,
            font=FUENTE_COMPLETADA,
        ),
    )

    anchos = {
        1: 26,
        2: 25,
        3: 16,
        4: 15,
        5: 13,
        6: 10,
        7: 11,
        8: 11,
        9: 11,
        10: 11,
        11: 16,
        12: 28,
        13: 15,
        14: 7,
        15: 18,
        16: 19,
        17: 11,
        18: 10,
        19: 13,
        20: 15,
        21: 15,
        22: 14,
        23: 32,
    }
    _ajustar_anchos(ws, anchos)


def _construir_historico(ws: Worksheet, dataset: dict[str, Any]) -> None:
    encabezados = [
        "ID Histórico",
        "Fecha envío",
        "Tienda",
        "Ciudad",
        "Zona",
        "Tipo de envío",
        "Unidades",
        "Peso (kg)",
        "Valor (COP)",
        "Jornada",
        "Estado",
        "Modalidad",
    ]
    _aplicar_banner(
        ws,
        "DATOS FICTICIOS — Histórico de 300 envíos previos gestionados a mano (comparativo antes/después)",
        len(encabezados),
    )
    _aplicar_encabezados(ws, 2, encabezados)
    ws.freeze_panes = "A3"

    for fila, item in enumerate(dataset["historico"], start=3):
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 1, item["id_historico"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 2, item["fecha_envio"], ALIN_CENTRO, "yyyy-mm-dd")
        _estilizar_celda(ws, fila, 3, item["tienda"], ALIN_IZQ)
        _estilizar_celda(ws, fila, 4, item["ciudad"], ALIN_IZQ)
        _estilizar_celda(ws, fila, 5, item["zona"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 6, item["tipo"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 7, item["unidades"], ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 8, item["peso_total"], ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 9, item["valor"], ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila, 10, item["jornada"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 11, item["estado"], ALIN_CENTRO)
        _estilizar_celda(ws, fila, 12, item["modalidad"], ALIN_CENTRO)

    _ajustar_anchos(
        ws,
        {1: 14, 2: 14, 3: 20, 4: 16, 5: 10, 6: 14, 7: 10, 8: 11, 9: 15, 10: 11, 11: 14, 12: 16},
    )


def _construir_base_bi(ws: Worksheet, dataset: dict[str, Any]) -> None:
    _aplicar_banner(
        ws,
        "DATOS FICTICIOS — Base analítica para Power BI (9 indicadores + tabla unificada actual e histórico)",
        12,
    )
    ws.freeze_panes = "A15"

    fin_gm = 2 + MAX_FILAS_ENVIO       # 122
    fin_hist = 2 + len(dataset["historico"])  # 302

    # Bloque 1: Los 9 indicadores del tablero Power BI (A2:C11)
    _aplicar_encabezados(ws, 2, ["Indicador (9 KPIs Power BI)", "Valor", "Definición"], col_inicio=1)
    kpis = [
        ("1. Total envíos (sistema actual)", f"=COUNT('Gestion Masiva'!N3:N{fin_gm})", "0", "Filas activas en Gestion Masiva"),
        ("2. Envíos completados", f'=COUNTIF(\'Gestion Masiva\'!V3:V{fin_gm},"Completada")', "0", "Con número de guía registrado"),
        ("3. Envíos pendientes", f'=COUNTIF(\'Gestion Masiva\'!V3:V{fin_gm},"Pendiente")', "0", "Sin número de guía asignado"),
        ("4. Tasa de cumplimiento", "=IFERROR(B4/B3,0)", "0.0%", "Completados / Total sistema actual"),
        ("5. Pendientes de día anterior", f'=COUNTIF(\'Gestion Masiva\'!W3:W{fin_gm},"Pendiente de día anterior")', "0", "Alerta de solicitudes rezagadas"),
        ("6. Pendientes después de corte", f'=COUNTIF(\'Gestion Masiva\'!W3:W{fin_gm},"Pendiente envío después de corte")', "0", "Solicitudes del día desde las 12:00"),
        ("7. Valor total envíos actuales (COP)", f"=SUM('Gestion Masiva'!T3:T{fin_gm})", "#,##0", "Suma de valor en Gestion Masiva"),
        ("8. Valor promedio por envío (COP)", "=IFERROR(B9/B3,0)", "#,##0", "Valor total / Total envíos actuales"),
        ("9. Total envíos histórico manual", f"=COUNTA(Historico!A3:A{fin_hist})", "0", "Línea base previa al sistema"),
    ]
    for offset, (nombre, formula, formato, definicion) in enumerate(kpis):
        fila = 3 + offset
        ws.row_dimensions[fila].height = 20
        _estilizar_celda(ws, fila, 1, nombre, ALIN_IZQ, negrita=True)
        _estilizar_celda(ws, fila, 2, formula, ALIN_DER, formato)
        _estilizar_celda(ws, fila, 3, definicion, ALIN_IZQ)

    # Bloque 2: Desglose actual por Zona (E2:G5)
    _aplicar_encabezados(ws, 2, ["Zona", "Envíos", "Valor (COP)"], col_inicio=5)
    for offset, zona in enumerate(["Zona 1", "Zona 2", "Zona 3"]):
        fila = 3 + offset
        _estilizar_celda(ws, fila, 5, zona, ALIN_CENTRO)
        _estilizar_celda(ws, fila, 6, f"=COUNTIF('Gestion Masiva'!$R$3:$R${fin_gm},E{fila})", ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 7, f"=SUMIF('Gestion Masiva'!$R$3:$R${fin_gm},E{fila},'Gestion Masiva'!$T$3:$T${fin_gm})", ALIN_DER, "#,##0")

    # Bloque 3: Desglose actual por Tipo (E7:G10)
    _aplicar_encabezados(ws, 7, ["Tipo de envío", "Envíos", "Valor (COP)"], col_inicio=5)
    for offset, tipo in enumerate(["Caja", "Paquete", "Documento"]):
        fila = 8 + offset
        _estilizar_celda(ws, fila, 5, tipo, ALIN_CENTRO)
        _estilizar_celda(ws, fila, 6, f"=COUNTIF('Gestion Masiva'!$S$3:$S${fin_gm},E{fila})", ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 7, f"=SUMIF('Gestion Masiva'!$S$3:$S${fin_gm},E{fila},'Gestion Masiva'!$T$3:$T${fin_gm})", ALIN_DER, "#,##0")

    # Bloque 4: Desglose por Jornada (I2:K4)
    _aplicar_encabezados(ws, 2, ["Jornada", "Envíos", "Participación"], col_inicio=9)
    for offset, jornada in enumerate(["Mañana", "Tarde"]):
        fila = 3 + offset
        _estilizar_celda(ws, fila, 9, jornada, ALIN_CENTRO)
        _estilizar_celda(ws, fila, 10, f"=COUNTIF('Gestion Masiva'!$Q$3:$Q${fin_gm},I{fila})", ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila, 11, f"=IFERROR(J{fila}/$B$3,0)", ALIN_DER, "0.0%")

    # Bloque 5: Comparativo Antes vs. Después (I7:K9)
    _aplicar_encabezados(ws, 7, ["Modalidad", "Envíos", "Valor total (COP)"], col_inicio=9)
    _estilizar_celda(ws, 8, 9, "Manual (antes)", ALIN_IZQ)
    _estilizar_celda(ws, 8, 10, "=B11", ALIN_CENTRO, "0")
    _estilizar_celda(ws, 8, 11, f"=SUM(Historico!I3:I{fin_hist})", ALIN_DER, "#,##0")
    _estilizar_celda(ws, 9, 9, "Sistema actual", ALIN_IZQ)
    _estilizar_celda(ws, 9, 10, "=B3", ALIN_CENTRO, "0")
    _estilizar_celda(ws, 9, 11, "=B9", ALIN_DER, "#,##0")

    # Tabla unificada plana para Power BI (Fila 14 encabezados, 15..134 actual, 135..434 histórico)
    enc_tabla = [
        "Origen",
        "Referencia",
        "Fecha",
        "Tienda",
        "Ciudad",
        "Zona",
        "Tipo de envío",
        "Unidades",
        "Valor (COP)",
        "Jornada",
        "Estado",
        "Observación",
    ]
    _aplicar_encabezados(ws, 14, enc_tabla, col_inicio=1)

    fila_dest = 15
    for r_gm in range(3, fin_gm + 1):
        ws.row_dimensions[fila_dest].height = 20
        _estilizar_celda(ws, fila_dest, 1, f'=IF(\'Gestion Masiva\'!N{r_gm}="","","Sistema actual")', ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 2, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!M{r_gm})', ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 3, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",INT(\'Gestion Masiva\'!P{r_gm}))', ALIN_CENTRO, "yyyy-mm-dd")
        _estilizar_celda(ws, fila_dest, 4, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",Calculo!D{r_gm})', ALIN_IZQ)
        _estilizar_celda(ws, fila_dest, 5, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!C{r_gm})', ALIN_IZQ)
        _estilizar_celda(ws, fila_dest, 6, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!R{r_gm})', ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 7, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!S{r_gm})', ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 8, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!F{r_gm})', ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila_dest, 9, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!T{r_gm})', ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila_dest, 10, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!Q{r_gm})', ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 11, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!V{r_gm})', ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 12, f'=IF(\'Gestion Masiva\'!N{r_gm}="","",\'Gestion Masiva\'!W{r_gm})', ALIN_IZQ)
        fila_dest += 1

    for r_h in range(3, fin_hist + 1):
        ws.row_dimensions[fila_dest].height = 20
        _estilizar_celda(ws, fila_dest, 1, f"=Historico!L{r_h}", ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 2, f"=Historico!A{r_h}", ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 3, f"=Historico!B{r_h}", ALIN_CENTRO, "yyyy-mm-dd")
        _estilizar_celda(ws, fila_dest, 4, f"=Historico!C{r_h}", ALIN_IZQ)
        _estilizar_celda(ws, fila_dest, 5, f"=Historico!D{r_h}", ALIN_IZQ)
        _estilizar_celda(ws, fila_dest, 6, f"=Historico!E{r_h}", ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 7, f"=Historico!F{r_h}", ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 8, f"=Historico!G{r_h}", ALIN_CENTRO, "0")
        _estilizar_celda(ws, fila_dest, 9, f"=Historico!I{r_h}", ALIN_DER, "#,##0")
        _estilizar_celda(ws, fila_dest, 10, f"=Historico!J{r_h}", ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 11, f"=Historico!K{r_h}", ALIN_CENTRO)
        _estilizar_celda(ws, fila_dest, 12, "", ALIN_IZQ)
        fila_dest += 1

    _ajustar_anchos(
        ws,
        {
            1: 34,
            2: 16,
            3: 32,
            4: 20,
            5: 16,
            6: 12,
            7: 15,
            8: 10,
            9: 16,
            10: 12,
            11: 16,
            12: 32,
        },
    )


def construir_libro(ruta_salida: Path, dataset: dict[str, Any] | None = None) -> Path:
    """Construye y guarda el archivo Solicitudes_envio_DEMO.xlsx."""
    datos = dataset if dataset is not None else generar_dataset()
    wb = openpyxl.Workbook()

    ws_leeme = wb.active
    ws_leeme.title = "LEEME"
    ws_respuestas = wb.create_sheet("Respuestas")
    ws_por_tienda = wb.create_sheet("Por tienda")
    ws_directorio = wb.create_sheet("Directorio")
    ws_ciudades = wb.create_sheet("Ciudades")
    ws_tarifas = wb.create_sheet("Tarifas")
    ws_parametros = wb.create_sheet("Parametros")
    ws_calculo = wb.create_sheet("Calculo")
    ws_gestion = wb.create_sheet("Gestion Masiva")
    ws_historico = wb.create_sheet("Historico")
    ws_base_bi = wb.create_sheet("BaseBI")

    _construir_leeme(ws_leeme, datos)
    _construir_respuestas(ws_respuestas, datos)
    _construir_por_tienda(ws_por_tienda)
    _construir_directorio(ws_directorio, datos)
    _construir_ciudades(ws_ciudades, datos)
    _construir_tarifas(ws_tarifas, datos)
    _construir_parametros(ws_parametros, datos)
    _construir_calculo(ws_calculo)
    _construir_gestion_masiva(ws_gestion, datos)
    _construir_historico(ws_historico, datos)
    _construir_base_bi(ws_base_bi, datos)

    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta_salida)
    return ruta_salida


def main() -> None:
    ruta_salida = Path(__file__).resolve().parent / "Solicitudes_envio_DEMO.xlsx"
    construir_libro(ruta_salida)
    print(AVISO_FICTICIO)
    print(f"Libro generado: {ruta_salida}")


if __name__ == "__main__":
    main()

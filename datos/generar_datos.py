"""
DATOS FICTICIOS — Generador determinista de datos de muestra para
«Sistema de solicitudes de envío (copia de muestra pública)».

Todos los registros, tiendas, tarifas, direcciones, teléfonos y envíos
generados por este módulo son 100 % inventados con semilla fija.
"""

from __future__ import annotations

import csv
import json
import random
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any

AVISO_FICTICIO = (
    "DATOS FICTICIOS — Copia de muestra pública sin información real del sistema en uso."
)

SEMILLA_DEFECTO = 20261123
FECHA_REFERENCIA_DEFECTO = date(2026, 12, 4)
HORA_CORTE_DEFECTO = time(12, 0)
PESO_VOLUMETRICO_CAJA = 30
PESO_PAQUETE = 5
PESO_DOCUMENTO = 1
TELEFONO_FICTICIO = "300 000 0000"

CIUDADES_BASE: list[dict[str, Any]] = [
    {"ciudad": "Bogotá", "zona": "Zona 1", "dias_estimados": 1},
    {"ciudad": "Ibagué", "zona": "Zona 1", "dias_estimados": 1},
    {"ciudad": "Villavicencio", "zona": "Zona 1", "dias_estimados": 1},
    {"ciudad": "Medellín", "zona": "Zona 2", "dias_estimados": 2},
    {"ciudad": "Cali", "zona": "Zona 2", "dias_estimados": 2},
    {"ciudad": "Pereira", "zona": "Zona 2", "dias_estimados": 2},
    {"ciudad": "Bucaramanga", "zona": "Zona 2", "dias_estimados": 2},
    {"ciudad": "Barranquilla", "zona": "Zona 3", "dias_estimados": 3},
    {"ciudad": "Cartagena", "zona": "Zona 3", "dias_estimados": 3},
    {"ciudad": "Cúcuta", "zona": "Zona 3", "dias_estimados": 3},
]

NOMBRES_TIENDAS: list[str] = [
    "Tienda Centro 01",
    "Tienda Norte 02",
    "Tienda Sur 03",
    "Tienda Oeste 04",
    "Tienda Este 05",
    "Tienda Plaza 06",
    "Tienda Parque 07",
    "Tienda Avenida 08",
    "Tienda Galería 09",
    "Tienda Mirador 10",
    "Tienda Estación 11",
    "Tienda Puerto 12",
    "Tienda Bosque 13",
    "Tienda Valle 14",
    "Tienda Colina 15",
    "Tienda Ribera 16",
    "Tienda Jardín 17",
    "Tienda Alameda 18",
    "Tienda Portal 19",
    "Tienda Bulevar 20",
]

TARIFAS_BASE: list[dict[str, Any]] = [
    {
        "tipo": "Documento",
        "zona": "Zona 1",
        "tarifa": 10000,
        "peso_unitario": PESO_DOCUMENTO,
        "largo_cm": 30,
        "ancho_cm": 22,
        "alto_cm": 2,
    },
    {
        "tipo": "Documento",
        "zona": "Zona 2",
        "tarifa": 12000,
        "peso_unitario": PESO_DOCUMENTO,
        "largo_cm": 30,
        "ancho_cm": 22,
        "alto_cm": 2,
    },
    {
        "tipo": "Documento",
        "zona": "Zona 3",
        "tarifa": 15000,
        "peso_unitario": PESO_DOCUMENTO,
        "largo_cm": 30,
        "ancho_cm": 22,
        "alto_cm": 2,
    },
    {
        "tipo": "Paquete",
        "zona": "Zona 1",
        "tarifa": 18000,
        "peso_unitario": PESO_PAQUETE,
        "largo_cm": 30,
        "ancho_cm": 25,
        "alto_cm": 15,
    },
    {
        "tipo": "Paquete",
        "zona": "Zona 2",
        "tarifa": 22000,
        "peso_unitario": PESO_PAQUETE,
        "largo_cm": 30,
        "ancho_cm": 25,
        "alto_cm": 15,
    },
    {
        "tipo": "Paquete",
        "zona": "Zona 3",
        "tarifa": 28000,
        "peso_unitario": PESO_PAQUETE,
        "largo_cm": 30,
        "ancho_cm": 25,
        "alto_cm": 15,
    },
    {
        "tipo": "Caja",
        "zona": "Zona 1",
        "tarifa": 35000,
        "peso_unitario": PESO_VOLUMETRICO_CAJA,
        "largo_cm": 50,
        "ancho_cm": 40,
        "alto_cm": 35,
    },
    {
        "tipo": "Caja",
        "zona": "Zona 2",
        "tarifa": 45000,
        "peso_unitario": PESO_VOLUMETRICO_CAJA,
        "largo_cm": 50,
        "ancho_cm": 40,
        "alto_cm": 35,
    },
    {
        "tipo": "Caja",
        "zona": "Zona 3",
        "tarifa": 55000,
        "peso_unitario": PESO_VOLUMETRICO_CAJA,
        "largo_cm": 50,
        "ancho_cm": 40,
        "alto_cm": 35,
    },
]

SOLICITANTES_DEMO: list[str] = [
    "Operaciones Demo",
    "Despachos Demo",
    "Logística Demo",
    "Coordinación Demo",
]

CONTENIDOS_POR_TIPO: dict[str, list[str]] = {
    "Documento": [
        "Documentos internos ficticios",
        "Formatos impresos de muestra",
        "Actas operativas ficticias",
    ],
    "Paquete": [
        "Insumos de oficina ficticios",
        "Material de empaque ficticio",
        "Accesorios operativos de muestra",
    ],
    "Caja": [
        "Material publicitario ficticio",
        "Suministros operativos ficticios",
        "Dotación general de muestra",
    ],
}

VALORES_DECLARADOS_POR_TIPO: dict[str, list[int]] = {
    "Documento": [20000, 30000, 50000],
    "Paquete": [80000, 100000, 150000, 200000],
    "Caja": [250000, 300000, 400000, 500000],
}

COMENTARIOS_VALIDOS: list[str] = [
    "Envío programado (datos ficticios)",
    "Reposición estándar (datos ficticios)",
    "Solicitud regular de tienda (datos ficticios)",
    "Despacho planificado (datos ficticios)",
]

IDS_PRUEBA_DEFECTO: list[int] = [5, 19, 33]


def construir_directorio() -> list[dict[str, Any]]:
    """Genera el directorio de 20 tiendas ficticias distribuidas en 10 ciudades."""
    ciudades_ordenadas = [c["ciudad"] for c in CIUDADES_BASE]
    directorio: list[dict[str, Any]] = []
    for idx, nombre in enumerate(NOMBRES_TIENDAS, start=1):
        ciudad = ciudades_ordenadas[(idx - 1) % len(ciudades_ordenadas)]
        direccion = f"Calle Ficticia {idx} # {idx + 1}-{idx + 2}"
        directorio.append(
            {
                "tienda": nombre,
                "ciudad": ciudad,
                "direccion": direccion,
                "telefono": TELEFONO_FICTICIO,
                "destinatario": f"Encargado {nombre}",
            }
        )
    return directorio


def calcular_jornada(
    fecha_hora: datetime, hora_corte: time = HORA_CORTE_DEFECTO
) -> str:
    """Devuelve 'Mañana' si la hora es estrictamente menor que el corte (12:00); si no, 'Tarde'."""
    minutos_registro = fecha_hora.hour * 60 + fecha_hora.minute
    minutos_corte = hora_corte.hour * 60 + hora_corte.minute
    return "Mañana" if minutos_registro < minutos_corte else "Tarde"


def calcular_observacion(
    fecha_hora: datetime,
    estado: str,
    fecha_referencia: date = FECHA_REFERENCIA_DEFECTO,
    hora_corte: time = HORA_CORTE_DEFECTO,
) -> str:
    """
    Calcula la observación automática equivalente a la fórmula de «Gestion Masiva»:
    - Completada -> ""
    - Pendiente con fecha anterior a fecha_referencia -> "Pendiente de día anterior"
    - Pendiente del mismo día en jornada Tarde (>= 12:00) -> "Pendiente envío después de corte"
    - Pendiente del mismo día en jornada Mañana (< 12:00) -> "Pendiente hoy"
    """
    if estado == "Completada":
        return ""
    if fecha_hora.date() < fecha_referencia:
        return "Pendiente de día anterior"
    if calcular_jornada(fecha_hora, hora_corte) == "Tarde":
        return "Pendiente envío después de corte"
    return "Pendiente hoy"


def _generar_bloque_tienda(
    rng: random.Random,
    tienda: str,
    forzar_tipo: str | None = None,
) -> dict[str, Any]:
    tipo = forzar_tipo or rng.choices(
        ["Caja", "Paquete", "Documento"], weights=[0.4, 0.4, 0.2], k=1
    )[0]
    unidades = rng.randint(1, 3) if tipo != "Documento" else rng.randint(1, 2)
    contenido = rng.choice(CONTENIDOS_POR_TIPO[tipo])
    valor_declarado = rng.choice(VALORES_DECLARADOS_POR_TIPO[tipo])
    return {
        "tienda": tienda,
        "tipo": tipo,
        "unidades": unidades,
        "contenido": contenido,
        "valor_declarado": valor_declarado,
    }


def generar_respuestas(
    directorio: list[dict[str, Any]],
    semilla: int = SEMILLA_DEFECTO,
    fecha_referencia: date = FECHA_REFERENCIA_DEFECTO,
    total_respuestas: int = 40,
) -> tuple[list[dict[str, Any]], list[int]]:
    """
    Genera 40 respuestas de formulario ficticias de las últimas 3 semanas.
    Incluye solicitudes con 1, 2 y 3 tiendas, 3 respuestas marcadas como prueba
    y casos borde de hora (11:59, 12:00 y día anterior).
    """
    rng = random.Random(semilla)
    nombres_tiendas = [d["tienda"] for d in directorio]
    ids_excluidos = list(IDS_PRUEBA_DEFECTO)

    # Plan de marcas de tiempo determinista en los últimos 21 días (ordenado al final)
    # Reservamos las últimas 6 respuestas para casos demostrativos claros:
    # - 2 del día anterior (pendientes)
    # - 4 del día de referencia (incluyendo exactamente 11:59 y 12:00)
    timestamps: list[datetime] = []
    for i in range(total_respuestas - 6):
        dias_atras = int(round(20 - (i * 18.0 / max(1, total_respuestas - 7))))
        dias_atras = max(2, min(20, dias_atras))
        fecha_resp = fecha_referencia - timedelta(days=dias_atras)
        hora = rng.randint(8, 17)
        minuto = rng.randint(0, 59)
        timestamps.append(datetime.combine(fecha_resp, time(hora, minuto)))

    timestamps.sort()
    # Casos borde controlados en las últimas 6 respuestas
    timestamps.extend(
        [
            datetime.combine(fecha_referencia - timedelta(days=1), time(9, 45)),
            datetime.combine(fecha_referencia - timedelta(days=1), time(15, 20)),
            datetime.combine(fecha_referencia, time(9, 15)),
            datetime.combine(fecha_referencia, time(11, 59)),
            datetime.combine(fecha_referencia, time(12, 0)),
            datetime.combine(fecha_referencia, time(14, 30)),
        ]
    )

    respuestas: list[dict[str, Any]] = []
    for idx in range(1, total_respuestas + 1):
        es_prueba = idx in ids_excluidos
        hora_fin = timestamps[idx - 1]
        hora_inicio = hora_fin - timedelta(minutes=rng.randint(2, 5))

        if idx == 38:
            # Caso borde 11:59 -> 1 tienda
            n_tiendas = 1
        elif idx == 39:
            # Caso borde 12:00 -> 2 tiendas
            n_tiendas = 2
        elif idx == 19:
            # Respuesta de prueba con 2 tiendas para validar exclusión completa
            n_tiendas = 2
        else:
            n_tiendas = rng.choices([1, 2, 3], weights=[0.50, 0.32, 0.18], k=1)[0]

        tiendas_elegidas = rng.sample(nombres_tiendas, k=n_tiendas)
        bloques: list[dict[str, Any] | None] = []
        for pos in range(3):
            if pos < n_tiendas:
                bloques.append(_generar_bloque_tienda(rng, tiendas_elegidas[pos]))
            else:
                bloques.append(None)

        comentario = (
            "PRUEBA DE FORMULARIO — excluir sin borrar (datos ficticios)"
            if es_prueba
            else rng.choice(COMENTARIOS_VALIDOS)
        )

        respuestas.append(
            {
                "id": idx,
                "hora_inicio": hora_inicio,
                "hora_finalizacion": hora_fin,
                "solicitante": rng.choice(SOLICITANTES_DEMO),
                "es_prueba": "Sí" if es_prueba else "No",
                "comentarios": comentario,
                "cantidad_tiendas": n_tiendas,
                "bloques": bloques,
            }
        )

    return respuestas, ids_excluidos


def expandir_por_tienda(
    respuestas: list[dict[str, Any]],
    ids_excluidos: list[int],
) -> list[dict[str, Any]]:
    """
    Expande cada solicitud válida (no excluida) en tantas filas como tiendas tenga.
    """
    excluidos_set = set(ids_excluidos)
    filas: list[dict[str, Any]] = []
    consecutivo = 0
    for resp in respuestas:
        if resp["id"] in excluidos_set:
            continue
        for num_bloque, bloque in enumerate(resp["bloques"], start=1):
            if bloque is None:
                continue
            consecutivo += 1
            filas.append(
                {
                    "numero": consecutivo,
                    "id_solicitud": resp["id"],
                    "fecha_hora_registro": resp["hora_finalizacion"],
                    "solicitante": resp["solicitante"],
                    "bloque": num_bloque,
                    "tienda": bloque["tienda"],
                    "tipo": bloque["tipo"],
                    "unidades": bloque["unidades"],
                    "contenido": bloque["contenido"],
                    "valor_declarado": bloque["valor_declarado"],
                    "comentarios": resp["comentarios"],
                }
            )
    return filas


def calcular_gestion_masiva(
    filas_por_tienda: list[dict[str, Any]],
    directorio: list[dict[str, Any]],
    ciudades: list[dict[str, Any]],
    tarifas: list[dict[str, Any]],
    fecha_referencia: date = FECHA_REFERENCIA_DEFECTO,
    hora_corte: time = HORA_CORTE_DEFECTO,
) -> list[dict[str, Any]]:
    """
    Replica en Python el cálculo completo de «Calculo» y «Gestion Masiva»
    para alimentar datos operativos de demo (guías manuales) y validar fórmulas.
    """
    dir_por_tienda = {d["tienda"]: d for d in directorio}
    zona_por_ciudad = {c["ciudad"]: c["zona"] for c in ciudades}
    tarifa_por_clave = {(t["tipo"], t["zona"]): t for t in tarifas}

    total_filas = len(filas_por_tienda)
    filas_gm: list[dict[str, Any]] = []

    for idx, fila in enumerate(filas_por_tienda, start=1):
        info_dir = dir_por_tienda[fila["tienda"]]
        ciudad = info_dir["ciudad"]
        zona = zona_por_ciudad[ciudad]
        info_tarifa = tarifa_por_clave[(fila["tipo"], zona)]

        peso_unitario = info_tarifa["peso_unitario"]
        peso_total = fila["unidades"] * peso_unitario
        tarifa_unitaria = info_tarifa["tarifa"]
        valor_envio = fila["unidades"] * tarifa_unitaria
        referencia = f"SOL-{fila['id_solicitud']:03d}-T{fila['bloque']}"

        fecha_reg: datetime = fila["fecha_hora_registro"]
        jornada = calcular_jornada(fecha_reg, hora_corte)

        # En la demo: las solicitudes anteriores a los últimos 2 días están en su mayoría
        # completadas (excepto 1 antigua pendiente), y las últimas del día anterior y hoy
        # muestran todos los estados y observaciones automáticas.
        id_sol = fila["id_solicitud"]
        if id_sol in (35, 36, 38, 39, 40) or (id_sol == 30 and fila["bloque"] == 1):
            numero_guia = ""
            fecha_atendida: date | None = None
            estado = "Pendiente"
        else:
            numero_guia = f"GUIA-DEMO-{idx:04d}"
            estado = "Completada"
            # Dejamos 2 filas completadas sin fecha atendida para demostrar el Office Script
            if id_sol == 37:
                fecha_atendida = None
            else:
                fecha_atendida = min(fecha_referencia, fecha_reg.date() + timedelta(days=1))

        observacion = calcular_observacion(
            fecha_reg, estado, fecha_referencia=fecha_referencia, hora_corte=hora_corte
        )

        filas_gm.append(
            {
                "numero": fila["numero"],
                "id_solicitud": id_sol,
                "destinatario": info_dir["destinatario"],
                "direccion": info_dir["direccion"],
                "ciudad": ciudad,
                "telefono": info_dir["telefono"],
                "tipo": fila["tipo"],
                "unidades": fila["unidades"],
                "peso_unitario": peso_unitario,
                "peso_total": peso_total,
                "largo_cm": info_tarifa["largo_cm"],
                "ancho_cm": info_tarifa["ancho_cm"],
                "alto_cm": info_tarifa["alto_cm"],
                "valor_declarado": fila["valor_declarado"],
                "contenido": fila["contenido"],
                "referencia": referencia,
                "numero_guia": numero_guia,
                "fecha_hora_registro": fecha_reg,
                "jornada": jornada,
                "zona": zona,
                "tarifa_unitaria": tarifa_unitaria,
                "valor": valor_envio,
                "fecha_atendida": fecha_atendida,
                "estado": estado,
                "observacion": observacion,
                "tienda": fila["tienda"],
                "total_filas_referencia": total_filas,
            }
        )

    return filas_gm


def generar_historico(
    directorio: list[dict[str, Any]],
    ciudades: list[dict[str, Any]],
    tarifas: list[dict[str, Any]],
    semilla: int = SEMILLA_DEFECTO,
    fecha_referencia: date = FECHA_REFERENCIA_DEFECTO,
    total_registros: int = 300,
) -> list[dict[str, Any]]:
    """
    Genera 300 envíos ficticios históricos (modalidad manual previa al sistema)
    para comparación antes y después en Power BI.
    """
    rng = random.Random(semilla + 999)
    zona_por_ciudad = {c["ciudad"]: c["zona"] for c in ciudades}
    tarifa_por_clave = {(t["tipo"], t["zona"]): t for t in tarifas}

    fecha_inicio_hist = fecha_referencia - timedelta(days=110)
    rango_dias = 88  # hasta 22 días antes de la fecha de referencia

    fechas = sorted(
        fecha_inicio_hist + timedelta(days=rng.randint(0, rango_dias))
        for _ in range(total_registros)
    )

    historico: list[dict[str, Any]] = []
    for idx, fecha_envio in enumerate(fechas, start=1):
        info_dir = rng.choice(directorio)
        ciudad = info_dir["ciudad"]
        zona = zona_por_ciudad[ciudad]
        tipo = rng.choices(["Caja", "Paquete", "Documento"], weights=[0.42, 0.38, 0.20], k=1)[0]
        unidades = rng.randint(1, 3) if tipo != "Documento" else rng.randint(1, 2)
        info_tarifa = tarifa_por_clave[(tipo, zona)]
        peso_total = unidades * info_tarifa["peso_unitario"]
        valor_envio = unidades * info_tarifa["tarifa"]
        jornada = rng.choices(["Mañana", "Tarde"], weights=[0.55, 0.45], k=1)[0]

        historico.append(
            {
                "id_historico": f"HIST-{idx:04d}",
                "fecha_envio": fecha_envio,
                "tienda": info_dir["tienda"],
                "ciudad": ciudad,
                "zona": zona,
                "tipo": tipo,
                "unidades": unidades,
                "peso_total": peso_total,
                "valor": valor_envio,
                "jornada": jornada,
                "estado": "Completada",
                "modalidad": "Manual (antes)",
            }
        )
    return historico


def generar_dataset(
    semilla: int = SEMILLA_DEFECTO,
    fecha_referencia: date = FECHA_REFERENCIA_DEFECTO,
) -> dict[str, Any]:
    """Genera el conjunto completo de datos ficticios con semilla fija."""
    directorio = construir_directorio()
    ciudades = [dict(c) for c in CIUDADES_BASE]
    tarifas = [dict(t) for t in TARIFAS_BASE]
    respuestas, ids_excluidos = generar_respuestas(
        directorio=directorio,
        semilla=semilla,
        fecha_referencia=fecha_referencia,
    )
    por_tienda = expandir_por_tienda(respuestas, ids_excluidos)
    gestion_masiva = calcular_gestion_masiva(
        filas_por_tienda=por_tienda,
        directorio=directorio,
        ciudades=ciudades,
        tarifas=tarifas,
        fecha_referencia=fecha_referencia,
    )
    historico = generar_historico(
        directorio=directorio,
        ciudades=ciudades,
        tarifas=tarifas,
        semilla=semilla,
        fecha_referencia=fecha_referencia,
    )
    return {
        "aviso": AVISO_FICTICIO,
        "semilla": semilla,
        "fecha_referencia": fecha_referencia,
        "hora_corte": HORA_CORTE_DEFECTO,
        "peso_volumetrico_caja": PESO_VOLUMETRICO_CAJA,
        "directorio": directorio,
        "ciudades": ciudades,
        "tarifas": tarifas,
        "ids_excluidos": ids_excluidos,
        "respuestas": respuestas,
        "por_tienda": por_tienda,
        "gestion_masiva": gestion_masiva,
        "historico": historico,
    }


def _serializar_valor(valor: Any) -> Any:
    if isinstance(valor, datetime):
        return valor.strftime("%Y-%m-%d %H:%M")
    if isinstance(valor, date):
        return valor.strftime("%Y-%m-%d")
    if isinstance(valor, time):
        return valor.strftime("%H:%M")
    return valor


def _convertir_serializable(obj: Any) -> Any:
    if isinstance(obj, dict):
        return {k: _convertir_serializable(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_convertir_serializable(x) for x in obj]
    return _serializar_valor(obj)


def leer_csv_flexible(ruta: Path) -> list[dict[str, str]]:
    """
    Lee un CSV aceptando tanto coma (,) como formato Excel en español (;),
    saltando líneas iniciales de aviso 'DATOS FICTICIOS'.
    """
    texto = ruta.read_text(encoding="utf-8-sig")
    lineas = [ln for ln in texto.splitlines() if ln.strip()]
    if lineas and "DATOS FICTICIOS" in lineas[0].upper():
        lineas = lineas[1:]
    if not lineas:
        return []
    delimitador = ";" if lineas[0].count(";") >= lineas[0].count(",") else ","
    lector = csv.DictReader(lineas, delimiter=delimitador)
    return list(lector)


def guardar_dataset(dataset: dict[str, Any], carpeta_salida: Path) -> list[Path]:
    """
    Exporta el conjunto ficticio a JSON y CSVs en `carpeta_salida`.
    Cada archivo lleva explícitamente la marca «DATOS FICTICIOS».
    """
    carpeta_salida.mkdir(parents=True, exist_ok=True)
    creados: list[Path] = []

    ruta_json = carpeta_salida / "dataset_ficticio.json"
    ruta_json.write_text(
        json.dumps(_convertir_serializable(dataset), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    creados.append(ruta_json)

    # Exportar CSVs de referencia (formato Excel español con ';', UTF-8-SIG y marca DATOS FICTICIOS)
    def escribir_csv(nombre: str, encabezados: list[str], filas: list[list[Any]]) -> None:
        ruta = carpeta_salida / nombre
        with ruta.open("w", encoding="utf-8-sig", newline="") as f:
            f.write(f"# {AVISO_FICTICIO}\n")
            escritor = csv.writer(f, delimiter=";")
            escritor.writerow(encabezados)
            for fila in filas:
                escritor.writerow([_serializar_valor(v) if v is not None else "" for v in fila])
        creados.append(ruta)

    escribir_csv(
        "directorio_ficticio.csv",
        ["Tienda", "Ciudad", "Dirección", "Teléfono", "Destinatario"],
        [
            [d["tienda"], d["ciudad"], d["direccion"], d["telefono"], d["destinatario"]]
            for d in dataset["directorio"]
        ],
    )

    escribir_csv(
        "tarifas_ficticias.csv",
        ["Tipo de envío", "Zona", "Tarifa unitaria (COP)", "Peso estándar (kg)", "Largo (cm)", "Ancho (cm)", "Alto (cm)"],
        [
            [
                t["tipo"],
                t["zona"],
                t["tarifa"],
                t["peso_unitario"],
                t["largo_cm"],
                t["ancho_cm"],
                t["alto_cm"],
            ]
            for t in dataset["tarifas"]
        ],
    )

    enc_resp = [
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
    filas_resp: list[list[Any]] = []
    for r in dataset["respuestas"]:
        fila = [
            r["id"],
            r["hora_inicio"],
            r["hora_finalizacion"],
            r["solicitante"],
            r["es_prueba"],
            r["comentarios"],
            r["cantidad_tiendas"],
        ]
        for b in r["bloques"]:
            if b is None:
                fila.extend(["", "", "", "", ""])
            else:
                fila.extend(
                    [b["tienda"], b["tipo"], b["unidades"], b["contenido"], b["valor_declarado"]]
                )
        filas_resp.append(fila)
    escribir_csv("respuestas_ficticias.csv", enc_resp, filas_resp)

    escribir_csv(
        "historico_ficticio.csv",
        [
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
        ],
        [
            [
                h["id_historico"],
                h["fecha_envio"],
                h["tienda"],
                h["ciudad"],
                h["zona"],
                h["tipo"],
                h["unidades"],
                h["peso_total"],
                h["valor"],
                h["jornada"],
                h["estado"],
                h["modalidad"],
            ]
            for h in dataset["historico"]
        ],
    )

    return creados


def main() -> None:
    carpeta_salida = Path(__file__).resolve().parent / "salida"
    dataset = generar_dataset()
    archivos = guardar_dataset(dataset, carpeta_salida)
    print(AVISO_FICTICIO)
    print(f"Tiendas ficticias: {len(dataset['directorio'])}")
    print(f"Respuestas totales: {len(dataset['respuestas'])} (excluidas: {dataset['ids_excluidos']})")
    print(f"Filas válidas en Por tienda / Gestion Masiva: {len(dataset['gestion_masiva'])}")
    print(f"Registros en Historico: {len(dataset['historico'])}")
    print(f"Archivos escritos ({len(archivos)}): {[a.name for a in archivos]}")


if __name__ == "__main__":
    main()

"""
DATOS FICTICIOS — Pruebas de generación determinista, expansión por tienda,
exclusión de pruebas, reglas de corte/observación y tabla de tarifas.
"""

from __future__ import annotations

import sys
from datetime import date, datetime, time
from pathlib import Path

import pytest

RAIZ_REPO = Path(__file__).resolve().parent.parent
if str(RAIZ_REPO) not in sys.path:
    sys.path.insert(0, str(RAIZ_REPO))

from datos.generar_datos import (  # noqa: E402
    CIUDADES_BASE,
    FECHA_REFERENCIA_DEFECTO,
    PESO_VOLUMETRICO_CAJA,
    SEMILLA_DEFECTO,
    TARIFAS_BASE,
    TELEFONO_FICTICIO,
    calcular_jornada,
    calcular_observacion,
    expandir_por_tienda,
    generar_dataset,
    guardar_dataset,
    leer_csv_flexible,
)


def test_semilla_fija_da_siempre_los_mismos_datos() -> None:
    ds1 = generar_dataset(semilla=SEMILLA_DEFECTO)
    ds2 = generar_dataset(semilla=SEMILLA_DEFECTO)
    assert ds1 == ds2


def test_volumen_y_reglas_datos_ficticios() -> None:
    ds = generar_dataset()
    assert "DATOS FICTICIOS" in ds["aviso"]
    assert len(ds["directorio"]) == 20
    assert len(ds["ciudades"]) == 10
    assert {c["zona"] for c in ds["ciudades"]} == {"Zona 1", "Zona 2", "Zona 3"}
    assert len(ds["respuestas"]) == 40
    assert len(ds["ids_excluidos"]) == 3
    assert len(ds["historico"]) == 300

    ciudades_esperadas = {
        "Bogotá",
        "Medellín",
        "Cali",
        "Barranquilla",
        "Bucaramanga",
        "Pereira",
        "Cartagena",
        "Cúcuta",
        "Ibagué",
        "Villavicencio",
    }
    assert {c["ciudad"] for c in ds["ciudades"]} == ciudades_esperadas

    for tienda in ds["directorio"]:
        assert tienda["tienda"].startswith("Tienda ")
        assert tienda["telefono"] == TELEFONO_FICTICIO
        assert tienda["direccion"].startswith("Calle Ficticia ")


def test_cada_solicitud_de_n_tiendas_da_n_filas() -> None:
    ds = generar_dataset()
    excluidos = set(ds["ids_excluidos"])
    conteo_por_solicitud: dict[int, int] = {}
    for fila in ds["por_tienda"]:
        conteo_por_solicitud[fila["id_solicitud"]] = (
            conteo_por_solicitud.get(fila["id_solicitud"], 0) + 1
        )

    # Verifica que hay variedad de solicitudes con 1, 2 y 3 tiendas
    cantidades_presentes = {
        r["cantidad_tiendas"] for r in ds["respuestas"] if r["id"] not in excluidos
    }
    assert cantidades_presentes == {1, 2, 3}

    for resp in ds["respuestas"]:
        if resp["id"] in excluidos:
            continue
        tiendas_no_vacias = sum(1 for b in resp["bloques"] if b is not None)
        assert tiendas_no_vacias == resp["cantidad_tiendas"]
        assert conteo_por_solicitud[resp["id"]] == resp["cantidad_tiendas"]


def test_respuestas_de_prueba_quedan_fuera() -> None:
    ds = generar_dataset()
    excluidos = set(ds["ids_excluidos"])
    assert len(excluidos) == 3

    # Las respuestas de prueba siguen en Respuestas (no se borran)
    ids_en_respuestas = {r["id"] for r in ds["respuestas"]}
    assert excluidos.issubset(ids_en_respuestas)

    # Pero NO aparecen en Por tienda ni en Gestion Masiva
    ids_en_por_tienda = {f["id_solicitud"] for f in ds["por_tienda"]}
    ids_en_gm = {f["id_solicitud"] for f in ds["gestion_masiva"]}
    assert excluidos.isdisjoint(ids_en_por_tienda)
    assert excluidos.isdisjoint(ids_en_gm)

    # También prueba expansión directa con lista personalizada
    expandidas = expandir_por_tienda(ds["respuestas"], ids_excluidos=[1, 2, 3])
    assert {1, 2, 3}.isdisjoint({f["id_solicitud"] for f in expandidas})


@pytest.mark.parametrize(
    ("fecha_hora", "estado", "jornada_esperada", "obs_esperada"),
    [
        # Caso borde 11:59 (antes de corte -> Mañana, Pendiente hoy)
        (datetime(2026, 12, 4, 11, 59), "Pendiente", "Mañana", "Pendiente hoy"),
        # Caso borde 12:00 exacto (en/después de corte -> Tarde, después de corte)
        (
            datetime(2026, 12, 4, 12, 0),
            "Pendiente",
            "Tarde",
            "Pendiente envío después de corte",
        ),
        # Caso borde 12:01 (después de corte)
        (
            datetime(2026, 12, 4, 12, 1),
            "Pendiente",
            "Tarde",
            "Pendiente envío después de corte",
        ),
        # Día anterior en la mañana -> Pendiente de día anterior
        (
            datetime(2026, 12, 3, 9, 0),
            "Pendiente",
            "Mañana",
            "Pendiente de día anterior",
        ),
        # Día anterior en la tarde -> Pendiente de día anterior
        (
            datetime(2026, 12, 3, 16, 45),
            "Pendiente",
            "Tarde",
            "Pendiente de día anterior",
        ),
        # Completada -> sin observación de pendiente
        (datetime(2026, 12, 3, 11, 59), "Completada", "Mañana", ""),
        (datetime(2026, 12, 4, 12, 0), "Completada", "Tarde", ""),
    ],
)
def test_jornada_y_observacion_en_casos_borde(
    fecha_hora: datetime,
    estado: str,
    jornada_esperada: str,
    obs_esperada: str,
) -> None:
    jornada = calcular_jornada(fecha_hora, hora_corte=time(12, 0))
    observacion = calcular_observacion(
        fecha_hora,
        estado=estado,
        fecha_referencia=date(2026, 12, 4),
        hora_corte=time(12, 0),
    )
    assert jornada == jornada_esperada
    assert observacion == obs_esperada


def test_dataset_incluye_casos_borde_reales_en_gestion_masiva() -> None:
    ds = generar_dataset(fecha_referencia=FECHA_REFERENCIA_DEFECTO)
    observaciones = {f["observacion"] for f in ds["gestion_masiva"]}
    assert "Pendiente hoy" in observaciones
    assert "Pendiente envío después de corte" in observaciones
    assert "Pendiente de día anterior" in observaciones

    horas_pendientes_hoy = [
        (f["fecha_hora_registro"].hour, f["fecha_hora_registro"].minute, f["jornada"], f["observacion"])
        for f in ds["gestion_masiva"]
        if f["estado"] == "Pendiente" and f["fecha_hora_registro"].date() == FECHA_REFERENCIA_DEFECTO
    ]
    assert (11, 59, "Mañana", "Pendiente hoy") in horas_pendientes_hoy
    assert (12, 0, "Tarde", "Pendiente envío después de corte") in horas_pendientes_hoy


def test_tarifa_y_peso_de_cada_fila_coinciden_con_la_tabla() -> None:
    ds = generar_dataset()
    zona_por_ciudad = {c["ciudad"]: c["zona"] for c in CIUDADES_BASE}
    tarifa_por_clave = {(t["tipo"], t["zona"]): t for t in TARIFAS_BASE}

    for fila in ds["gestion_masiva"]:
        zona = zona_por_ciudad[fila["ciudad"]]
        assert fila["zona"] == zona
        esperada = tarifa_por_clave[(fila["tipo"], zona)]
        assert fila["tarifa_unitaria"] == esperada["tarifa"]
        assert fila["valor"] == fila["unidades"] * esperada["tarifa"]
        if fila["tipo"] == "Caja":
            assert fila["peso_unitario"] == PESO_VOLUMETRICO_CAJA == 30
        assert fila["peso_total"] == fila["unidades"] * esperada["peso_unitario"]

    for reg in ds["historico"]:
        zona = zona_por_ciudad[reg["ciudad"]]
        assert reg["zona"] == zona
        esperada = tarifa_por_clave[(reg["tipo"], zona)]
        assert reg["valor"] == reg["unidades"] * esperada["tarifa"]
        assert reg["peso_total"] == reg["unidades"] * esperada["peso_unitario"]


def test_archivos_salida_csv_espanol_y_aviso_ficticio(tmp_path: Path) -> None:
    ds = generar_dataset()
    archivos = guardar_dataset(ds, tmp_path)
    assert len(archivos) == 5

    for ruta in archivos:
        contenido = ruta.read_text(encoding="utf-8-sig")
        assert "DATOS FICTICIOS" in contenido

    filas_dir = leer_csv_flexible(tmp_path / "directorio_ficticio.csv")
    assert len(filas_dir) == 20
    assert filas_dir[0]["Tienda"] == "Tienda Centro 01"
    assert filas_dir[0]["Teléfono"] == TELEFONO_FICTICIO

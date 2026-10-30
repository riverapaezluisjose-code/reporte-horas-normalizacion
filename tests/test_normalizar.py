import sys
from datetime import datetime, time
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import normalizar as nz  # noqa: E402

CATALOGO = {
    "trabajadores": {"501": "OPERARIO DEMO 501", "502": "OPERARIO DEMO 502"},
    "centros": {"0": "0 - GENERAL", "1": "1 - CENTRO 1"},
    "actividades": {"10": "10 - PREPARACIÓN", "11": "11 - PRODUCCIÓN",
                    "20": "20 - PAUSA", "23": "23 - PERMISO"},
    "maquinas": {"0": "0 - SIN MAQUINA", "1": "1 - MAQUINA 01"},
}


def formulario(envios, bloques=4):
    """Arma una tabla con el mismo formato ancho del formulario."""
    columnas = ["Marca temporal", "Trabajador", "Fecha del reporte"]
    for n in range(bloques):
        sufijo = f".{n}" if n else ""
        columnas += [f"Hora de inicio{sufijo}", f"Número de orden{sufijo}",
                     f"Centro de trabajo{sufijo}", f"Actividad{sufijo}",
                     f"Máquina{sufijo}", f"¿Realizó más actividades?{sufijo}"]
    filas = []
    for trabajador, fecha, labores in envios:
        fila = [datetime(2026, 10, 9, 18, 0), trabajador, fecha]
        for hora, orden, actividad in labores:
            fila += [hora, orden, "1 - CENTRO 1", actividad, "1 - MAQUINA 01", "Sí"]
        fila += [None] * (len(columnas) - len(fila))
        filas.append(fila)
    return pd.DataFrame(filas, columns=columnas)


def procesar(envios, **ajustes):
    cfg = {**nz.CONFIG, **ajustes}
    return nz.procesar({"prueba.xlsx": formulario(envios)}, CATALOGO, cfg)


@pytest.mark.parametrize("valor, minutos", [
    (730, 450), ("0730", 450), ("7:30", 450), ("07:30:00", 450),
    (7.3, 450), ("7.30", 450), ("4:00 p.m.", 960), ("12:15 a.m.", 15),
    (time(16, 45), 1005), (0.5, 720),
])
def test_parse_hora(valor, minutos):
    assert nz.parse_hora(valor)[0] == minutos


@pytest.mark.parametrize("valor", ["7:75", "25:00", "abc", "", None])
def test_parse_hora_invalida(valor):
    assert nz.parse_hora(valor)[0] is None


def test_fecha_siempre_dia_primero():
    assert nz.parse_fecha("03/10/2026") == pd.Timestamp(2026, 10, 3)
    assert nz.parse_fecha("12/01/2026 07:05") == pd.Timestamp(2026, 1, 12, 7, 5)
    assert pd.isna(nz.parse_fecha("31/31/2026"))


def test_orden_con_letra_no_se_recorta():
    df, *_ = procesar([("501 OPERARIO DEMO 501", "09/10/2026", [
        ("0700", "1043A", "11"), ("1200", "", "20")])])
    labor = df[df["Item"] == 1].iloc[0]
    assert labor["Orden"] == "1043A"
    assert "no estándar" not in labor["Alertas"]


def test_fin_de_turno_y_permiso():
    df, *_ = procesar([
        ("501 OPERARIO DEMO 501", "09/10/2026", [("0700", "1001", "11"), ("1600", "", "20")]),
        ("502 OPERARIO DEMO 502", "09/10/2026", [("0700", "1001", "11"), ("1100", "", "23")]),
    ])
    ultimas = df.sort_values("Item").groupby("Cod_Trabajador").last()["Tipo_Registro"]
    assert ultimas["501"] == "Fin de turno"
    assert ultimas["502"] == "Fin de turno (permiso)"
    primera = df[(df["Cod_Trabajador"] == "501") & (df["Item"] == 1)].iloc[0]
    assert primera["Horas_Decimal"] == 9


def test_turno_nocturno_pasa_medianoche():
    df, *_ = procesar([("501 OPERARIO DEMO 501", "09/10/2026", [
        ("1800", "1001", "11"), ("2300", "", "20"), ("0100", "1001", "11"), ("0400", "", "20")])])
    df = df.sort_values("Item")
    assert df["Horas_Decimal"].tolist()[:3] == [5, 2, 3]
    assert df["Alertas"].str.contains("Turno nocturno").sum() == 2


def test_hora_invalida_no_cierra_turno():
    df, *_ = procesar([("501 OPERARIO DEMO 501", "09/10/2026", [
        ("0700", "1001", "11"), ("1600", "", "20"), ("7:75", "1001", "11")])])
    tipos = dict(zip(df["Item"], df["Tipo_Registro"]))
    assert tipos == {1: "Labor", 2: "Fin de turno", 3: "Sin hora válida"}


def test_cuadre_con_envio_repetido():
    envio = ("501 OPERARIO DEMO 501", "09/10/2026", [("0700", "1001", "11"), ("1600", "", "20")])
    for modo, normalizadas, descartadas in [("combinar", 4, 0), ("ultimo_envio", 2, 2)]:
        df, descartados, cuadre, _ = procesar([envio, envio], modo_duplicados=modo)
        valores = dict(zip(cuadre["Indicador"], cuadre["Valor"]))
        assert (len(df), len(descartados)) == (normalizadas, descartadas)
        assert valores["Cuadre bloques = salida + descartados"] == "OK"

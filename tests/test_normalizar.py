import sys
from datetime import datetime, time
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import normalizar as nz  # noqa: E402

CATALOGO = {
    "operarios": {"501": "OPERARIO DEMO 501", "502": "OPERARIO DEMO 502"},
    "centros": {"1": "1 - CORTE", "90": "90 - SIN CENTRO"},
    "labores": {"A1": "A1 - PREPARAR MÁQUINA", "A2": "A2 - OPERAR MÁQUINA",
                "C1": "C1 - DESCANSO", "C2": "C2 - SALIDA ANTICIPADA",
                "C3": "C3 - FIN DE JORNADA"},
    "maquinas": {"1": "1 - MAQUINA 01", "90": "90 - SIN MAQUINA"},
}


def formulario(envios, bloques=4):
    """Arma una tabla con el mismo formato ancho del formulario."""
    columnas = ["Marca temporal", "Fecha trabajada", "Operario"]
    for n in range(bloques):
        sufijo = f".{n}" if n else ""
        columnas += [f"Labor{sufijo}", f"Pedido{sufijo}",
                     f"Centro{sufijo}", f"Máquina{sufijo}",
                     f"Hora de inicio{sufijo}", f"¿Agregar otra labor?{sufijo}"]
    filas = []
    for operario, fecha, labores in envios:
        fila = [datetime(2026, 10, 9, 18, 0), fecha, operario]
        for hora, pedido, labor in labores:
            fila += [labor, pedido, "1 - CORTE", "1 - MAQUINA 01", hora, "Sí"]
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


def test_pedido_con_letra_no_se_recorta():
    df, *_ = procesar([("501 OPERARIO DEMO 501", "09/10/2026", [
        ("0700", "1043A", "A2"), ("1200", "", "C3")])])
    labor = df[df["Consecutivo"] == 1].iloc[0]
    assert labor["Pedido"] == "1043A"
    assert "no estándar" not in labor["Alertas"]


def test_fin_de_jornada_y_salida_anticipada():
    df, *_ = procesar([
        ("501 OPERARIO DEMO 501", "09/10/2026", [("0700", "1001", "A2"), ("1600", "", "C3")]),
        ("502 OPERARIO DEMO 502", "09/10/2026", [("0700", "1001", "A2"), ("1100", "", "C2")]),
    ])
    ultimas = df.sort_values("Consecutivo").groupby("Cod_Operario").last()["Tipo_Registro"]
    assert ultimas["501"] == "Fin de jornada"
    assert ultimas["502"] == "Salida anticipada"
    primera = df[(df["Cod_Operario"] == "501") & (df["Consecutivo"] == 1)].iloc[0]
    assert primera["Horas_Decimal"] == 9


def test_descanso_como_ultima_labor_no_cierra_jornada():
    df, *_ = procesar([("501 OPERARIO DEMO 501", "09/10/2026", [
        ("0700", "1001", "A2"), ("1200", "", "C1")])])
    ultima = df[df["Consecutivo"] == 2].iloc[0]
    assert ultima["Tipo_Registro"] == "Descanso"
    assert "sin marca de salida" in ultima["Alertas"]


def test_turno_nocturno_pasa_medianoche():
    df, *_ = procesar([("501 OPERARIO DEMO 501", "09/10/2026", [
        ("1800", "1001", "A2"), ("2300", "", "C1"), ("0100", "1001", "A2"), ("0400", "", "C3")])])
    df = df.sort_values("Consecutivo")
    assert df["Horas_Decimal"].tolist()[:3] == [5, 2, 3]
    assert df["Alertas"].str.contains("Turno nocturno").sum() == 2


def test_hora_invalida_no_cierra_turno():
    df, *_ = procesar([("501 OPERARIO DEMO 501", "09/10/2026", [
        ("0700", "1001", "A2"), ("1600", "", "C3"), ("7:75", "1001", "A2")])])
    tipos = dict(zip(df["Consecutivo"], df["Tipo_Registro"]))
    assert tipos == {1: "Labor", 2: "Fin de jornada", 3: "Sin hora válida"}


def test_operario_que_no_esta_en_el_catalogo():
    df, *_ = procesar([("601 OPERARIO NUEVO", "09/10/2026", [
        ("0700", "1001", "A2"), ("1600", "", "C3")])])
    assert df["Alertas"].str.contains("Operario no está en el catálogo").all()


def test_cuadre_con_envio_repetido():
    envio = ("501 OPERARIO DEMO 501", "09/10/2026", [("0700", "1001", "A2"), ("1600", "", "C3")])
    for modo, normalizadas, descartadas in [("combinar", 4, 0), ("ultimo_envio", 2, 2)]:
        df, descartados, cuadre, _ = procesar([envio, envio], modo_duplicados=modo)
        valores = dict(zip(cuadre["Indicador"], cuadre["Valor"]))
        assert (len(df), len(descartados)) == (normalizadas, descartadas)
        assert valores["Cuadre bloques = salida + descartados"] == "OK"

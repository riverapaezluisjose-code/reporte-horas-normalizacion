"""Normaliza las respuestas del formulario de reporte de horas.

El formulario guarda cada envío en una sola fila con hasta 10 bloques de
labor hacia la derecha. Este script los pasa a una tabla plana (una fila
por labor), calcula hora de fin y horas dedicadas, y deja marcado en
Severidad/Alertas todo lo que se vea raro. No corrige datos: solo los señala.

    python normalizar.py
    python normalizar.py -e respuestas.xlsx -s salida/horas.xlsx
"""
from __future__ import annotations

import argparse
import logging
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

try:
    import holidays as _holidays
except ImportError:
    _holidays = None

BASE = Path(__file__).resolve().parent

CONFIG = {
    "archivos_entrada": [BASE / "datos" / "respuestas_demo.xlsx"],
    "hoja_respuestas": "Respuestas de formulario 1",
    "catalogo": BASE / "datos" / "catalogo.xlsx",
    "hoja_catalogo": "Catalogo",
    "archivo_salida": BASE / "salida" / "reporte_normalizado.xlsx",

    "fecha_minima": "2026-01-01",
    "dias_atraso_max": 15,
    "max_horas_labor": 10,
    "max_horas_jornada": 14,
    "inicio_turno_nocturno": "17:00",   # si la jornada arranca después, puede cruzar medianoche
    "labores_cierre": {"C3"},               # fin de jornada como última labor
    "labores_salida_anticipada": {"C2"},    # salida anticipada como última labor
    "labores_descanso": {"C1"},             # el descanso nunca cierra la jornada
    "labores_requieren_pedido": {"A1", "A2", "A3"},
    "patron_pedido": r"^\d{4}[A-Z]?$",   # 1043, 1043A
    "validar_operarios": True,
    "pais_festivos": "CO",

    # "combinar": une los envíos repetidos en una jornada y alerta.
    # "ultimo_envio": deja solo el último; el resto va a la hoja Descartados.
    "modo_duplicados": "combinar",
    "orden_salida_desc": True,
}

COLS_SALIDA = [
    "Fecha trabajada", "Operario", "Pedido", "Centro", "Labor", "Máquina",
    "Desde", "Hasta", "Duración", "Consecutivo", "Enviado el",
]
COLS_EXTRA = [
    "Cod_Operario", "Horas_Decimal", "Tipo_Registro", "ID_Registro",
    "Archivo_Origen", "Fila_Origen", "Bloque_Origen", "Severidad", "Alertas",
]

SEV_ERROR, SEV_ADV, SEV_INFO = "Error", "Advertencia", "Info"
RANGO_SEV = {SEV_ERROR: 3, SEV_ADV: 2, SEV_INFO: 1}

log = logging.getLogger("normalizar")


def sin_tildes(texto) -> str:
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t).strip().lower()


def es_vacio(v) -> bool:
    if v is None or v is pd.NaT:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    return isinstance(v, str) and v.strip() in ("", "nan", "None", "NaT")


def texto_limpio(v) -> str:
    if es_vacio(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()


def extraer_codigo(v) -> str | None:
    # '06' -> '6', '6 - ACABADO' -> '6', 6.0 -> '6', 'a2 - OPERAR MÁQUINA' -> 'A2'
    m = re.match(r"^([A-Za-z]?)0*(\d+)", texto_limpio(v))
    return m.group(1).upper() + m.group(2) if m else None


def parse_hora(v) -> tuple[int | None, str | None]:
    """Devuelve (minutos desde 00:00, nota de cómo se interpretó)."""
    if es_vacio(v):
        return None, None
    if isinstance(v, (datetime, pd.Timestamp, time)):
        return v.hour * 60 + v.minute, None
    if isinstance(v, timedelta):
        return int(v.total_seconds() // 60) % 1440, None

    if isinstance(v, (int, float, np.integer, np.floating)):
        f = float(v)
        if 0 < f < 1:  # Excel guarda la hora como fracción del día
            return int(round(f * 1440)) % 1440, None
        if f.is_integer():
            s = str(int(f))
        else:  # 7.3 -> 7:30, 7.05 -> 7:05
            h, mm = str(f).split(".")
            return _armar(h, mm.ljust(2, "0")[:2], "Hora con punto interpretada como HH.MM")
    else:
        # ojo: Google Forms a veces deja la hora como texto ("7:30 p.m.", "0730")
        s = sin_tildes(v).replace(" ", "")

    pm = bool(re.search(r"p\.?m\.?$", s))
    am = bool(re.search(r"a\.?m\.?$", s))
    s = re.sub(r"[ap]\.?m\.?$", "", s)

    if re.fullmatch(r"\d{1,2}[:.]\d{1,2}(:\d{1,2})?", s):
        h, mm = re.split(r"[:.]", s)[:2]
        nota = "Hora con punto interpretada como HH.MM" if "." in s else None
    elif re.fullmatch(r"\d{1,4}", s):
        if len(s) <= 2:
            h, mm, nota = s, "0", "Hora sin minutos interpretada como HH:00"
        else:
            s4 = s.zfill(4)
            h, mm, nota = s4[:2], s4[2:], None
    else:
        return None, None

    minutos, nota = _armar(h, mm, nota)
    if minutos is None:
        return None, None
    if pm and minutos < 12 * 60:
        minutos += 12 * 60
    elif am and minutos // 60 == 12:
        minutos -= 12 * 60
    return minutos, nota


def _armar(h, mm, nota):
    h, mm = int(h), int(mm)
    if 0 <= h <= 23 and 0 <= mm <= 59:
        return h * 60 + mm, nota
    return None, None


FORMATOS_FECHA = [
    "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
    "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
]


def parse_fecha(v) -> pd.Timestamp:
    # siempre día primero; nunca se interpreta mm/dd
    if es_vacio(v):
        return pd.NaT
    if isinstance(v, (pd.Timestamp, datetime, date)):
        return pd.Timestamp(v)
    if isinstance(v, (int, float, np.integer, np.floating)) and 20000 < float(v) < 80000:
        return pd.Timestamp("1899-12-30") + pd.to_timedelta(float(v), unit="D")
    s = texto_limpio(v)
    for fmt in FORMATOS_FECHA:
        try:
            return pd.Timestamp(datetime.strptime(s, fmt))
        except ValueError:
            continue
    return pd.NaT


def cargar_catalogo(ruta: Path, hoja: str) -> dict:
    df = pd.read_excel(ruta, sheet_name=hoja, dtype=str)
    cols = {sin_tildes(c): c for c in df.columns}

    def columna(clave):
        for k, c in cols.items():
            if clave in k:
                return df[c].dropna().astype(str).str.strip().tolist()
        raise KeyError(f"El catálogo no tiene una columna con '{clave}'")

    fuente = {
        "operarios": columna("operario"),
        "centros": columna("centro"),
        "labores": columna("labor"),
        "maquinas": columna("maquina"),
    }
    cat = {}
    for k in ("centros", "labores", "maquinas"):
        cat[k] = {}
        for etiqueta in fuente[k]:
            cod = extraer_codigo(etiqueta)
            if cod is not None and etiqueta.strip():
                cat[k][cod] = re.sub(r"\s+", " ", etiqueta).strip()
    cat["operarios"] = {}
    for etiqueta in fuente["operarios"]:
        m = re.match(r"^\s*0*(\d+)\s+(.*)$", etiqueta)
        if m:
            cat["operarios"][m.group(1)] = m.group(2).strip()
    log.info("Catálogo cargado desde %s", ruta.name)
    return cat


def _base_encabezado(c) -> str:
    # pandas agrega '.1', '.2'... a los encabezados repetidos
    return sin_tildes(re.sub(r"\.\d+$", "", str(c)))


def detectar_columnas(df: pd.DataFrame, archivo: str) -> tuple[dict, list[dict]]:
    cols = list(df.columns)
    base = [_base_encabezado(c) for c in cols]

    def buscar(*prefijos):
        for p in prefijos:
            for c, b in zip(cols, base):
                if b.startswith(p):
                    return c
        raise ValueError(f"[{archivo}] No se encontró la columna: {prefijos}")

    fijas = {
        "ingreso": buscar("marca temporal"),
        "fecha": buscar("fecha trabajada"),
        "operario": buscar("operario"),
    }

    # cada bloque arranca en 'Labor' y le siguen pedido, centro, máquina, hora de inicio, ¿otra?
    esperado = {"pedido": "pedido", "centro": "centro", "maquina": "maquina",
                "hora": "hora de inicio"}
    bloques = []
    for i, b in enumerate(base):
        if not b.startswith("labor"):
            continue
        bloque = {"labor": cols[i]}
        for desp, (clave, texto) in enumerate(esperado.items(), start=1):
            j = i + desp
            if j >= len(cols) or texto not in base[j]:
                encontrado = cols[j] if j < len(cols) else "FIN"
                raise ValueError(f"[{archivo}] Bloque #{len(bloques) + 1}: se esperaba "
                                 f"'{texto}' en la columna {j + 1} y llegó '{encontrado}'.")
            bloque[clave] = cols[j]
        j = i + 5
        bloque["mas"] = cols[j] if j < len(cols) and "agregar otra labor" in base[j] else None
        bloques.append(bloque)

    if not bloques:
        raise ValueError(f"[{archivo}] No hay columnas 'Labor'.")
    log.info("[%s] %d bloques de labor detectados", archivo, len(bloques))
    return fijas, bloques


def despivotar(df: pd.DataFrame, archivo: str) -> tuple[pd.DataFrame, dict]:
    fijas, bloques = detectar_columnas(df, archivo)
    df = df.reset_index(drop=True).copy()
    df["_fila"] = df.index + 2  # fila real en Excel
    df["_envio"] = archivo + "#" + df["_fila"].astype(str)

    campos = {"hora": "hora", "pedido": "pedido", "centro": "centro",
              "labor": "labor", "maquina": "maquina"}
    partes, con_datos = [], 0
    for n, bloque in enumerate(bloques, start=1):
        t = pd.DataFrame({
            "ingreso_raw": df[fijas["ingreso"]],
            "operario_raw": df[fijas["operario"]],
            "fecha_raw": df[fijas["fecha"]],
            **{f"{c}_raw": df[bloque[k]] for c, k in campos.items()},
            "Fila_Origen": df["_fila"],
            "Envio_ID": df["_envio"],
            "Bloque_Origen": n,
        })
        # un bloque cuenta si tiene al menos un dato
        tiene = t[[f"{c}_raw" for c in campos]].apply(lambda col: ~col.map(es_vacio)).any(axis=1)
        t = t[tiene]
        con_datos += len(t)
        partes.append(t)

    largo = pd.concat(partes, ignore_index=True)
    largo["Archivo_Origen"] = archivo
    stats = {"archivo": archivo, "filas_leidas": len(df), "bloques_detectados": len(bloques),
             "bloques_con_datos": con_datos, "envios_con_labores": largo["Envio_ID"].nunique()}
    return largo, stats


class Alertas:
    def __init__(self, index):
        self.data = {i: [] for i in index}

    def add(self, mascara, severidad, texto):
        for i in mascara[mascara].index:
            self.data[i].append((severidad, texto(i) if callable(texto) else texto))

    def columnas(self, index):
        sev, txt = [], []
        for i in index:
            lista = self.data[i]
            if not lista:
                sev.append("OK")
                txt.append("OK")
                continue
            unicos = []
            for _, t in sorted(lista, key=lambda x: -RANGO_SEV[x[0]]):
                if t not in unicos:
                    unicos.append(t)
            sev.append(max((s for s, _ in lista), key=RANGO_SEV.get))
            txt.append(" | ".join(unicos))
        return sev, txt


def normalizar(largo: pd.DataFrame, cat: dict, cfg: dict) -> tuple[pd.DataFrame, Alertas]:
    df = largo.copy()
    al = Alertas(df.index)

    df["Operario"] = df["operario_raw"].map(texto_limpio)
    partes = df["Operario"].str.extract(r"^0*(\d+)\s*(.*)$")
    df["Cod_Operario"] = partes[0]
    df["_nombre"] = partes[1].fillna("")
    al.add(df["Cod_Operario"].isna(), SEV_ERROR, "Operario sin código")

    if cfg["validar_operarios"] and cat["operarios"]:
        oper = cat["operarios"]
        cod = df["Cod_Operario"]
        al.add(cod.notna() & ~cod.isin(oper.keys()), SEV_INFO,
               "Operario no está en el catálogo actual")

        def nombre_distinto(i):
            a = set(sin_tildes(df.at[i, "_nombre"]).split())
            b = set(sin_tildes(oper[df.at[i, "Cod_Operario"]]).split())
            return len(a & b) < 2

        en_cat = cod.notna() & cod.isin(oper.keys())
        distinto = pd.Series(False, index=df.index)
        distinto[en_cat] = [nombre_distinto(i) for i in df.index[en_cat]]
        al.add(distinto, SEV_ADV, lambda i: (
            f"Código {df.at[i, 'Cod_Operario']} en catálogo pertenece a "
            f"'{oper[df.at[i, 'Cod_Operario']]}'"))

    df["Enviado el"] = df["ingreso_raw"].map(parse_fecha)
    df["Fecha trabajada"] = df["fecha_raw"].map(parse_fecha).dt.normalize()
    hoy = pd.Timestamp.today().normalize()
    fmin = pd.Timestamp(cfg["fecha_minima"])
    f, fi = df["Fecha trabajada"], df["Enviado el"].dt.normalize()

    al.add(f.isna(), SEV_ERROR, "Fecha trabajada inválida")
    al.add(f.notna() & ((f < fmin) | (f > hoy)), SEV_ERROR, "Fecha trabajada fuera de rango")
    al.add(df["Enviado el"].isna(), SEV_ADV, "Marca temporal inválida")
    al.add(f.notna() & fi.notna() & (f > fi), SEV_ADV, "Fecha trabajada posterior al envío")
    atraso = (fi - f).dt.days
    al.add(atraso > cfg["dias_atraso_max"], SEV_ADV,
           lambda i: f"Reportado {int(atraso[i])} días después (revisar día/mes)")
    al.add(f.dt.day_of_week == 6, SEV_INFO, "Domingo")
    if _holidays is not None:
        anios = sorted({int(a) for a in f.dt.year.dropna().unique()})
        fest = _holidays.country_holidays(cfg["pais_festivos"], years=anios) if anios else {}
        es_fest = f.map(lambda x: pd.notna(x) and x.date() in fest)
        al.add(es_fest, SEV_INFO, lambda i: f"Festivo: {fest.get(f[i].date())}")
    else:
        log.warning("Sin la librería 'holidays' no se marcan festivos.")

    parseo = df["hora_raw"].map(parse_hora)
    df["_min"] = parseo.map(lambda x: x[0]).astype("float")
    nota = parseo.map(lambda x: x[1])
    al.add(df["hora_raw"].map(es_vacio), SEV_ERROR, "Hora de inicio vacía")
    al.add(~df["hora_raw"].map(es_vacio) & df["_min"].isna(), SEV_ERROR,
           lambda i: f"Hora de inicio inválida: '{texto_limpio(df.at[i, 'hora_raw'])}'")
    al.add(nota.notna(), SEV_INFO, lambda i: nota[i])

    # el pedido se deja como texto y completo: 1043A no es lo mismo que 1043
    df["Pedido"] = (df["pedido_raw"].map(texto_limpio).str.upper()
                               .str.replace(r"\s+", "", regex=True))
    df.loc[df["Pedido"] == "", "Pedido"] = "0"
    patron = re.compile(cfg["patron_pedido"])
    no_std = (df["Pedido"] != "0") & ~df["Pedido"].map(lambda p: bool(patron.match(p)))
    al.add(no_std, SEV_ADV, lambda i: f"Pedido con formato no estándar: '{df.at[i, 'Pedido']}'")

    for raw, salida, clave, nombre in [
        ("centro_raw", "Centro", "centros", "Centro"),
        ("labor_raw", "Labor", "labores", "Labor"),
        ("maquina_raw", "Máquina", "maquinas", "Máquina"),
    ]:
        codigo = df[raw].map(extraer_codigo)
        df[f"_cod_{clave}"] = codigo
        etiqueta = codigo.map(cat[clave])
        original = df[raw].map(texto_limpio)
        df[salida] = etiqueta.fillna(original)  # si el código no existe se deja lo digitado
        vacio = original == ""
        al.add(vacio, SEV_ADV, f"{nombre} vacío(a)")
        al.add(~vacio & etiqueta.isna(), SEV_ADV,
               lambda i, o=original, n=nombre: f"{n} '{o[i]}' no existe en el catálogo")

    al.add(df["_cod_labores"].isin(cfg["labores_requieren_pedido"])
           & (df["Pedido"] == "0"),
           SEV_ADV, "Labor del grupo A sin número de pedido")
    return df, al


def construir_jornadas(df: pd.DataFrame, al: Alertas, cfg: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    df = df.copy()
    df["_jornada"] = (df["Cod_Operario"].fillna("¿" + df["Operario"])
                      + "|" + df["Fecha trabajada"].dt.strftime("%Y-%m-%d").fillna("SIN_FECHA"))

    n_envios = df.groupby("_jornada")["Envio_ID"].transform("nunique")
    descartados = df.iloc[0:0].copy()
    if cfg["modo_duplicados"] == "ultimo_envio":
        ultimo = (df.sort_values(["Enviado el", "Fila_Origen"])
                  .groupby("_jornada")["Envio_ID"].last())
        conservar = df["Envio_ID"] == df["_jornada"].map(ultimo)
        descartados = df[~conservar].copy()
        df = df[conservar].copy()
        al.add(df.index.to_series().map(lambda i: n_envios[i] > 1), SEV_ADV,
               lambda i: f"Jornada con {int(n_envios[i])} envíos: se conservó el último")
    else:
        al.add(n_envios > 1, SEV_ADV,
               lambda i: f"Jornada reportada en {int(n_envios[i])} envíos (revisar duplicado)")

    # las horas después de medianoche se pasan al día siguiente
    h, m = map(int, cfg["inicio_turno_nocturno"].split(":"))
    lim_noct = h * 60 + m
    primera = (df.sort_values(["_jornada", "Fila_Origen", "Bloque_Origen"])
               .groupby("_jornada")["_min"].first())
    df["_ref"] = df["_jornada"].map(primera)
    cruza = (df["_ref"] >= lim_noct) & (df["_min"] < df["_ref"] - 60)
    df["_min_adj"] = df["_min"] + np.where(cruza, 1440, 0)
    al.add(cruza, SEV_INFO, "Turno nocturno: hora después de medianoche")

    df = df.sort_values(["Envio_ID", "Bloque_Origen"])
    previo_max = df.groupby("Envio_ID")["_min_adj"].transform(lambda s: s.cummax().shift())
    fuera = df["_min_adj"].notna() & previo_max.notna() & (df["_min_adj"] < previo_max)
    al.add(fuera, SEV_ADV, "Hora fuera de secuencia en el formulario (posible error de digitación)")

    df = df.sort_values(["_jornada", "_min_adj", "Fila_Origen", "Bloque_Origen"], na_position="last")
    g = df.groupby("_jornada", sort=False)
    df["Consecutivo"] = g.cumcount() + 1
    df["_fin_adj"] = g["_min_adj"].shift(-1)
    # la última labor es la última con hora válida: una hora mala no cierra el turno
    con_hora = df["_min_adj"].notna()
    df["_es_ultima"] = False
    df.loc[con_hora, "_es_ultima"] = (
        df[con_hora].groupby("_jornada", sort=False).cumcount(ascending=False) == 0)
    hora_mala = g["_min"].transform(lambda s: s.isna().any())
    al.add(hora_mala & df["_min"].notna(), SEV_ADV,
           "Jornada con hora inválida: horas de fin no confiables")

    dur = df["_fin_adj"] - df["_min_adj"]
    df["Horas_Decimal"] = (dur / 60).round(4)

    lab = df["_cod_labores"]
    ultima = df["_es_ultima"]
    tipo = np.where(lab.isin(cfg["labores_descanso"]), "Descanso", "Labor")
    tipo = np.where(ultima & lab.isin(cfg["labores_cierre"]), "Fin de jornada", tipo)
    tipo = np.where(ultima & lab.isin(cfg["labores_salida_anticipada"]), "Salida anticipada", tipo)
    tipo = np.where(~con_hora, "Sin hora válida", tipo)
    df["Tipo_Registro"] = tipo
    cierra = df["Tipo_Registro"].isin(["Fin de jornada", "Salida anticipada"])
    sin_salida = ultima & ~cierra & df["_min"].notna()
    al.add(sin_salida, SEV_ADV, "Jornada sin marca de salida (última labor sin hora fin)")

    al.add(dur == 0, SEV_ADV, "Duración 00:00 (hora de inicio repetida)")
    al.add(dur > cfg["max_horas_labor"] * 60, SEV_ADV,
           lambda i: f"Labor de {dur[i] / 60:.1f} h (> {cfg['max_horas_labor']} h)")
    span = g["_min_adj"].transform(lambda s: s.max() - s.min())
    al.add(span > cfg["max_horas_jornada"] * 60, SEV_ADV,
           lambda i: f"Jornada de {span[i] / 60:.1f} h entre entrada y salida")

    # fracción de día: Excel y Power BI lo leen como hora real
    df["Desde"] = (df["_min_adj"] % 1440) / 1440
    df["Hasta"] = (df["_fin_adj"] % 1440) / 1440
    df["Duración"] = dur / 1440
    df["ID_Registro"] = (df["Cod_Operario"].fillna("SC") + "-"
                         + df["Fecha trabajada"].dt.strftime("%Y%m%d").fillna("SINFECHA") + "-"
                         + df["Consecutivo"].astype(str).str.zfill(2))
    return df, descartados


def armar_cuadre(df, descartados, stats) -> pd.DataFrame:
    total_bloques = sum(s["bloques_con_datos"] for s in stats)
    cuadra = total_bloques == len(df) + len(descartados)
    if not cuadra:
        log.error("DESCUADRE: bloques=%d salida=%d descartados=%d",
                  total_bloques, len(df), len(descartados))
    validas = df["Horas_Decimal"].notna()
    return pd.DataFrame([
        ("Archivos procesados", len(stats)),
        ("Filas leídas (envíos del formulario)", sum(s["filas_leidas"] for s in stats)),
        ("Bloques de labor con datos", total_bloques),
        ("Filas en Normalizado", len(df)),
        ("Filas en Descartados", len(descartados)),
        ("Cuadre bloques = salida + descartados", "OK" if cuadra else "DESCUADRE"),
        ("Jornadas (operario + fecha)", df["_jornada"].nunique()),
        ("Operarios", df["Cod_Operario"].nunique()),
        ("Fecha mínima reportada", df["Fecha trabajada"].min()),
        ("Fecha máxima reportada", df["Fecha trabajada"].max()),
        ("Horas totales con duración calculada", round(df.loc[validas, "Horas_Decimal"].sum(), 2)),
        ("Horas sin descansos", round(df.loc[validas & (df["Tipo_Registro"] == "Labor"),
                                            "Horas_Decimal"].sum(), 2)),
        *[(f"Filas con severidad {s}", int((df["Severidad"] == s).sum()))
          for s in ("OK", "Info", "Advertencia", "Error")],
    ], columns=["Indicador", "Valor"])


def resumir_alertas(al: Alertas) -> pd.DataFrame:
    # se quita el detalle variable (lo que va entre comillas y los números) para poder contar
    filas = []
    for lista in al.data.values():
        for sev, txt in lista:
            generico = re.sub(r"'[^']*'", "'…'", txt)
            generico = re.sub(r"(?<![\d:])\d+(\.\d+)?(?![\d:])", "N", generico)
            filas.append((generico, sev))
    if not filas:
        return pd.DataFrame(columns=["Alerta", "Severidad", "Filas"])
    return (pd.DataFrame(filas, columns=["Alerta", "Severidad"])
            .value_counts().reset_index(name="Filas")
            .sort_values(["Severidad", "Filas"], ascending=[True, False]))


def procesar(crudos: dict[str, pd.DataFrame], cat: dict, cfg: dict):
    partes, stats = [], []
    for nombre, crudo in crudos.items():
        largo, st = despivotar(crudo, nombre)
        partes.append(largo)
        stats.append(st)
        log.info("[%s] %d envíos, %d labores", nombre, st["envios_con_labores"], st["bloques_con_datos"])
    largo = pd.concat(partes, ignore_index=True)

    df, al = normalizar(largo, cat, cfg)
    df, descartados = construir_jornadas(df, al, cfg)
    df["Severidad"], df["Alertas"] = al.columnas(df.index)
    df = df.sort_values(
        ["Fecha trabajada", "Cod_Operario", "Consecutivo"],
        ascending=[not cfg["orden_salida_desc"], True, True],
        key=lambda s: pd.to_numeric(s, errors="coerce") if s.name == "Cod_Operario" else s)

    return df, descartados, armar_cuadre(df, descartados, stats), resumir_alertas(al)


def leer_respuestas(ruta: Path, hoja: str) -> pd.DataFrame:
    crudo = pd.read_excel(ruta, sheet_name=hoja, dtype=object)
    crudo.columns = [str(c).strip() for c in crudo.columns]
    return crudo.dropna(how="all")


def exportar(df, descartados, cuadre, resumen, ruta: Path) -> None:
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    salida = df[COLS_SALIDA + COLS_EXTRA]
    ruta.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(ruta, engine="openpyxl") as xw:
        salida.to_excel(xw, sheet_name="Normalizado", index=False)
        resumen.to_excel(xw, sheet_name="Resumen_Alertas", index=False)
        cuadre.to_excel(xw, sheet_name="Cuadre", index=False)
        if len(descartados):
            descartados[["Archivo_Origen", "Fila_Origen", "Bloque_Origen",
                         "Operario", "Fecha trabajada", "hora_raw",
                         "pedido_raw"]].to_excel(xw, sheet_name="Descartados", index=False)

        ws = xw.sheets["Normalizado"]
        formatos = {
            "Enviado el": "dd/mm/yyyy hh:mm:ss", "Fecha trabajada": "dd/mm/yyyy",
            "Desde": "hh:mm", "Hasta": "hh:mm", "Duración": "[h]:mm",
            "Horas_Decimal": "0.00",
        }
        anchos = {"Fecha trabajada": 16, "Operario": 30, "Máquina": 18,
                  "Labor": 24, "Centro": 18, "Alertas": 80,
                  "Enviado el": 19, "ID_Registro": 20, "Archivo_Origen": 24}
        relleno = PatternFill("solid", fgColor="1F4E79")
        for j, nombre in enumerate(salida.columns, start=1):
            letra = get_column_letter(j)
            celda = ws.cell(row=1, column=j)
            celda.font, celda.fill = Font(bold=True, color="FFFFFF"), relleno
            ws.column_dimensions[letra].width = anchos.get(nombre, 14)
            if nombre in formatos:
                for fila in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    fila[0].number_format = formatos[nombre]
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions

        # formato condicional en vez de pintar celda por celda: aguanta miles de filas
        col_sev = get_column_letter(salida.columns.get_loc("Severidad") + 1)
        rango = f"{col_sev}2:{col_sev}{len(salida) + 1}"
        for valor, color in [("Error", "F8CBAD"), ("Advertencia", "FFE699"), ("Info", "DDEBF7")]:
            ws.conditional_formatting.add(rango, FormulaRule(
                formula=[f'{col_sev}2="{valor}"'], fill=PatternFill("solid", bgColor=color)))

        for hoja in ("Resumen_Alertas", "Cuadre"):
            w = xw.sheets[hoja]
            for j in range(1, w.max_column + 1):
                w.cell(row=1, column=j).font = Font(bold=True)
                w.column_dimensions[get_column_letter(j)].width = 60 if j == 1 else 16


def main(argv=None) -> pd.DataFrame:
    p = argparse.ArgumentParser(description="Normaliza el reporte de horas del formulario.")
    p.add_argument("-e", "--entrada", type=Path, action="append",
                   help="Excel de respuestas (se puede repetir para apilar varios)")
    p.add_argument("-c", "--catalogo", type=Path, default=CONFIG["catalogo"])
    p.add_argument("-s", "--salida", type=Path, default=CONFIG["archivo_salida"])
    p.add_argument("--hoja", default=CONFIG["hoja_respuestas"])
    p.add_argument("--modo-duplicados", choices=["combinar", "ultimo_envio"],
                   default=CONFIG["modo_duplicados"])
    args = p.parse_args(argv)

    cfg = {**CONFIG, "modo_duplicados": args.modo_duplicados}
    entradas = args.entrada or cfg["archivos_entrada"]

    args.salida.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO, format="%(asctime)s | %(levelname)-7s | %(message)s",
        handlers=[logging.StreamHandler(sys.stdout),
                  logging.FileHandler(args.salida.with_suffix(".log"), encoding="utf-8")])

    cat = cargar_catalogo(args.catalogo, cfg["hoja_catalogo"])
    crudos = {}
    for ruta in entradas:
        if not ruta.exists():
            raise FileNotFoundError(f"No existe el archivo de entrada: {ruta}")
        crudos[ruta.name] = leer_respuestas(ruta, args.hoja)

    df, descartados, cuadre, resumen = procesar(crudos, cat, cfg)
    exportar(df, descartados, cuadre, resumen, args.salida)

    for _, r in cuadre.iterrows():
        log.info("   %-45s %s", r["Indicador"], r["Valor"])
    log.info("Archivo generado: %s", args.salida)
    return df


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        log.exception("La normalización falló: %s", exc)
        sys.exit(1)

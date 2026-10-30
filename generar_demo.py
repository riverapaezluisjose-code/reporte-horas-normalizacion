"""Genera datos ficticios para probar normalizar.py.

Crea datos/catalogo.xlsx y datos/respuestas_demo.xlsx con el mismo formato que
deja el formulario: una fila por envío y hasta 26 bloques de actividad.
Algunos envíos traen errores a propósito para que se vean las alertas.
"""
import random
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

DATOS = Path(__file__).resolve().parent / "datos"
BLOQUES = 26

TRABAJADORES = [f"{c} OPERARIO DEMO {c}" for c in range(501, 516)]
CENTROS = ["0 - GENERAL"] + [f"{i} - CENTRO {i}" for i in range(1, 13)]
ACTIVIDADES = [
    "10 - PREPARACIÓN", "11 - PRODUCCIÓN", "12 - ENSAMBLE", "13 - CONTROL DE CALIDAD",
    "14 - SOPORTE TÉCNICO", "15 - CAPACITACIÓN", "16 - EMPAQUE", "17 - TRANSPORTE INTERNO",
    "18 - CONTEO DE MATERIAL", "19 - PLANEACIÓN", "20 - PAUSA", "21 - APOYO A OTRAS ÁREAS",
    "22 - APOYO ADMINISTRATIVO", "23 - PERMISO", "24 - ACTIVIDAD EXTERNA",
]
MAQUINAS = ["0 - SIN MAQUINA"] + [f"{i} - MAQUINA {i:02d}" for i in range(1, 13)] + ["98 - OTRA MAQUINA"]

ENCABEZADOS = ["Marca temporal", "Trabajador", "Fecha del reporte"]
for _ in range(BLOQUES):
    ENCABEZADOS += ["Hora de inicio", "Número de orden", "Centro de trabajo",
                    "Actividad", "Máquina", "¿Realizó más actividades?"]

azar = random.Random(42)


def act(cod):
    return next(a for a in ACTIVIDADES if a.startswith(f"{cod} "))


def orden():
    return str(azar.randint(1000, 1099))


def labor(hora, actividad=11, centro=None, maquina=None, num=None):
    centro = centro if centro is not None else CENTROS[azar.randint(1, 12)]
    if maquina is None:
        maquina = MAQUINAS[azar.randint(1, 12)] if actividad in (10, 11) else "0 - SIN MAQUINA"
    if num is None:
        num = orden() if actividad in (10, 11, 12) else ""
    return [hora, num, centro, act(actividad), maquina]


def jornada_normal():
    # las horas se escriben de varias formas, como pasa en la vida real
    entrada = azar.choice(["0700", "700", "7:00", "07:00"])
    medio = azar.choice(["1000", "10:00", "1000", "10:00", "10.00"])
    return [
        labor(entrada, 10),
        labor(azar.choice(["0730", "7:30"]), 11),
        labor(medio, 11),
        labor("1200", 20, centro="0 - GENERAL"),
        labor(azar.choice(["1230", "12:30 p.m."]), 11),
        labor(azar.choice(["1500", "3:00 p.m."]), azar.choice([12, 13, 15])),
        labor("1630", 20, centro="0 - GENERAL"),
    ]


def fila(trabajador, dia, labores, envio=None):
    envio = envio or datetime.combine(dia, datetime.min.time()) + timedelta(
        hours=17, minutes=azar.randint(0, 50))
    valores = [envio, trabajador, dia.strftime("%d/%m/%Y")]
    for n, l in enumerate(labores):
        valores += l + ["Sí" if n < len(labores) - 1 else "No"]
    return valores


def generar_respuestas():
    filas = []
    dias = [date(2026, 10, 5) + timedelta(days=d) for d in range(19)]
    habiles = [d for d in dias if d.weekday() < 5 and d != date(2026, 10, 12)]

    # estos días quedan para los casos con error, así no se cruzan con envíos normales
    reservados = {(0, 7), (1, 8), (2, 9), (3, 14), (4, 20)}
    for d in habiles:
        libres = [t for i, t in enumerate(TRABAJADORES[:12]) if (i, d.day) not in reservados]
        for t in azar.sample(libres, 3):
            filas.append(fila(t, d, jornada_normal()))

    # hora mal digitada
    j = jornada_normal()
    j[2][0] = "7:75"
    filas.append(fila(TRABAJADORES[0], date(2026, 10, 7), j))

    # envío repetido: el mismo reporte mandado dos veces
    repetido = fila(TRABAJADORES[1], date(2026, 10, 8), jornada_normal())
    filas.append(repetido)
    copia = list(repetido)
    copia[0] = repetido[0] + timedelta(minutes=6)
    filas.append(copia)

    # horas fuera de orden
    filas.append(fila(TRABAJADORES[2], date(2026, 10, 9), [
        labor("0700", 10), labor("0930", 11), labor("0800", 11),
        labor("1200", 20, centro="0 - GENERAL"), labor("1230", 11), labor("1630", 20, centro="0 - GENERAL"),
    ]))

    # jornada sin marca de salida
    filas.append(fila(TRABAJADORES[3], date(2026, 10, 14), jornada_normal()[:-1]))

    # turno nocturno
    filas.append(fila(TRABAJADORES[12], date(2026, 10, 15), [
        labor("1800", 10), labor("1830", 11), labor("2200", 20, centro="0 - GENERAL"),
        labor("2230", 11), labor("0200", 13), labor("0300", 20, centro="0 - GENERAL"),
    ], envio=datetime(2026, 10, 16, 3, 5)))

    # domingo
    filas.append(fila(TRABAJADORES[13], date(2026, 10, 18), [
        labor("0800", 14, maquina="98 - OTRA MAQUINA"), labor("1200", 20, centro="0 - GENERAL"),
    ]))

    # máquina que no está en el catálogo + orden con letra
    filas.append(fila(TRABAJADORES[4], date(2026, 10, 20), [
        labor("0700", 10, num="1043A"), labor("0730", 11, maquina="45", num="1043A"),
        labor("1200", 20, centro="0 - GENERAL"), labor("1230", 11, num="1043A"),
        labor("1630", 20, centro="0 - GENERAL"),
    ]))

    # orden con texto y salida con permiso
    filas.append(fila(TRABAJADORES[14], date(2026, 10, 21), [
        labor("0700", 14, num="VISITA"), labor("1100", 17), labor("1400", 23, centro="0 - GENERAL"),
    ]))

    filas.sort(key=lambda f: f[0])
    return filas


def guardar(wb, ruta):
    wb.properties.creator = "generar_demo.py"
    wb.properties.lastModifiedBy = None
    wb.save(ruta)


def main():
    DATOS.mkdir(exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Catalogo"
    ws.append(["Trabajadores", "Centro de trabajo", "Actividad", "Maquina"])
    largo = max(map(len, (TRABAJADORES, CENTROS, ACTIVIDADES, MAQUINAS)))
    for i in range(largo):
        ws.append([lista[i] if i < len(lista) else None
                   for lista in (TRABAJADORES, CENTROS, ACTIVIDADES, MAQUINAS)])
    guardar(wb, DATOS / "catalogo.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "Respuestas de formulario 1"
    ws.append(ENCABEZADOS)
    filas = generar_respuestas()
    for f in filas:
        ws.append(f)
    for celda in ws["A"][1:]:
        celda.number_format = "dd/mm/yyyy hh:mm:ss"
    guardar(wb, DATOS / "respuestas_demo.xlsx")

    print(f"{len(filas)} envíos de demo en {DATOS}")


if __name__ == "__main__":
    main()

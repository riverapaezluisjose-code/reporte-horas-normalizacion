"""Genera datos ficticios para probar normalizar.py.

Crea datos/catalogo.xlsx y datos/respuestas_demo.xlsx con el mismo formato que
deja el formulario: una fila por envío y hasta 10 bloques de labor.
Algunos envíos traen errores a propósito para que se vean las alertas.
"""
import random
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

DATOS = Path(__file__).resolve().parent / "datos"
BLOQUES = 10

OPERARIOS = [f"{c} OPERARIO DEMO {c}" for c in range(501, 516)]
SIN_CENTRO = "90 - SIN CENTRO"
CENTROS = [
    "1 - CORTE", "2 - ENCHAPE", "3 - PERFORADO", "4 - ARMADO", "5 - TAPIZADO",
    "6 - ACABADO", "7 - EMPAQUE", SIN_CENTRO,
]
LABORES = [
    "A1 - PREPARAR MÁQUINA", "A2 - OPERAR MÁQUINA", "A3 - TRABAJO MANUAL",
    "B1 - MOVER MATERIAL", "B2 - REVISAR PIEZAS", "B3 - ASEO DEL PUESTO", "B4 - REUNIÓN",
    "C1 - DESCANSO", "C2 - SALIDA ANTICIPADA", "C3 - FIN DE JORNADA",
]
SIN_MAQUINA = "90 - SIN MAQUINA"
MAQUINAS = [f"{i} - MAQUINA {i:02d}" for i in range(1, 11)] + [SIN_MAQUINA]

ENCABEZADOS = ["Marca temporal", "Fecha trabajada", "Operario"]
for _ in range(BLOQUES):
    ENCABEZADOS += ["Labor", "Pedido", "Centro", "Máquina",
                    "Hora de inicio", "¿Agregar otra labor?"]

azar = random.Random(42)


def nombre_labor(cod):
    return next(l for l in LABORES if l.startswith(f"{cod} "))


def pedido():
    return str(azar.randint(1000, 1099))


def labor(hora, cod="A2", centro=None, maquina=None, num=None):
    # el grupo C (descanso y salidas) va sin centro; solo A1 y A2 usan máquina
    if centro is None:
        centro = SIN_CENTRO if cod.startswith("C") else azar.choice(CENTROS[:-1])
    if maquina is None:
        maquina = azar.choice(MAQUINAS[:-1]) if cod in ("A1", "A2") else SIN_MAQUINA
    if num is None:
        num = pedido() if cod.startswith("A") else ""
    return [nombre_labor(cod), num, centro, maquina, hora]


def jornada_normal():
    # las horas se escriben de varias formas, como pasa en la vida real
    entrada = azar.choice(["0700", "700", "7:00", "07:00"])
    medio = azar.choice(["1000", "10:00", "1000", "10:00", "10.00"])
    labores = [
        labor(entrada, "A1"),
        labor(azar.choice(["0730", "7:30"]), "A2"),
        labor(medio, "A2"),
        labor("1200", "C1"),
        labor(azar.choice(["1230", "12:30 p.m."]), "A2"),
        labor(azar.choice(["1500", "3:00 p.m."]), azar.choice(["A3", "B2", "B4"])),
    ]
    if azar.random() < 0.15:
        return labores + [labor("1530", "C2")]
    return labores + [labor("1630", "C3")]


def fila(operario, dia, labores, envio=None):
    envio = envio or datetime.combine(dia, datetime.min.time()) + timedelta(
        hours=17, minutes=azar.randint(0, 50))
    valores = [envio, dia.strftime("%d/%m/%Y"), operario]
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
        libres = [t for i, t in enumerate(OPERARIOS[:12]) if (i, d.day) not in reservados]
        for t in azar.sample(libres, 3):
            filas.append(fila(t, d, jornada_normal()))

    # hora mal digitada
    j = jornada_normal()
    j[2][4] = "7:75"
    filas.append(fila(OPERARIOS[0], date(2026, 10, 7), j))

    # envío repetido: el mismo reporte mandado dos veces
    # jornada corta: al combinar los dos envíos no pasa de 10 labores
    j = jornada_normal()
    repetido = fila(OPERARIOS[1], date(2026, 10, 8), [j[0], j[1], j[3], j[4], j[-1]])
    filas.append(repetido)
    copia = list(repetido)
    copia[0] = repetido[0] + timedelta(minutes=6)
    filas.append(copia)

    # horas fuera de orden
    filas.append(fila(OPERARIOS[2], date(2026, 10, 9), [
        labor("0700", "A1"), labor("0930", "A2"), labor("0800", "A2"),
        labor("1200", "C1"), labor("1230", "A2"), labor("1630", "C3"),
    ]))

    # jornada sin marca de salida
    filas.append(fila(OPERARIOS[3], date(2026, 10, 14), jornada_normal()[:-1]))

    # turno nocturno
    filas.append(fila(OPERARIOS[12], date(2026, 10, 15), [
        labor("1800", "A1"), labor("1830", "A2"), labor("2200", "C1"),
        labor("2230", "A2"), labor("0200", "B2"), labor("0300", "C3"),
    ], envio=datetime(2026, 10, 16, 3, 5)))

    # domingo
    filas.append(fila(OPERARIOS[13], date(2026, 10, 18), [
        labor("0800", "B3"), labor("1200", "C3"),
    ]))

    # máquina que no está en el catálogo + pedido con letra
    filas.append(fila(OPERARIOS[4], date(2026, 10, 20), [
        labor("0700", "A1", num="1043A"), labor("0730", "A2", maquina="45", num="1043A"),
        labor("1200", "C1"), labor("1230", "A2", num="1043A"),
        labor("1630", "C3"),
    ]))

    # pedido con texto y salida anticipada
    filas.append(fila(OPERARIOS[14], date(2026, 10, 21), [
        labor("0700", "A3", num="VISITA"), labor("1100", "B1"), labor("1400", "C2"),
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
    ws.append(["Operarios", "Centros", "Labores", "Maquinas"])
    largo = max(map(len, (OPERARIOS, CENTROS, LABORES, MAQUINAS)))
    for i in range(largo):
        ws.append([lista[i] if i < len(lista) else None
                   for lista in (OPERARIOS, CENTROS, LABORES, MAQUINAS)])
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

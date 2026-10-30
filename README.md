# reporte-horas-normalizacion

[![Pruebas](https://github.com/riverapaezluisjose-code/reporte-horas-normalizacion/actions/workflows/pruebas.yml/badge.svg)](https://github.com/riverapaezluisjose-code/reporte-horas-normalizacion/actions/workflows/pruebas.yml)

Script en Python que convierte las respuestas de un Google Form de reporte de horas en una tabla limpia, una fila por labor, lista para análisis y Power BI.

> Todos los datos de este repositorio son ficticios. Trabajadores, órdenes, centros y máquinas fueron generados con `generar_demo.py`.

## El problema

En una planta de producción los operarios reportan su día en un formulario: quién es, qué fecha reporta y, por cada cambio de labor, la hora de inicio, la orden, el centro de trabajo, la actividad y la máquina. Google Forms guarda todo eso en una sola fila por envío, con hasta 26 bloques de seis columnas hacia la derecha. Esa tabla no sirve para sumar horas por orden ni por máquina.

Encima, los datos llegan como los escribe la gente: `730`, `7:30`, `7.30` o `4:00 p.m.` para la misma idea; envíos repetidos; turnos que pasan la medianoche; jornadas sin hora de salida.

La captura la hace [reporte-horas-apps-script](https://github.com/riverapaezluisjose-code/reporte-horas-apps-script). Este repo es lo que viene después: limpiar lo que se capturó.

## Qué hace

- Detecta los bloques por el texto del encabezado, no por la posición, así que no se rompe si alguien agrega una pregunta al formulario.
- Lee horas en formato militar, con dos puntos, con punto y con a.m./p.m. Las fechas siempre se leen como dd/mm.
- Ordena las labores de cada jornada y calcula hora de fin y horas dedicadas.
- Reconoce el cierre del turno (una PAUSA o un PERMISO como última labor) y el turno nocturno.
- Cruza centro, actividad y máquina contra el catálogo. Si un código no existe, conserva lo que digitó el operario y lo marca.
- No corrige nada por su cuenta: todo lo dudoso queda en las columnas `Severidad` y `Alertas`.

El resultado es un Excel con tres hojas: `Normalizado`, `Resumen_Alertas` y `Cuadre`. Esta última confirma que el número de bloques leídos es igual al de filas de salida más las descartadas, para saber que no se perdió ni se duplicó nada. Fechas y horas salen como tipos reales de Excel, no como texto.

## Cómo correrlo

```bash
pip install -r requirements.txt
python generar_demo.py   # opcional, los datos de ejemplo ya vienen en datos/
python normalizar.py
```

El resultado queda en `salida/reporte_normalizado.xlsx`. Para usar otros archivos:

```bash
python normalizar.py -e respuestas.xlsx -c catalogo.xlsx -s salida/horas.xlsx
python normalizar.py --modo-duplicados ultimo_envio
```

`-e` se puede repetir para apilar varios archivos de respuestas. Las pruebas corren con `pytest`, y en cada push GitHub Actions repite todo el flujo (datos demo, normalización, cuadre y pruebas) y deja el Excel resultante como descarga en la corrida.

## Antes y después

Un envío del formulario (recortado; en el original sigue hasta el bloque 26):

| Marca temporal | Trabajador | Fecha del reporte | Hora de inicio | Número de orden | Actividad | Máquina | Hora de inicio | Número de orden | Actividad | Máquina | … |
|---|---|---|---|---|---|---|---|---|---|---|---|
| 20/10/2026 17:27 | 505 OPERARIO DEMO 505 | 20/10/2026 | 0700 | 1043A | 10 - PREPARACIÓN | 8 - MAQUINA 08 | 0730 | 1043A | 11 - PRODUCCIÓN | 45 | … |

Lo mismo después de normalizar (algunas columnas):

| Ítem | Inicio | Fin | Horas | Orden | Actividad | Máquina | Tipo | Alertas |
|---|---|---|---|---|---|---|---|---|
| 1 | 07:00 | 07:30 | 0.5 | 1043A | 10 - PREPARACIÓN | 8 - MAQUINA 08 | Labor | OK |
| 2 | 07:30 | 12:00 | 4.5 | 1043A | 11 - PRODUCCIÓN | 45 | Labor | Máquina '45' no existe en el catálogo |
| 3 | 12:00 | 12:30 | 0.5 | 0 | 20 - PAUSA | 0 - SIN MAQUINA | Pausa | OK |
| 4 | 12:30 | 16:30 | 4.0 | 1043A | 11 - PRODUCCIÓN | 1 - MAQUINA 01 | Labor | OK |
| 5 | 16:30 | | | 0 | 20 - PAUSA | 0 - SIN MAQUINA | Fin de turno | OK |

## Alertas

Cada fila queda con una severidad (`Error`, `Advertencia`, `Info` u `OK`) y el texto de todas las alertas que le aplican. Las principales:

| Severidad | Alerta |
|---|---|
| Error | Hora de inicio vacía o inválida (`7:75`), fecha inválida o fuera de rango, trabajador sin código |
| Advertencia | Jornada enviada más de una vez, hora fuera de secuencia, jornada sin marca de salida, duración 00:00 |
| Advertencia | Centro, actividad o máquina que no está en el catálogo; orden con formato raro (`VISITA`); actividad productiva sin orden |
| Advertencia | Labor de más de 10 h, jornada de más de 14 h, reporte enviado muchos días después |
| Info | Domingo, festivo, turno nocturno, hora escrita con punto o sin minutos |

Una hora inválida no cierra el turno: esa labor queda como `Sin hora válida` y el resto de la jornada se marca como no confiable.

Los datos demo traen a propósito un caso de cada tipo: hora mal digitada, envío repetido, horas fuera de orden, jornada sin salida, turno nocturno, domingo, máquina fuera de catálogo y una orden con texto.

## Cómo adaptarlo

El catálogo vive en `datos/catalogo.xlsx`, hoja `Catalogo`, con cuatro columnas: `Trabajadores`, `Centro de trabajo`, `Actividad` y `Maquina`. Cada valor empieza por su código (`11 - PRODUCCIÓN`, `501 OPERARIO DEMO 501`), que es lo que se usa para cruzar.

Las reglas están en el diccionario `CONFIG` al inicio de `normalizar.py`: qué actividades cierran el turno, desde qué hora se considera turno nocturno, el patrón de las órdenes, los límites de horas, el país para los festivos (librería `holidays`) y qué hacer con los envíos repetidos (`combinar` o `ultimo_envio`).

## Licencia

MIT

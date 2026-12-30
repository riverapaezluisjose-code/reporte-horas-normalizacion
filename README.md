# ETL en Python para el histórico de horas

[![Pruebas](https://github.com/riverapaezluisjose-code/reporte-horas-normalizacion/actions/workflows/pruebas.yml/badge.svg)](https://github.com/riverapaezluisjose-code/reporte-horas-normalizacion/actions/workflows/pruebas.yml)

ETL en Python (pandas) que convierte las respuestas de un formulario de reporte de horas en una tabla limpia, con una fila por labor, lista para usar en Power BI.

> Todos los datos de este repositorio son ficticios. Operarios, pedidos, centros y máquinas fueron generados con `generar_demo.py`.

## De dónde sale

Lo hice para poder usar el histórico de horas de una planta: más de 20.000 registros. No todos tenían errores, pero los pasé todos por la misma limpieza para que sirvieran en las métricas. Ese histórico no está aquí; el repositorio trae datos de demostración.

## El problema

En una planta de producción los operarios reportan su día en un formulario: quién es, qué fecha reporta y, por cada cambio de labor, la labor, el pedido, el centro, la máquina y la hora de inicio. Google Forms guarda todo eso en una sola fila por envío, con hasta 10 bloques de seis columnas hacia la derecha. Esa tabla no sirve para sumar horas por pedido ni por máquina.

Además, los datos llegan como los escribe la gente: `730`, `7:30`, `7.30` o `4:00 p.m.` para la misma idea; envíos repetidos; turnos que pasan la medianoche; jornadas sin hora de salida.

## Antes y después

Un envío del formulario (recortado: faltan las columnas `Centro` y `¿Agregar otra labor?`, y en el original sigue hasta el bloque 10):

| Marca temporal | Fecha trabajada | Operario | Labor | Pedido | Máquina | Hora de inicio | Labor | Pedido | Máquina | Hora de inicio | … |
|---|---|---|---|---|---|---|---|---|---|---|---|
| 20/10/2026 17:39 | 20/10/2026 | 505 OPERARIO DEMO 505 | A1 - PREPARAR MÁQUINA | 1043A | 1 - MAQUINA 01 | 0700 | A2 - OPERAR MÁQUINA | 1043A | 45 | 0730 | … |

Lo mismo después de normalizar (algunas columnas):

| Consecutivo | Desde | Hasta | Horas | Pedido | Labor | Máquina | Tipo | Alertas |
|---|---|---|---|---|---|---|---|---|
| 1 | 07:00 | 07:30 | 0.5 | 1043A | A1 - PREPARAR MÁQUINA | 1 - MAQUINA 01 | Labor | OK |
| 2 | 07:30 | 12:00 | 4.5 | 1043A | A2 - OPERAR MÁQUINA | 45 | Labor | Máquina '45' no existe en el catálogo |
| 3 | 12:00 | 12:30 | 0.5 | 0 | C1 - DESCANSO | 90 - SIN MAQUINA | Descanso | OK |
| 4 | 12:30 | 16:30 | 4.0 | 1043A | A2 - OPERAR MÁQUINA | 6 - MAQUINA 06 | Labor | OK |
| 5 | 16:30 | | | 0 | C3 - FIN DE JORNADA | 90 - SIN MAQUINA | Fin de jornada | OK |

## Qué hace

- Ubica cada bloque por el texto de los encabezados, no por la posición. Si dentro de un bloque falta una columna o cambia de lugar, se detiene y dice cuál.
- Lee horas en formato militar, con dos puntos, con punto y con a.m./p.m. Las fechas siempre se leen como dd/mm.
- Ordena las labores de cada jornada y calcula hora de fin y horas dedicadas.
- Reconoce el cierre de la jornada (`C3 - FIN DE JORNADA` o `C2 - SALIDA ANTICIPADA` como última labor) y el turno nocturno. Un descanso (`C1`) nunca la cierra.
- Exige pedido en las labores del grupo A (preparar máquina, operar máquina y trabajo manual).
- Cruza centro, labor y máquina contra el catálogo. Si un código no existe, conserva lo que digitó el operario y lo marca.
- Unifica los formatos sin adivinar: lo dudoso queda marcado en las columnas `Severidad` y `Alertas`.

El resultado es un Excel con tres hojas: `Normalizado`, `Resumen_Alertas` y `Cuadre`. Esta última confirma que el número de bloques leídos es igual al de filas de salida más las descartadas, así se ve que no se perdió ni se duplicó nada. Si se pide dejar solo el último envío, los repetidos pasan a una cuarta hoja, `Descartados`. Fechas y horas salen como tipos reales de Excel, no como texto.

## Alertas

Cada fila queda con una severidad (`Error`, `Advertencia`, `Info` u `OK`) y el texto de todas las alertas que le aplican. Las principales:

| Severidad | Alerta |
|---|---|
| Error | Hora de inicio vacía o inválida (`7:75`), fecha inválida o fuera de rango, operario sin código |
| Advertencia | Jornada enviada más de una vez, hora fuera de secuencia, jornada sin marca de salida, duración 00:00 |
| Advertencia | Centro, labor o máquina que no está en el catálogo; pedido con formato raro (`VISITA`); labor del grupo A sin pedido |
| Advertencia | Labor de más de 10 h, jornada de más de 14 h, reporte enviado muchos días después |
| Info | Domingo, festivo, turno nocturno, hora escrita con punto o sin minutos |

Una hora inválida no cierra la jornada: esa labor queda como `Sin hora válida` y el resto de la jornada se marca como no confiable.

Los datos de demostración traen casos puestos a propósito: hora mal digitada, envío repetido, horas fuera de orden, jornada sin salida, turno nocturno, domingo, máquina fuera de catálogo y un pedido con texto.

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

## Cómo adaptarlo

El catálogo vive en `datos/catalogo.xlsx`, hoja `Catalogo`, con cuatro columnas: `Operarios`, `Centros`, `Labores` y `Maquinas`. Cada valor empieza por su código (`A2 - OPERAR MÁQUINA`, `501 OPERARIO DEMO 501`), que es lo que se usa para cruzar.

El formulario puede traer otras preguntas entre los bloques o al final, siempre que su título no empiece por `Labor`, `Operario`, `Fecha trabajada` ni `Marca temporal`.

Las reglas están en el diccionario `CONFIG` al inicio de `normalizar.py`: qué labores cierran la jornada, cuáles exigen pedido, desde qué hora se considera turno nocturno, el patrón de los pedidos, los límites de horas, el país para los festivos (librería `holidays`) y qué hacer con los envíos repetidos (`combinar` o `ultimo_envio`).

## Proyectos relacionados

Este ETL es el segundo paso de una cadena de tres:

1. [reporte-horas-apps-script](https://github.com/riverapaezluisjose-code/reporte-horas-apps-script): la app que reemplaza el formulario y captura una fila por labor desde el celular.
2. **reporte-horas-normalizacion** (este): limpia lo que se había reportado por formulario. Las primeras 11 columnas de la salida siguen el mismo orden que la hoja `Labores` de la app.
3. [trazabilidad-pedidos-power-bi](https://github.com/riverapaezluisjose-code/trazabilidad-pedidos-power-bi): informe de Power BI que sigue cada pedido desde la cotización hasta la entrega y lo cruza con las horas de planta.

## Licencia

[MIT](LICENSE)

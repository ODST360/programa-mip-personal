# pruebas/ — scripts de comprobación, fuera del programa

Aquí viven scripts que **no forman parte del programa**. El proyecto sigue
siendo dos pasos y nada más:

    python3 ejecutar.py      cálculos + Excel
    python3 reporte_mip.py   reporte Word

Nada de esta carpeta se ejecuta solo, nada escribe dentro del programa y nada viaja en la
entrega: `empaquetar.py` arma el ZIP con una lista fija de archivos de raíz y de
carpetas, y `pruebas/` no está en ninguna de las dos.

## Qué hay aquí y de dónde salió

| Archivo | Autor | Fecha | Para qué se escribió |
|---|---|---|---|
| `prueba_bloque_a.py` | Alejandro Acosta | 2026-09-17 | Comprobar el bloque A de Comparativos contra la maqueta y la regla de celda vacía |
| `nombres_por_clave.py` | Alejandro Acosta | 2026-10-25 | Pedir al Banco de Indicadores el nombre de cada clave de serie de los IQY, una clave por consulta, para armar `datos/series/claves_series.xlsx` (tarea S-A, PLAN 6.3) |
| `prueba_series_inegi.py` | Alejandro Acosta | 2026-10-25 | Probar el núcleo `motores/series_inegi.py` (tarea S-B, PLAN 6.3) con uno o varios IQY: imprime lo que irá a la hoja Validacion de cada serie (estado, copia, periodos con su marca, series contra claves distintas, columnas quitadas, avisos) |

Nació como script de un solo uso mientras se resolvía el pendiente 9.3 de
`PLAN_EQUIPO.md` (qué sectores forman cada agregado de Comparativos). El 24 de
septiembre de 2026 se movió aquí, junto con `probar_comparativos.py`, para que la
raíz vuelva a tener solo los dos programas; solo se corrigió la ruta a la raíz del
proyecto, su lógica no se tocó.

`probar_comparativos.py` se borró el 27 de septiembre de 2026 por decisión del
dueño del repositorio: traía su propia copia de las agrupaciones SCIAN, con el
sector 22 y sin el 93, la combinación que la auditoría del 17 de septiembre
descartó, y quien lo corriera podía creer que había que "arreglar" el motor al
revés. La pregunta que respondía ya está cerrada (9.3 y 9.15). Sigue en el
historial de git si alguien lo necesita.

## Cómo se corre

Desde la raíz del proyecto:

    python3 pruebas/prueba_bloque_a.py

    python3 pruebas/nombres_por_clave.py datos/series/calzado/*.iqy

`nombres_por_clave.py` necesita internet y tarda unos minutos (una consulta por clave).
Escribe `nombres_por_clave_AAAA-MM-DD.csv` en la carpeta desde donde se corre: es
material de trabajo para revisar el catálogo y no se sube al repositorio.

    python3 pruebas/prueba_series_inegi.py datos/series/calzado --copias <carpeta temporal>

`prueba_series_inegi.py` necesita internet para traer datos nuevos; sin internet usa la
última copia de cada IQY y lo avisa. Por omisión guarda la copia del día junto a cada IQY,
en `datos/series/`; con `--copias` la guarda en otra carpeta (y busca ahí también la
última copia), para probar sin escribir nada en `datos/`.

## Qué da hoy (comprobado el 27 de septiembre de 2026)

**5 de 5 filas coinciden** con la maqueta y la regla de celda vacía funciona.
Sigue alineado con el motor. Si algún día deja de coincidir, es el motor lo que
hay que revisar, no el script: el script no calcula, compara.

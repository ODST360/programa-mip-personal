# pruebas/ — scripts de comprobación, fuera del programa

Aquí vive un script que **no forma parte del programa**. El proyecto sigue
siendo dos pasos y nada más:

    python3 ejecutar.py      cálculos + Excel
    python3 reporte_mip.py   reporte Word

Nada de esta carpeta se ejecuta solo, nada escribe archivos y nada viaja en la
entrega: `empaquetar.py` arma el ZIP con una lista fija de archivos de raíz y de
carpetas, y `pruebas/` no está en ninguna de las dos.

## Qué hay aquí y de dónde salió

| Archivo | Autor | Fecha | Para qué se escribió |
|---|---|---|---|
| `lector_precios_iqy.py` | Lázaro Jiménez | 2026-10-28 | Borrador del lector de IQY de la herramienta de índices de precios (INPC por genérico, INPP por rama y clase): misma salida que `obtener_serie` del núcleo; exploración de fuentes, no conectado al programa (PLAN 6.3, acuerdo del 27 oct) |
| `recorte_por_catalogo.py` | Lázaro Jiménez | 2026-10-29 | Probar la regla de escala (archivos comunes en `datos/series/comunes/`, recorte por industria con `catalogo_industrias.py`): para cada industria dice qué series del PIB, la EMIM, el INPC y el INPP encuentra y cuáles no se publican; desde el 30 oct, si falta un archivo común muestra la tarjeta de instrucciones (`consola.tarjeta_insumo` con `datos/series/comunes/INSTRUCCIONES.md`) |
| `prueba_iqy_precios.py` | Lázaro Jiménez | 2026-10-28 | Correr ese lector con uno o varios IQY e imprimir lo que irá a Validacion, como `prueba_series_inegi.py`; `--copias` para no escribir en datos/ |
| `prueba_bloque_a.py` | Alejandro Acosta | 2026-09-17 | Comprobar el bloque A de Comparativos contra la maqueta y la regla de celda vacía |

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

## Qué da hoy (comprobado el 27 de septiembre de 2026)

**5 de 5 filas coinciden** con la maqueta y la regla de celda vacía funciona.
Sigue alineado con el motor. Si algún día deja de coincidir, es el motor lo que
hay que revisar, no el script: el script no calcula, compara.

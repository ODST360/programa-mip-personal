| **Etapa**       | Presentación (después de la etapa 1): versión CSV de las tablas validadas de cada Excel de resultados |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 0.1, 15 de octubre de 2026 (primera versión, a partir de los dos prompts de la tutora recibidos ese día: "Prompt maestro para Claude_CSV.docx" y "Prompt específico para Hoja 3_CSV.docx"). BORRADOR hasta que la tutora compare los CSV con sus tres archivos de referencia (pendiente CSV-1) |
| **Programa**    | `exportar_csv.py` (raíz del repositorio; se corre después de `python3 ejecutar.py`) |
| **Responsable** | EQUIPO WORD (PLAN_EQUIPO.md, sección 3). Solo lee los Excel de los dos equipos; no los modifica |

# Propósito

La tutora pidió que las tablas ya validadas de la maqueta sectorial existan también como
archivos CSV con un formato fijo, "listos para exportar". Su prompt maestro estaba
pensado para pedirle a una IA, tabla por tabla, que convirtiera el contenido a CSV. Este
programa hace esa conversión de forma automática y reproducible para TODAS las tablas de
TODAS las industrias, sin pasar por una IA y sin que nadie copie cifras a mano.

Principio (CLAUDE.md): la etapa 1 es la única que calcula. Este programa **no calcula, no
normaliza, no redondea por su cuenta y no inventa nada**: toma cada celda tal como el Excel
la muestra y la escribe como texto. Si una tabla no existe en el Excel, no existe en CSV.

# Entrada y salida

- **Entrada**: los Excel que deja `ejecutar.py` (opción 3) en `resultados/<Industria>/MIP/`
  (`MIP_<industria>_Resultados.xlsx`) y en `resultados/<Industria>/Indicadores_CE/`
  (`01_…` a `12_….xlsx`). También acepta el formato anterior
  `resultados/MIP_por_industria/<industria>/`.
- **Salida**: `resultados/<Industria>/CSV/` (se borra y se vuelve a escribir en cada
  corrida), con:
  - un CSV por hoja de tabla del Excel MIP: `InsTot_<Industria>.csv`,
    `Origen_<Industria>.csv`, `Demandas_<Industria>.csv`, `Clientes_<Industria>.csv`,
    `VAB_<Industria>.csv`, `Comparativos_<Industria>.csv` (patrón de los archivos de
    referencia de la tutora: `ClientesCerv.csv`, `DemandasCerv.csv`, `VABCerv.csv`);
  - un CSV por Excel de Censos, con el mismo nombre del Excel
    (`02_Uso_de_TICs_<Industria>.csv`, …); si un Excel CE tuviera más de una hoja de
    tabla, se agrega `_<Hoja>` al nombre;
  - `origen_csv.txt`: de qué Excel y hoja salió cada CSV, cuántos bloques y filas
    tiene, cuántas cifras se comprobaron y qué se omitió (sección "Origen").
- **Uso**: `python3 exportar_csv.py` (menú: una industria o Enter = TODAS);
  `python3 exportar_csv.py resultados/Calzado` (una carpeta);
  `python3 exportar_csv.py <archivo.xlsx>` (un Excel; el CSV queda en `CSV/` junto a él);
  `--outdir <carpeta>` manda todos los CSV a esa carpeta.
- `resultados/` está en `.gitignore`: los CSV nunca se versionan.

# Formato del CSV (reglas del prompt maestro de la tutora y cómo se cumplen)

Formato pedido:

```csv
Título
Encabezado1,Encabezado2,...
Dato1,Dato2,...
```

| # | Regla de la tutora | Cómo la cumple el programa |
|---|---|---|
| 1 | No inventes datos | Solo copia celdas. Una celda vacía en el Excel (denominador 0, "no aplica") es un campo vacío en el CSV; nunca 0. |
| 2 | No cambies nombres | Títulos, encabezados y categorías salen con el texto del Excel. Solo se quitan saltos de línea dentro de una celda y espacios repetidos o sobrantes ("Uniones de crédito " → "Uniones de crédito"). |
| 3-6 | No agregues notas, fuentes, observaciones ni metadatos | No se exportan: filas "Nota: …", pies de bloque (las tres líneas finales de `Comparativos`), filas de unidad sueltas ("%", "(Porcentaje)"), la hoja `Validacion` del MIP ni la hoja `Fuente` de cada Excel CE. Todo lo omitido se cuenta en `origen_csv.txt`. |
| 7 | No uses símbolo % | Los valores van como número. Si una celda de texto trae "41.8 %", se escribe 41.8. Los **encabezados** que se llaman "%" se conservan por la regla 2 (pendiente CSV-2). |
| 8 | Usa punto decimal | Punto decimal, sin separador de miles. |
| 9 | Conserva el número de decimales proporcionado | Se escriben los decimales que **muestra** el Excel, leídos del formato de número de la celda: `0.0` → un decimal (27 → 27.0), `#,##0.0` → un decimal (los valores absolutos de `VAB` bloque A y la columna `Total` de `Origen`, que el Excel muestra con un decimal). Sin formato de decimales ("General") se escribe el valor sin ceros de más. |
| 10 | Mantén exactamente los nombres de categorías | Regla 2. |
| 11 | Varios bloques en un archivo: fila vacía, repetir título, repetir encabezados | Cada hoja va a UN CSV; sus bloques (uno por unidad SCIAN en `InsTot`, `Origen`, `Clientes` y en los Excel CE; bloques A-D en `Demandas`; A-B en `VAB` y `Comparativos`) se separan con una fila vacía y cada uno repite título y encabezados. |
| 12 | Fila "Total" solo si está en la tabla original | Nunca se suma nada. Las filas "Total", "Total ajustado (sin comercio)" y la columna "Total" del bloque D de `Demandas` salen porque existen en el Excel. |
| 13 | Entregar únicamente el contenido CSV | El CSV lleva título, encabezados y datos; nada más. |

Detalles de forma decididos por el EQUIPO WORD el 15 oct 2026 (confirmar con la tutora,
pendiente CSV-1):

- **Título en una sola línea.** Si la hoja tiene un título general y cada bloque el suyo
  ("Demandas — Composición de la demanda (…)" y "A. Sin FBKF ni VarExist — …"), el CSV los
  une con " — " en una línea, para respetar el formato "Título / Encabezados / Datos".
- **Título de respaldo en Censos.** Las hojas finales CE 01, 05, 06, 08, 09, 10, 11 y 12 no
  traen título general en la hoja; se usa el nombre del indicador que el propio Excel
  escribe en su hoja `Fuente` ("Indicador: Distribución por estrato de personal ocupado").
  No se inventa: es el nombre con el que la etapa 1 identifica la tabla.
- **Encabezado de dos niveles** (CE 06 y 07: "Micros" sobre "Hasta 2, 3 a 5, De 6 a 10") se
  funde en un solo renglón: "Micros (Hasta 2)", "Micros (3 a 5)", "Pequeñas (De 11 a 50)".
- **Codificación** UTF-8 con BOM (para que Excel en Windows muestre los acentos al abrir el
  CSV con doble clic), separador coma, textos con coma entre comillas (estándar CSV),
  fin de línea CRLF (estándar del módulo `csv`).

# Qué hojas se exportan (y cuáles no)

Se exportan únicamente las **tablas de resultados**, por nombre de hoja (contrato, no
posición):

| Excel | Hojas que se exportan | Hojas que NO se exportan y por qué |
|---|---|---|
| MIP (`MIP_*_Resultados.xlsx`) | `InsTot`, `Origen`, `Demandas`, `Clientes`, `VAB`, `Comparativos` (PLAN_EQUIPO.md 5.1 y 5.2) | `Validacion` (memoria de cálculo; metadatos), `DatosGorigen` y `DatosGorigencomp` (auxiliares ocultas de las gráficas), Chartsheets |
| Censos (`01_…` a `12_…`) | Las hojas finales que fija el prompt 05: `TablasCon100` (01), `Hoja1` (02, 03, 04), `Tabla` (05), `Tablas` (06, 07, 08, 09), `Final` (10, 11, 12) | `Fuente` (ficha de fuente), `Rama_y_clases_detectadas` (detección de la base en valores absolutos, no es un indicador), `Base*`, `Calc*`, `BaseCalc*` (hojas de cálculo con fórmulas o base cruda) |

Una hoja visible que no esté en ninguna de las dos listas se avisa en consola y no se
exporta (si debe salir, se agrega a la lista en `exportar_csv.py` y aquí).

# Qué se omite dentro de una hoja y por qué

- **Campos que existen solo para que el Word no calcule** (PLAN_EQUIPO.md 5.4): las filas
  "Mapa: resto desde el séptimo", "Mapa: total" y "Principales proveedores (suma de los
  cuatro primeros)" de `InsTot` y `Clientes`; las columnas "Destacado" de `Origen` y
  "Comparación con la industria" de `Comparativos`; y la columna "Nivel" del indicador 09
  de Censos, que marca la fila del agregado para el Word y el PNG (tarea E4). No forman
  parte de la tabla publicada. La columna "Total" del bloque D de `Demandas` sí se
  conserva (regla 12: es una columna explícita de la tabla).
- **Filas de nota** ("Nota: VBP = Insumos + VAB…" en `VAB`) y **pies de bloque** (las
  tres líneas finales de `Comparativos`): reglas 3 a 6.
- **Filas de unidad sueltas** ("%" en CE 10, 11 y 12; "(Porcentaje)" en CE 07): regla 7.
- **Columnas sin encabezado ni datos** dentro de un bloque (las columnas F y G que
  `Demandas` solo usa en el bloque B).

# Cómo detecta los bloques (todo dinámico; nunca rangos ni posiciones fijas)

1. Lee toda la hoja como matriz de (valor, formato de número).
2. Agrupa las columnas con datos en tramos separados por columnas totalmente vacías (las
   hojas `Tablas` de CE 06 y 07 traen los bloques lado a lado).
3. Dentro de cada tramo, separa las filas en corridas por filas vacías.
4. En cada corrida: las filas de **una sola celda de texto** que preceden a los
   encabezados son título (o nota, o unidad, según su texto); los **encabezados** son la
   primera fila con dos o más celdas, todas de texto; si la fila siguiente también es solo
   texto y rellena huecos de la anterior, es el segundo nivel del encabezado y se funde;
   lo que sigue hasta la fila vacía son **datos**.
5. La primera corrida de la hoja fija el **título general**: si solo trae texto (sin
   encabezados), todo es título general; si trae título, encabezados y datos, el título
   general es lo que precede al último renglón de título.
6. Una corrida sin encabezados que no sea la primera es pie de bloque y no se exporta.

# Origen de cada cifra del CSV

Cada CSV copia celda por celda una hoja de un Excel de la etapa 1; el origen de esas
cifras (archivo, hoja, fila, columna, fórmula y unidad) está documentado en el prompt 01 y
la hoja `Validacion` (MIP) y en el prompt 05 y las hojas `Fuente` (Censos). Este programa
añade un eslabón trazable: `origen_csv.txt` dice, por CSV, de qué Excel y hoja salió,
cuántos bloques y filas de datos tiene, cuántas cifras se comprobaron y qué se omitió
(filas solo-Word, notas, pies, unidades).

**Comprobación automática.** Al escribir cada CSV, el programa lo vuelve a leer y compara
cada cifra con la celda del Excel de la que salió (misma cifra con los decimales del
formato). Cualquier discrepancia se marca como ERROR en consola, en el resumen y en
`origen_csv.txt`. En la corrida del 15 oct 2026 (6 industrias de la opción 3 y 15 de la
opción 2): 0 discrepancias, 0 avisos.

# Consola

Mismo estilo que los otros dos pasos (`consola.py`, W10): portada, menú de industria,
barra de avance e industria i de n, una línea ✔ por CSV con bloques y cifras comprobadas,
⚠ por hoja no reconocida o bloque sin encabezados, ✖ por discrepancia, y resumen final por
industria. Si no hay Excel de resultados, lo explica y pide correr primero `ejecutar.py`.

# Control de calidad (antes de dar algo por terminado)

- Correr `python3 exportar_csv.py` con Enter (TODAS) y confirmar 0 errores y 0 avisos.
- Abrir dos o tres CSV y comprobar: título, encabezados y datos; bloques separados por una
  fila vacía con título y encabezados repetidos; ningún "%" en los valores; mismos
  decimales que el Excel; ninguna fila "Mapa:", "Nota:" ni columna "Destacado".
- `origen_csv.txt` debe listar todos los CSV de la carpeta con su Excel y hoja.
- Si el EQUIPO EXCEL cambia nombres de hojas finales o agrega campos solo-Word, hay que
  actualizar las listas de `exportar_csv.py` y este prompt (anotar en la Bitácora).

# Pendientes por decidir en equipo (15 oct 2026)

- **CSV-1 (tutora).** Los tres archivos de referencia que citan sus prompts
  (`ClientesCerv.csv`, `DemandasCerv.csv`, `VABCerv.csv`) no venían en la carpeta.
  Conseguirlos y compararlos con `Clientes_Cerveza.csv`, `Demandas_Cerveza.csv` y
  `VAB_Cerveza.csv`: separador, codificación, título en una línea, decimales, qué filas
  trae su Clientes (¿con o sin "DI - Demanda intermedia ajustada" y "Resto"?).
- **CSV-2 (tutora).** Encabezados que se llaman "%" (`InsTot`, `Clientes`, CE 03 y 08) y
  "% Mujeres (del personal informal)" (CE 12): hoy se conservan por la regla 2. Si la regla
  7 también los alcanza, el rótulo lo cambia el EQUIPO EXCEL en el Excel (el exportador
  no renombra nada).
- **CSV-3 (EQUIPO EXCEL, tarea propuesta E13).** El "Prompt específico para Hoja 3" pide
  la tabla "Importancia de las clases que componen la Industria del calzado" (Clase |
  Unidades económicas | Producción bruta | Personal ocupado, en porcentaje de la rama).
  Esa tabla **no existe en ningún Excel**: sus cifras son la participación de cada clase
  en el total de la rama de la hoja `Rama_y_clases_detectadas` del indicador 01 (3813 /
  9123 = 41.8 % de UE; 51092.2 / 68786.0 = 74.3 % de producción bruta; 74736 / 117425 =
  63.6 % de personal ocupado; coinciden con el ejemplo de la tutora). El exportador no la
  calcula (las etapas de presentación no calculan): hace falta una hoja final nueva en el
  Excel 01 (o un Excel 13) con esa tabla, con su origen en el prompt 05, y entonces se
  exporta sola.
- **CSV-4 (EQUIPO EXCEL).** `ejecutar.py` arma `PAQUETE_<Industria>_*.zip` con todo lo que
  hay en la carpeta de la industria; si se corre después de este programa, una carpeta
  `CSV/` de una corrida anterior entraría al ZIP con cifras viejas. Opciones: que
  `ejecutar.py` borre `CSV/` al empezar la industria, o que llame a `exportar_csv.py` al
  final y los CSV entren al paquete ya actualizados.
- **CSV-5 (tutora).** Confirmar que los campos solo-Word (5.4), la columna "Nivel" de CE
  09 y las filas de unidad quedan fuera, y que la columna "Total" del bloque D de
  `Demandas` se queda.
- **CSV-6 (archivos compartidos, W5).** Agregar el paso a `LEEME.txt`, `README.md` y al
  manual cuando se toquen los archivos compartidos.

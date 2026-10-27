| **Etapa**       | Presentación (después de la etapa 1): versión CSV de las tablas de cada industria, para quien arma la maqueta |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 0.5, 19 de octubre de 2026 (0.5: `ImportanciaClases_<Ind>.csv` en `maqueta/` y la hoja `Importancia_clases` del Excel 01 en `hojas_excel/` (E13, resuelve CSV-4); la hoja `Oraciones` del 01 (E11) no se exporta. 0.4: clave SCIAN de la industria en el título de las seis tablas de cadenas de valor de `maqueta/` y columna de unidad en Demandas, leída de las filas "Código rector", "Nombre rector" y "Nivel rector" de Validacion; comparación con los doce CSV de Calzado de la tutora, `prompts/referencias/csv_tutora_2026-10-16/`. 0.3: `maqueta/` incluye los doce indicadores de Censos con lo que dibuja cada gráfica del Word; los títulos salen de `TITULOS_GRAFICA_CE` de `reporte_mip.py`. 0.2: dos juegos de CSV; `maqueta/` reproduce las tablas del Word con el formato de los seis CSV de referencia de la tutora para Cerveza, recibidos ese mismo día; números sin ceros de relleno como en esos archivos. 0.1: primera versión a partir del "Prompt maestro para Claude_CSV" y el "Prompt específico para Hoja 3_CSV"). BORRADOR hasta que la tutora revise `resultados/Cerveza/CSV/maqueta/` contra sus archivos (pendiente CSV-1) |
| **Programa**    | `exportar_csv.py` (raíz del repositorio; se corre después de `python3 ejecutar.py`) |
| **Responsable** | EQUIPO WORD (PLAN_EQUIPO.md, sección 3). Solo lee los Excel de los dos equipos; reutiliza los lectores de `reporte_mip.py` |

# Propósito

Referencias de la tutora, tal como llegaron el 15 oct 2026, en `prompts/referencias/csv_tutora_2026-10-15/`: los dos prompts (`Prompt maestro para Claude_CSV.docx`, `Prompt específico para Hoja 3_CSV.docx`) y sus seis CSV de Cerveza (`ClientesCerv.csv`, `DemandasCerv.csv`, `VABCerv.csv`, `InsumTotCerv.csv`, `InsumosNacioanlesImportadosCerv.csv`, `ImpactosCerv.csv`). Se conservan sin tocar (Latin-1, la errata del nombre y el bloque de textil incluidos): son evidencia, no material para corregir. El 16 oct 2026 llegaron sus doce CSV de Calzado (seis tablas, cada una por rama y por clase), guardados igual en `prompts/referencias/csv_tutora_2026-10-16/`; la comparación está más abajo.

La tutora pidió que las tablas de la maqueta sectorial existan también como archivos CSV
con un formato fijo, "listos para exportar", para quien arma la maqueta a partir del Word.
Su prompt maestro estaba pensado para pedirle a una IA, tabla por tabla, la conversión a
CSV; sus seis archivos de Cerveza muestran el resultado esperado: **una tabla por gráfica
del Word, solo el agregado de la industria, con título editorial**. Este programa produce
eso de forma automática y reproducible para todas las industrias, y además deja un
volcado completo de las hojas del Excel por si se necesita el detalle.

Principio (CLAUDE.md): la etapa 1 es la única que calcula. Este programa **no calcula, no
normaliza, no redondea por su cuenta y no inventa nada**. Las tablas del Word se leen con
las mismas funciones que usa `reporte_mip.py`, así que traen exactamente las filas de cada
gráfica; el volcado copia celda por celda.

# Entrada y salida

- **Entrada**: los Excel que deja `ejecutar.py` (opción 3) en `resultados/<Industria>/MIP/`
  (`MIP_<industria>_Resultados.xlsx`) y en `resultados/<Industria>/Indicadores_CE/`
  (`01_…` a `12_….xlsx`). También acepta el formato anterior
  `resultados/MIP_por_industria/<industria>/`.
- **Salida**: `resultados/<Industria>/CSV/` (se borra y se vuelve a escribir en cada
  corrida):

| Carpeta | Qué trae | Para quién |
|---|---|---|
| `CSV/maqueta/` | Las tablas del Word, una por gráfica. Cadenas de valor, solo el agregado: `InsumTot_<Ind>.csv`, `InsumosNacionalesImportados_<Ind>.csv`, `ComparativoInsumos_<Ind>.csv`, `VAB_<Ind>.csv`, `Demandas_<Ind>.csv`, `Clientes_<Ind>.csv` (nombres según los de la tutora: `InsumTotCerv.csv`, `InsumosNacioanlesImportadosCerv.csv`, `VABCerv.csv`, `DemandasCerv.csv`, `ClientesCerv.csv`; `ComparativoInsumos` es la figura de la sección 4, que ella no tenía). Censos: los doce indicadores con el nombre del Excel (`01_Estratos_<Ind>_COMPLETO_Formateado.csv`, `02_Uso_de_TICs_<Ind>.csv`, …) y lo que dibuja cada gráfica (tabla de abajo) | Quien arma la maqueta |
| `CSV/hojas_excel/` | Cada hoja de tabla completa, con todas las unidades SCIAN y todos los bloques: `InsTot_<Ind>.csv`, `Origen_<Ind>.csv`, `Demandas_<Ind>.csv`, `Clientes_<Ind>.csv`, `VAB_<Ind>.csv`, `Comparativos_<Ind>.csv` del MIP y un CSV por Excel de Censos con el nombre del Excel (`02_Uso_de_TICs_<Ind>.csv`, …) | Detalle y respaldo |
| `CSV/origen_csv.txt` | De qué Excel, hoja y lector salió cada CSV, bloques, filas, cifras comprobadas y qué se omitió | Auditoría (prompt 04) |

- **Uso**: `python3 exportar_csv.py` (menú: una industria o Enter = TODAS);
  `python3 exportar_csv.py resultados/Calzado` (una carpeta);
  `python3 exportar_csv.py <archivo.xlsx>` (un Excel; el CSV queda en `CSV/` junto a él);
  `--outdir <carpeta>` manda los CSV a esa carpeta.
- `resultados/` está en `.gitignore`: los CSV nunca se versionan.

# Formato del CSV (reglas del prompt maestro y cómo se cumplen)

```csv
Título
Encabezado1,Encabezado2,...
Dato1,Dato2,...
```

| # | Regla de la tutora | Cómo la cumple el programa |
|---|---|---|
| 1 | No inventes datos | Solo copia valores leídos. Una celda vacía (denominador 0, n.d.) es un campo vacío; nunca 0. |
| 2 | No cambies nombres | Conceptos y categorías salen con el texto de la fuente (solo se quitan saltos de línea y espacios sobrantes). Los rótulos de las filas Total se dejan como vienen del Excel: "Total" (InsTot), "Total ajustado (sin comercio)" (Origen, pendiente 9.5), "DI - Demanda intermedia ajustada" (Clientes). Si se quieren otros, se cambian en el Excel (CSV-3). |
| 3-6 | No agregues notas, fuentes, observaciones ni metadatos | Fuera: filas "Nota: …", pies de bloque, filas de unidad sueltas ("%", "(Porcentaje)"), la hoja `Validacion` y la hoja `Fuente`. Lo omitido se cuenta en `origen_csv.txt`. |
| 7 | No uses símbolo % | Los valores van como número. Los **encabezados** llamados "%" se conservan por la regla 2 (en los CSV de la tutora también: "Actividad,%", "Concepto,%"). |
| 8 | Usa punto decimal | Punto decimal, sin separador de miles. |
| 9 | Conserva el número de decimales proporcionado | Se escribe el valor tal como está guardado en la celda, sin ceros de relleno: 100, 16, 2.7 (igual que en sus archivos: "Total,100", "Elaboración de malta,16"). Los absolutos de `hojas_excel/` salen con los decimales guardados (22039.873). |
| 10 | Mantén exactamente los nombres de categorías | Regla 2. |
| 11 | Varios bloques en un archivo: fila vacía, repetir título y encabezados | `maqueta/Demandas_<Ind>.csv` trae dos bloques (demanda final e intermedia; componentes de la demanda final), como `DemandasCerv.csv`. En `hojas_excel/` cada bloque de la hoja va con su título y encabezados. |
| 12 | Fila "Total" solo si está en la tabla original | Nunca se suma nada; las filas Total salen porque existen en el Excel. |
| 13 | Entregar únicamente el contenido CSV | Título, encabezados y datos; nada más. |

Forma común a los dos juegos: UTF-8 con BOM (Excel en Windows muestra bien los acentos
al abrir con doble clic; los archivos de la tutora venían en Latin-1 porque los guardó
desde Excel), separador coma, textos con coma entre comillas, fin de línea CRLF.

# Juego `maqueta/`: las tablas del Word

Una por gráfica del capítulo de cadenas de valor (prompt 03), en el orden de las secciones,
solo el agregado de la industria. Título = el mismo que escribe el Word sobre la gráfica
(`titulo_grafica`), con el nombre editorial de `Validacion` (W6). Encabezados = los de los
CSV de la tutora donde los dio; los del Word donde no.

**Clave SCIAN de la industria (16 oct 2026).** Los CSV de Calzado de la tutora identifican
cada tabla con la unidad de la MIP: "3162 - Fabricación de calzado" como título de la tabla
de insumos por rama, como etiqueta de fila con columna "Rama" o "Clase" en demandas y VAB, y
como título de cada bloque por clase. Los nuestros solo llevaban el nombre editorial. Desde
0.4, las seis tablas de cadenas de valor llevan al final del título "(SCIAN <código> -
<nombre>)" y `Demandas_<Ind>.csv` una primera columna cuyo encabezado es el nivel ("Rama",
"Clase", "Subsector", "Sector") y cuyo valor es "<código> - <nombre>". La clave se LEE de
las filas "Código rector", "Nombre rector" y "Nivel rector" de Validacion (etapa 1,
`unidad_clave` de `motores/mip_por_industria.py`: el código rector del catálogo o, con una
sola unidad SCIAN, esa unidad; contrato en PLAN_EQUIPO.md 5.5) con
`rector_desde_validacion` de `reporte_mip.py`, la misma función del Word. Si las filas
faltan o están vacías (industria con varias unidades y sin rector: automotriz, chocolate,
juguetes, química, textil), los títulos van sin clave, la columna de Demandas se llama
"Unidad SCIAN" y queda vacía, y se avisa en consola y en `origen_csv.txt`; nunca se deduce
una clave. Los doce CSV de Censos no la llevan: su base es la rama de los Censos
Económicos, que no siempre es la unidad de la MIP (cerveza: 3121 en Censos, 312120 en la
MIP). `origen_csv.txt` anota la clave usada en su cuarta línea.

| Archivo | Sección del Word | Lector de `reporte_mip.py` | Filas | Encabezados |
|---|---|---|---|---|
| `InsumTot_<Ind>.csv` | 2, "Proveedores estratégicos de {IND}" | `parse_instot` (último bloque de `InsTot`) | Total, Top 10 ("código - concepto" en una columna), Resto de las actividades | `Concepto, %` |
| `InsumosNacionalesImportados_<Ind>.csv` | 3, "Integración nacional e importada de insumos de {IND}" | `parse_origen` (último bloque de `Origen`) | Total ajustado, Top 10, Resto (E9; la tutora no traía Resto porque su versión del programa no lo tenía) | `Concepto, Nal, Imp` |
| `ComparativoInsumos_<Ind>.csv` | 4, "Comparativo de insumos: nacionales e importados" | `parse_comparativos` bloque A | cinco conceptos | `Concepto, Insumos nacionales, Insumos importados` |
| `VAB_<Ind>.csv` | 5, "Componentes del Valor de la producción" | `parse_comparativos` bloque B | cinco conceptos (la tutora traía tres: su programa no tenía Servicios ni Comercios) | `Denominación, Insumos totales, Valor agregado bruto` |
| `Demandas_<Ind>.csv` | 6 y 7, "Demanda final e intermedia de {IND}" y "Componentes de la demanda final de {IND}" | `parse_demandas` (bloques B y D de la hoja) | dos bloques de una fila; la primera columna es la etiqueta de la unidad ("3162 - Fabricación de calzado"), como en los CSV de Calzado de la tutora (desde 0.4; los de Cerveza no la traían) | `<Nivel>, Demanda intermedia, Demanda final` y `<Nivel>, Consumo privado y de gobierno, Exportaciones` (`<Nivel>` = "Rama", "Clase"…, de Validacion; rótulo del consumo del Word desde W7; la tutora tenía "Consumo Privado, Exportaciones de bienes y servicios") |
| `Clientes_<Ind>.csv` | 8, "Clientes estratégicos de {IND}" | `parse_clientes` (último bloque de `Clientes`) | DI (100), Top 10, Resto | `Actividad, %` |

**Importancia de las clases (`ImportanciaClases_<Ind>.csv`, 19 oct 2026).** La tabla del
"Prompt específico para Hoja 3" de la tutora. Sale de la hoja `Importancia_clases` del
Excel 01 (E13, prompt 05): la escribe la etapa 1 y aquí solo se presenta
(`tabla_importancia`). Título = el general de la hoja ("Importancia de las clases que
componen la industria") con el nombre editorial en lugar de "la industria" ("Importancia
de las clases que componen la industria del calzado"; en Automotriz, "de las ramas … la
industria automotriz"); encabezados `Clase` (o `Rama`, `Subsector`), `Unidades
económicas`, `Producción bruta`, `Personal ocupado`; código y denominación unidos en la
primera columna ("316211 Fabricación de calzado con corte de piel y cuero"), como en el
archivo de la tutora. Solo existe si la industria tiene más de una unidad (Cerveza no lo
tiene). Cotejado con el ejemplo de Calzado de la tutora: las 15 cifras iguales.

**Censos en `maqueta/`.** Un CSV por indicador, con el título que el Word pone sobre su
gráfica (`TITULOS_GRAFICA_CE` de `reporte_mip.py`, el mismo diccionario que usa
`capitulo_censos`; sin la línea de unidades) y los encabezados de la hoja final. Trae
exactamente lo que dibuja la gráfica (`motores/graficas_ce.py`, prompt 05 "Nivel de
detalle"), leído con la misma detección dinámica de bloques de `hojas_excel/`:

| Indicadores | Lo que dibuja el Word | CSV de `maqueta/` |
|---|---|---|
| 01, 02, 03, 04, 06, 07, 08, 10, 11 | El primer bloque de la hoja final, que es el agregado de la industria | Ese bloque, una tabla |
| 05 y 09 | Todos los renglones (agregado y cada unidad) | La tabla completa (09 sin la columna `Nivel`, marcador del Word) |
| 12 | Todos los bloques, uno por unidad | Todos los bloques, separados por fila vacía, con el título repetido |

Si cambian las gráficas de Censos (qué bloque dibujan), se ajusta `BLOQUES_CE_MAQUETA` en
`exportar_csv.py` y esta tabla.

Lo que el Word dejaría en [PENDIENTE] (falta una hoja o un bloque) no se escribe: se avisa
en consola y en `origen_csv.txt`. El mapa de encadenamientos (sección 1) no tiene CSV: sus
cifras son las de estas tablas. `ImpactosCerv.csv` de la tutora (actividades impactadas por
sector: primario 3, secundario 85, comercio y servicios 110, total 198) no sale de ningún
Excel ni del Word (CSV-2).

**Comparación con los archivos de la tutora (Cerveza, 15 oct 2026).** Todas las cifras
coinciden, con tres diferencias explicables: su Clientes trae Top 14 + Resto 3.7 y el
programa Top 10 + Resto 9.8 (pendiente 9.4); su VAB trae tres conceptos y arrastra un
segundo bloque de la industria textil (resto de plantilla), el programa cinco conceptos;
su nacional/importado no trae la fila Resto (45.9 / 54.1) que el programa sí tiene desde E9.

**Comparación con los archivos de la tutora (Calzado, 16 oct 2026).** Doce CSV
(`prompts/referencias/csv_tutora_2026-10-16/`): las seis tablas, cada una "rama" (el
agregado 3162) y "clase" (las cinco clases, en bloques lado a lado). Cotejo por código
SCIAN contra `resultados/Calzado/CSV/hojas_excel/`: 202 cifras, todas iguales salvo tres
"Resto" de Clientes, porque ella lista Top 15 y el programa Top 10 (9.4). Lo que sí
faltaba y se atendió en 0.4: la clave SCIAN de la industria (arriba). Lo que queda
pendiente o es decisión de otros:
- Demanda intermedia y final: sus cifras (16.4 / 83.6 en la rama) son las del bloque A de
  la hoja Demandas (sin FBKF ni variación de existencias); el Word y el CSV usan el bloque
  B (16.5 / 83.5). Es la decisión 6 pendiente con la responsable (PLAN_EQUIPO.md, W9). Los
  componentes de la demanda final sí coinciden (bloque D).
- Tablas por clase: ella entrega cada tabla también por clase; el programa solo las tiene
  en `hojas_excel/`, apiladas y con título técnico (CSV-9).
- "03 impactos": cuenta de actividades proveedoras por sector. Su total coincide EXACTO con
  el número de proveedores con compra positiva en la matriz Total de la MIP (rama 3162:
  118; clases 316211: 206, 316212: 169, 316213: 170) y el sector primario también, pero su
  reparto entre secundario y terciario no se reproduce con ninguna agrupación SCIAN (rama:
  ella 2 / 12 / 104, la MIP 2 / 56 / 60 con primario = 11, secundario = 21 a 33, comercio y
  servicios = 43 en adelante). Es un cálculo nuevo: corresponde a la etapa 1 (CSV-2).
- Errores en sus archivos, que no se imitan: "02 origen calzado clase" trae datos de
  chocolate y confitería y el encabezado de "03 impactos calzado clase" también; erratas en
  títulos ("comprales", "laindustria", "Elaboración calzado"); el VAB por rama se titula
  "Demandas de calzado"; el VAB por clase usa rótulos crudos de la MIP ("UETONI", "__cB.1bV");
  el bloque de clientes de 316219 termina en "524130 … 0" en vez de "Resto"; lista clientes
  con 0.0 (el Excel del programa los omite); rótulos "Total de insumos" y "Total" (CSV-3).

# Juego `hojas_excel/`: qué hojas se exportan (y cuáles no)

| Excel | Hojas que se exportan | Hojas que NO se exportan y por qué |
|---|---|---|
| MIP (`MIP_*_Resultados.xlsx`) | `InsTot`, `Origen`, `Demandas`, `Clientes`, `VAB`, `Comparativos` (PLAN_EQUIPO.md 5.1 y 5.2) | `Validacion` (memoria de cálculo), `DatosGorigen` y `DatosGorigencomp` (auxiliares ocultas de las gráficas), Chartsheets |
| Censos (`01_…` a `12_…`) | Las hojas finales que fija el prompt 05: `TablasCon100` (01), `Hoja1` (02, 03, 04), `Tabla` (05), `Tablas` (06, 07, 08, 09), `Final` (10, 11, 12); y `Importancia_clases` del 01 (E13), como `01_…_Importancia_clases.csv` (el de `TablasCon100` conserva su nombre) | `Fuente` (ficha de fuente), `Rama_y_clases_detectadas` (detección de la base, absolutos), `Oraciones` (01: campos de las oraciones comparativas, solo para el Word, E11), `Base*`, `Calc*`, `BaseCalc*` (hojas de cálculo con fórmulas o base cruda) |

Una hoja visible que no esté en ninguna lista se avisa en consola y no se exporta.

Dentro de una hoja se omiten, con su razón:

- **Campos que existen solo para que el Word no calcule** (PLAN_EQUIPO.md 5.4): filas
  "Mapa: resto desde el séptimo", "Mapa: total" y "Principales proveedores (suma de los
  cuatro primeros)" de `InsTot` y `Clientes`; columnas "Destacado" de `Origen` y
  "Comparación con la industria" de `Comparativos`; y la columna "Nivel" del indicador 09
  de Censos, que marca la fila del agregado para el Word y el PNG (tarea E4). La columna
  "Total" del bloque D de `Demandas` sí se conserva (regla 12).
- **Filas de nota** ("Nota: VBP = Insumos + VAB…" en `VAB`) y **pies de bloque** (las
  tres líneas finales de `Comparativos`): reglas 3 a 6.
- **Filas de unidad sueltas** ("%" en CE 10, 11 y 12; "(Porcentaje)" en CE 07): regla 7.
- **Columnas sin encabezado ni datos** dentro de un bloque.

Título de cada bloque: título general de la hoja + " — " + título del bloque. Las hojas
finales de Censos sin título general usan el nombre del indicador que el propio Excel
escribe en su hoja `Fuente` ("Indicador: …"). Un encabezado de dos niveles (CE 06 y 07) se
funde: "Micros (Hasta 2)".

Cómo detecta los bloques (todo dinámico; nunca rangos ni posiciones fijas): lee la hoja
como matriz; agrupa las columnas con datos en tramos separados por columnas vacías (CE 06 y
07 traen los bloques lado a lado); dentro de cada tramo separa corridas por filas vacías;
en cada corrida, las filas de una sola celda de texto antes de los encabezados son título
(o nota, o unidad), los encabezados son la primera fila con dos o más celdas todas de
texto (más el segundo renglón si rellena huecos del primero) y lo demás son datos. La
primera corrida fija el título general; una corrida sin encabezados que no sea la primera
es pie de bloque.

# Origen de cada cifra del CSV

`maqueta/`: cada tabla sale del mismo lector del Word, documentado en la sección "Origen
de cada cifra del Word" del prompt 03 (hoja, anclaje, columnas y etapa 1 que la produce).
`hojas_excel/`: copia celda por celda de la hoja indicada; el origen de esas cifras está en
el prompt 01 y la hoja `Validacion` (MIP) y en el prompt 05 y las hojas `Fuente` (Censos).
`origen_csv.txt` cierra la cadena: por CSV, Excel, hoja y lector, bloques, filas, cifras
comprobadas y omisiones.

**Comprobación automática.** Cada CSV se vuelve a leer y cada cifra se compara con el
valor del que salió. Una discrepancia es ERROR en consola, en el resumen y en
`origen_csv.txt`. Corrida del 15 oct 2026 (6 industrias de la opción 3 y 15 de la
opción 2): 36 CSV por industria completa, 0 discrepancias, 0 avisos. El Word de las 21
carpetas se regeneró después de mover los títulos de Censos al diccionario: texto idéntico.
Corrida del 16 oct 2026 (0.4, tras regenerar los Excel con las filas de la clave): 21
carpetas, 0 discrepancias; avisos solo en las cinco industrias sin clave SCIAN.

# Consola

Mismo estilo que los otros dos pasos (`consola.py`, W10): portada, menú de industria,
barra de avance e industria i de n, una línea ✔ por CSV (`maqueta/…` u
`hojas_excel/…`) con bloques y cifras comprobadas, ⚠ por tabla que el Word dejaría
pendiente u hoja no reconocida, ✖ por discrepancia, y resumen final por industria. Si no
hay Excel de resultados, lo explica y pide correr primero `ejecutar.py`.

# Control de calidad (antes de dar algo por terminado)

- Correr `python3 exportar_csv.py` con Enter (TODAS) y confirmar 0 errores y 0 avisos.
- Abrir `maqueta/` de una industria: dieciocho archivos (seis de cadenas de valor y doce de
  Censos), cada uno con el título de su gráfica en el Word y las mismas cifras que esa
  gráfica; los seis de cadenas de valor con "(SCIAN código - nombre)" al final del título y
  Demandas con su columna de unidad (o el aviso de "sin clave"); ningún "%" en los valores;
  números sin ceros de relleno.
- Abrir dos o tres CSV de `hojas_excel/`: bloques separados por fila vacía con título y
  encabezados repetidos; ninguna fila "Mapa:", "Nota:" ni columna "Destacado".
- `origen_csv.txt` debe listar todos los CSV con su Excel, hoja y lector.
- Si el EQUIPO EXCEL cambia nombres de hojas finales, rótulos de las filas Total o campos
  solo-Word, actualizar las listas de `exportar_csv.py` y este prompt (anotar en la
  Bitácora). Si el EQUIPO WORD cambia un lector o un título de gráfica en `reporte_mip.py`,
  `maqueta/` cambia solo: comprobar que siga siendo lo que la tutora espera.

# Pendientes por decidir en equipo (15 y 16 oct 2026)

- **CSV-1 (tutora).** Revisar `resultados/Cerveza/CSV/maqueta/` contra sus seis archivos:
  ¿sirve así para quien arma la maqueta? Diferencias conocidas: Top 10 (9.4), cinco
  conceptos en VAB y comparativo, fila Resto en nacional/importado, rótulo "Consumo privado
  y de gobierno" (W7), sección 4 nueva, UTF-8 con BOM en lugar de Latin-1.
- **CSV-2 (tutora y EQUIPO EXCEL).** `ImpactosCerv.csv` y "03 impactos calzado" (actividades
  impactadas por sector). Origen identificado el 16 oct 2026: el total es el número de
  proveedores con compra positiva en la matriz Total (ver la comparación de Calzado); su
  reparto por sector no se reproduce. Falta que la tutora diga su regla de sectores y que
  el equipo decida si la etapa 1 produce una hoja "Impactos" (PLAN_EQUIPO.md 9.40); el
  exportador no la calcula.
- **CSV-3 (tutora y EQUIPO EXCEL).** Rótulos de las filas Total: la tutora escribe "Total"
  en clientes y en nacional/importado; el Excel dice "DI - Demanda intermedia ajustada" y
  "Total ajustado (sin comercio)" (9.5). El exportador no renombra: si se quiere "Total",
  se cambia en el Excel y el Word y los CSV lo toman.
- **CSV-4 (EQUIPO EXCEL, tarea propuesta E13).** RESUELTO el 19 oct 2026: hoja
  `Importancia_clases` en el Excel 01 (motor, E13) y `ImportanciaClases_<Ind>.csv` en
  `maqueta/` (ver arriba). Texto original: El "Prompt específico para Hoja 3" pide la
  tabla "Importancia de las clases que componen la industria" (Clase | Unidades económicas
  | Producción bruta | Personal ocupado, en porcentaje de la rama). No existe en ningún
  Excel: sus cifras son la participación de cada clase en el total de la hoja
  `Rama_y_clases_detectadas` del indicador 01 (3813 / 9123 = 41.8 % de UE; 51092.2 /
  68786.0 = 74.3 % de producción bruta; 74736 / 117425 = 63.6 % de personal ocupado, iguales
  al ejemplo de la tutora). El exportador no la calcula: hace falta una hoja final nueva en
  el Excel 01 (o un Excel 13) con su origen en el prompt 05; en cuanto exista, entra a
  `hojas_excel/` y se decide si va a `maqueta/`.
- **CSV-5 (EQUIPO EXCEL).** `ejecutar.py` arma `PAQUETE_<Industria>_*.zip` con todo lo que
  hay en la carpeta de la industria; una carpeta `CSV/` de una corrida anterior entraría al
  ZIP con cifras viejas. Opciones: borrar `CSV/` al empezar la industria, o llamar a
  `exportar_csv.py` al final para que los CSV entren actualizados.
- **CSV-6 (archivos compartidos, W5).** Agregar el paso a `LEEME.txt`, `README.md`,
  `empaquetar.py` y al manual.
- **CSV-7 (tutora).** RESUELTO el 15 oct 2026 (decisión de Lázaro): los doce indicadores
  de Censos van también a `maqueta/`, con lo que dibuja cada gráfica del Word. Queda por
  confirmar con la tutora que el recorte (primer bloque = agregado; 05, 09 y 12 completos)
  es lo que necesita quien arma la maqueta.
- **CSV-8 (hecho el 16 oct 2026, acuerdo Lázaro–Alejandro).** Clave SCIAN de la industria
  en los títulos y en Demandas, desde las filas "Código rector", "Nombre rector" y "Nivel
  rector" de Validacion. Queda por decidir qué clave llevan las industrias con varias
  unidades y sin rector (automotriz, chocolate, juguetes, química, textil): hoy van sin
  clave y con aviso. Opciones: documentar un rector en el catálogo cuando exista en la MIP,
  o aceptar que esas industrias se identifiquen solo por el nombre editorial.
- **CSV-9 (tutora y responsable).** Tablas por clase en `maqueta/` (un CSV más por tabla,
  con un bloque por unidad SCIAN y la clave de cada una en el título), como los archivos
  "clase" de la tutora. Depende de si la maqueta lleva una parte por unidad (decisión 3 del
  3 oct 2026, "páginas por unidad", pendiente con la responsable). Sin cálculo: los bloques
  ya existen en el Excel y en `hojas_excel/`.
- **CSV-10 (responsable, ligado a W9).** Demanda intermedia y final: la tutora usa el bloque
  A de Demandas; desde el 23 oct 2026 el programa también usa el bloque A (revisión de
  Alejandro, PLAN 9.47), así que `Demandas_<Ind>.csv` reproduce las cifras de la tutora
  (Calzado 16.4 / 83.6). Antes el programa usaba el bloque B (16.5 / 83.5); con ese cambio
  el CSV y el Word dicen lo mismo que ella.

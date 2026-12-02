# PLAN_EQUIPO.md — Equipo MIP 2018

Fecha: 8 de septiembre de 2026. Estado: CONTRATO CONFIRMADO el 28 de septiembre de 2026
por Alejandro (EQUIPO EXCEL: los pasos de Excel) y Lázaro (EQUIPO WORD: el Word). Las
tareas vigentes de cada quien están en la sección 6.1.
Este archivo es el acuerdo de trabajo. Si usas una IA (Claude, ChatGPT, Copilot…),
pégale este archivo completo al inicio de la sesión y dile a qué equipo perteneces.

## 1. Objetivo

Que el reporte Word de cada industria quede como la maqueta de la responsable del
proyecto: `prompts/referencias/ModeloMaqueta_2.docx` (ejemplo: industria de la cerveza).
La maqueta es un capítulo narrativo estilo publicación INEGI: encabezados, párrafos de
análisis, una gráfica o tabla por bloque, notas al pie y una fuente bajo cada gráfica.

El flujo del programa no cambia:

    Paso 1  python3 ejecutar.py    ->  Excel MIP por industria      (EQUIPO EXCEL)
    Paso 2  python3 reporte_mip.py ->  Word por industria           (EQUIPO WORD)

El Word NO calcula nada: solo lee el Excel MIP y da formato. Por eso el punto de
encuentro entre los dos equipos es el Excel MIP (sección 5, "Contrato de datos").
Confirmado el 28 sep 2026: ninguna suma, resta, ranking ni comparación entre celdas en
el Word. Toda cifra, y todo resultado de comparar cifras, lo escribe la etapa 1 en el
Excel; el Word solo lo lee, lo redondea a un decimal para mostrarlo y elige la
redacción según lo que lee.

## 2. Equipos y regla de oro

| Equipo       | Personas                     | Responsable de                                  |
|--------------|------------------------------|-------------------------------------------------|
| EQUIPO EXCEL | Alejandro + su IA             | Todo lo que sea Excel: cálculos, hojas, gráficas |
| EQUIPO WORD  | Lázaro + Claude              | Todo lo que sea Word: estructura, textos, armado |

Regla de oro: cada equipo edita SOLO sus archivos (sección 3). Si necesita algo del
otro lado, lo pide anotándolo en la sección 9 (Pendientes) o en la 10 (Bitácora),
no lo hace por su cuenta.

## 3. Reparto de archivos

| Archivo / carpeta                                             | Dueño        |
|---------------------------------------------------------------|--------------|
| `ejecutar.py`, `motores/` (los tres módulos)                   | EQUIPO EXCEL |
| `datos/`, `prompts/01_Motor_MIP_por_Industria.md`, `prompts/02_Graficas_Excel.md` | EQUIPO EXCEL |
| `herramientas/verificar_bases.py` (comprueba por huella, los primeros 12 caracteres del SHA-256, que las bases de `datos/` sean las acordadas; se corre a mano, `ejecutar.py` no lo usa) | EQUIPO EXCEL (lo creó Alejandro el 15 nov 2026, #121; acuerdo con Lázaro del 24 nov 2026). Quien cambie una base de `datos/` actualiza aquí su huella |
| `reporte_mip.py` y la carpeta `word/` (sus módulos internos: `lectores`, `formato`, `censos`, `clases`, `inicio`, `series`; en la raíz como `word_*.py` del 22 oct al 1 nov 2026) | EQUIPO WORD  |
| `prompts/03_Reporte_Word.md`                                   | EQUIPO WORD  |
| `prompts/04_Auditoria.md`                                      | COMPARTIDO: la parte Excel el EQUIPO EXCEL, la sección 7.2 el EQUIPO WORD |
| `LEEME.txt`, `README.md`, `requirements.txt`, `empaquetar.py`  | COMPARTIDOS: se editan al final y avisando |
| `consola.py` (mensajes de terminal de los dos pasos; solo presentación) | COMPARTIDO: lo creó el EQUIPO WORD el 12 oct 2026 (W10); cada equipo conecta su programa; cambios al módulo avisando |
| `exportar_csv.py` y `prompts/06_Exportacion_CSV.md` (CSV de las tablas de los Excel, pedido de la tutora del 15 oct 2026) | EQUIPO WORD lo creó y lo mantiene; solo LEE los Excel de los dos equipos. Si el EQUIPO EXCEL cambia nombres de hojas finales o campos solo-Word, se avisa aquí para actualizar sus listas |
| `revisar_variables_ce.py` (antes `armar_variables_ce.py`, que armaba la base; desde el 12 nov 2026 REVISA la base limpia que genera el EQUIPO EXCEL con `generar_base_limpia.py`; sección 6.4, 9.52 m) | EQUIPO WORD lo creó y lo mantiene | Solo lee: la base limpia, el libro del EQUIPO EXCEL (hoja `Plantilla_<código>`) y, del motor de Censos, `C`, `STRATA`, `fila_encabezados`, `validar_estructura` y `norm`; del catálogo, `obtener`. Si el EQUIPO EXCEL cambia esos nombres, avisa |
| `motores/graficas_series.py`, gráficas `s01_pib_trimestral.png` y `s02_participacion.png` (VF pp. 4 y 6; acuerdo del 3 nov 2026) | Las escribe el EQUIPO WORD en ese archivo del EQUIPO EXCEL, con revisión de Alejandro en el PR; mientras el PR esté abierto, el EQUIPO EXCEL no edita el archivo sin avisar. El resto del archivo sigue siendo del EQUIPO EXCEL |
| `motores/generar_indicadores_SELECTOR.py`, oraciones por unidad de Censos (E20; acuerdo del 3 nov 2026) | Las escribe el EQUIPO WORD en ese archivo del EQUIPO EXCEL, con las reglas de la industria y el formato "<rótulo> (<código>)" (5.6) y con revisión de Alejandro en el PR; mismas condiciones que la fila anterior (como E11 y E13) |
| `series_inegi.py`, `motores/series_inegi.py`, `motores/series_scnm.py`, `motores/graficas_series.py`, `datos/series/` y `prompts/07_Series_INEGI.md` (paso 1b, series del INEGI por IQY; 6.3) | EQUIPO EXCEL. El borrador del prompt 07 lo escribe el EQUIPO WORD |
| `motores/series_mensuales.py` (familia EMIM, INPC e INPP; 6.3) | Lo escribe el EQUIPO WORD en un archivo del EQUIPO EXCEL, con acuerdo previo y revisión de Alejandro en el PR (como E11, E13 y E14) |
| `motores/series_pib.py` (S1 y S2, PIB trimestral; reparto del 2 nov 2026, 6.3) | Igual que `series_mensuales.py`: lo escribe el EQUIPO WORD con acuerdo de Alejandro y su revisión en el PR |
| `PLAN_EQUIPO.md` (este archivo)                                | COMPARTIDO: cualquiera lo edita, siempre anotando en la Bitácora |
| `CLAUDE.md` (reglas para la IA de cada equipo)                  | COMPARTIDO: se edita avisando |
| `prompts/referencias/`                                             | Referencia de la responsable. No se modifica. |

Regla de la raíz (acordada el 1 nov 2026 a petición de Lázaro, pensando en la entrega al personal
del INEGI): en la raíz viven solo los programas que se ejecutan (`ejecutar.py`, `ejecutar_series.py`,
`reporte_mip.py`, `exportar_csv.py`, `empaquetar.py`) y la consola compartida. Todo módulo interno va
en `motores/` (EQUIPO EXCEL) o `word/` (EQUIPO WORD); las pruebas en `pruebas/`; lo que no es del
programa (maquetas, notas, archivos de la tutora) en `documentos/` o `prompts/referencias/`. Nada
suelto en la raíz, ni temporalmente, salvo los archivos "en sucio" que se acomodan el mismo día.

## 4. Ramas y forma de trabajo en git

- `main`: solo recibe cambios por Pull Request. Nadie hace commit directo a `main`.
- EQUIPO EXCEL trabaja en la rama `excel-maqueta` (ya existe `Modificar-gráficos` en
  el remoto y puede usarse esa, aún no tiene commits).
- EQUIPO WORD trabaja en la rama `word-maqueta`.
- Antes de abrir el PR, cada equipo trae `main` a su rama y corre su paso completo
  (paso 1 o paso 2) con TODAS las industrias para comprobar que nada se rompió.
- Los archivos COMPARTIDOS (LEEME, README) se tocan en un PR aparte al final, uno a
  la vez, para no generar conflictos.
- Nota sobre `.gitignore`: hoy ignora `*.xlsx`, `*.zip`, `resultados/` y los Word
  generados. El `Componentes_VBP_Cerv.xlsx` de la maqueta NO se sube al repo por esa
  regla; si se quiere versionar, hay que agregar una excepción (pendiente 9.1).

## 5. Contrato de datos (lo que el Word lee del Excel MIP)

### 5.1 Hojas de datos que NO deben cambiar de forma

El Word localiza los datos por estos anclajes. El EQUIPO EXCEL puede cambiar formato
visual (colores, anchos, negritas) y las Chartsheets sin límite, pero si mueve
alguno de estos anclajes el Word deja de leer y hay que anotarlo en la Bitácora.

| Hoja       | Anclaje que usa el Word                                                                                                   |
|------------|---------------------------------------------------------------------------------------------------------------------------|
| `InsTot`   | Columna B: fila "Total" y fila que empieza con "Resto de las actividades". Entre ellas, col A = código SCIAN, col B = concepto, col C = %. Título del bloque dos filas arriba de "Total" en col A. Se usa el ÚLTIMO bloque de la hoja. NUEVO (28 sep 2026, decisión del equipo: el Word no calcula): en la fila que sigue a "Resto de las actividades" de cada bloque, col A vacía, col B = "Principales proveedores (suma de los cuatro primeros)" y col C = el % que concentran los cuatro primeros proveedores del Top (todos, si hay menos de cuatro), con un decimal. Es la cifra "El X% … proviene de" de la sección 2 del Word. La calcula la etapa 1 (el EQUIPO EXCEL decide si suma los % redondeados o calcula desde absolutos, y lo anota en Validacion). Mientras no exista, el Word escribe la oración sin cifra y marca [PENDIENTE]. |
| `Origen`   | Columna B: fila que empieza con "Total ajustado". Después van, como máximo, los 10 proveedores principales ordenados por magnitud absoluta de col C `Total` (misma regla del ranking vigente) y una fila final de resto. En los proveedores: col A = código SCIAN, col B = concepto, col C = total, col D = "Nacional %", col E = "Importada %", col F = "Destacado". Fila de resto: col A vacía, col B = "Resto de las actividades", col C = suma de los valores absolutos `Total` de todos los proveedores que quedan fuera del Top 10, col D = porcentaje nacional calculado después de sumar sus valores domésticos absolutos, col E = porcentaje importado calculado después de sumar sus valores importados absolutos y col F vacía. Si el desglose nacional/importado del resto no puede calcularse completo, D y E quedan vacías y se emite aviso; nunca se sustituye un dato faltante por 0. El Word usa el ÚLTIMO bloque y lee desde "Total ajustado" hasta la primera fila vacía. |
| `Demandas` | Títulos de bloque en col A que contengan "Con FBKF ... utilización" y "Composición simplificada". La fila siguiente son encabezados con los textos exactos "Demanda intermedia", "Demanda final", "Consumo privado y de gobierno", "Exportaciones" (desde el 4 oct 2026, tarea E10; antes "Consumo Privado", que el Word sigue aceptando por W7). Se toma la ÚLTIMA fila con texto en col A del bloque (el agregado de industria). |
| `Clientes` | Columna A: fila que empieza con "DI - Demanda intermedia" y fila "Resto de las actividades". Entre ellas: col A = "código - denominación", col B = %. Último bloque de la hoja. |
| `VAB`      | Títulos en col A "A. ... absolutos" y "B. ... porcentajes"; debajo, filas "Insumos", "VAB", "VBP". Se toma la última columna numérica de cada fila. |

### 5.2 Hoja NUEVA `Comparativos` (la produce EQUIPO EXCEL, la lee EQUIPO WORD)

La maqueta tiene dos gráficas que hoy no existen en ningún Excel del programa:
el comparativo de origen de insumos y el comparativo de componentes del VBP, ambos
contra cuatro agregados de la economía. El archivo `prompts/referencias/Componentes_VBP_Cerv.xlsx`
es el ejemplo del segundo bloque. Propuesta de hoja, dentro de cada
`MIP_<industria>_Resultados.xlsx`:

    A1  Comparativos — Insumos por origen y componentes del VBP (industria vs agregados)

    A3  A. Origen de los insumos (porcentaje de los insumos totales)
    A4  Concepto                     | B4 Insumos nacionales | C4 Insumos importados
    A5  Industrias manufactureras    | 51.3                  | 48.7
    A6  Economía nacional            | 61.8                  | 38.2
    A7  <nombre de la industria>     | 67.2                  | 32.8
    A8  Servicios                    | 77.4                  | 22.6
    A9  Comercios                    | 74.2                  | 25.8

    A11 B. Componentes del valor de la producción (porcentaje del VBP)
    A12 Concepto                     | B12 Insumos totales   | C12 Valor agregado bruto
    A13 Industrias manufactureras    | 69.7                  | 30.3
    A14 Economía nacional            | 45.1                  | 54.9
    A15 <nombre de la industria>     | 44.8                  | 55.2
    A16 Servicios                    | 28.1                  | 71.9
    A17 Comercios                    | 21.6                  | 78.4

Reglas:
- Los valores de ejemplo son los de la maqueta de cerveza; sirven para probar.
- Porcentajes con un decimal; cada fila suma 100.0. Orden de filas fijo.
- `<nombre de la industria>` = con una sola unidad SCIAN, el mismo texto que usa el último
  bloque de `InsTot` ("Elaboración de cerveza"); con dos o más, "Industria" y el nombre de
  la carpeta limpio como en la prosa del Word ("Industria Textil Confecc"). Regla del 1 oct
  2026 (9.22 j), detalle en el prompt 02.
- Si un agregado no se puede calcular, la celda se deja VACÍA, nunca 0.
- Qué sectores SCIAN forman "Industrias manufactureras", "Servicios", "Comercios" y
  "Economía nacional" lo decide y documenta EQUIPO EXCEL en la hoja `Validacion`.
- Mientras la hoja no exista, el Word omite esas dos páginas con un aviso. Nadie se
  bloquea.

### 5.3 Gráficas: cómo llegan del Excel al Word

Acuerdo: el ASPECTO de todas las gráficas y tablas es del EQUIPO EXCEL (en la maqueta,
proveedores, origen y clientes son tablas pegadas desde Excel; el resto son gráficas
de Excel). Un gráfico que vive dentro del Excel no pasa solo al Word: alguien tiene
que convertirlo en imagen. Propuesta:

- EQUIPO EXCEL deja, junto a cada `MIP_<industria>_Resultados.xlsx`, una carpeta
  `graficas/` con archivos PNG de nombre fijo:

  | Archivo                            | Contenido (bloque de la maqueta)                                |
  |------------------------------------|-----------------------------------------------------------------|
  | `proveedores.png`                  | Tabla Clase SCIAN / Concepto / % (Total + Top 10 + Resto)        |
  | `origen.png`                       | Barras divergentes Nacional / Importada: Total ajustado + Top 10 + Resto |
  | `origen_comparativo.png`           | Barras apiladas horizontales, 5 agregados (hoja Comparativos A)  |
  | `vbp_insumos.png`                  | Columnas "Insumos totales", 5 agregados (hoja Comparativos B)    |
  | `vbp_vab.png`                      | Columnas "Valor agregado bruto", 5 agregados (hoja Comparativos B)|
  | `demanda_intermedia_final.png`     | Pastel DI vs DF                                                  |
  | `demanda_final_componentes.png`    | Pastel Consumo privado y de gobierno vs Exportaciones            |
  | `clientes.png`                     | Tabla Clase SCIAN / Actividad / % (Total + Top N + Resto)        |

- Requisitos de las imágenes: PNG, fondo blanco, 200 ppp o más, SIN título ni fuente
  dentro de la imagen (el Word pone el título, la línea "Porcentaje" y la fuente).
- Cómo se exportan (Excel por automatización, captura, matplotlib u otro) lo decide
  EQUIPO EXCEL.
- Regla en el Word: si el PNG existe, se inserta tal cual; si no existe, el Word usa
  provisionalmente su dibujo actual (matplotlib) y lo marca con una nota "gráfica
  provisional". Así el EQUIPO WORD puede probar todo el documento desde hoy.
- Decisión (8 sep 2026): se trabaja solo con esta opción, PNG exportados por el
  EQUIPO EXCEL. Es lo mismo que hace la responsable a mano en su maqueta: gráficas y
  tablas de Excel pegadas como imagen en el Word. El dibujo provisional del Word es
  solo una red de seguridad mientras falta un PNG, no una alternativa.
- PNG temporales (20 oct 2026, acuerdo Lázaro–Alejandro por petición de la tutora): las
  carpetas `graficas/` del MIP y de `Indicadores_CE/` las deja el paso 1 como hasta ahora,
  el PAQUETE no las incluye y el paso 2 (`reporte_mip.py`) las borra al guardar el Word con
  todas sus gráficas. Si al correr el paso 2 no existen, el Word las redibuja llamando a las
  mismas funciones de `motores/` (`graficas_png.exportar_graficas`,
  `comparativos.png_origen_comparativo`, `graficas_ce.generar_graficas_ce`), que leen el
  Excel y no calculan: PNG idénticos byte por byte (huella SHA-256 en consola). Compromiso
  del EQUIPO EXCEL: esas tres funciones conservan su firma (libro o archivos, carpeta) y
  si cambia una gráfica se avisa, porque el Word las llama. Detalle en el prompt 03.

### 5.4 Campos nuevos para que el Word no calcule (confirmado el 28 sep 2026)

Los escribe el EQUIPO EXCEL en cada bloque de su hoja (el Word lee el último). Rótulos
EXACTOS, porque el Word los busca por texto. Ningún rótulo nuevo puede empezar con
"Total" ni con "Resto": los lectores de `graficas_png.py` y del Word reconocen así las
filas Total y Resto del bloque, y las pisarían; un decimal; celda vacía si no se puede
calcular, nunca 0 inventado.

| Hoja | Dónde | Rótulo (col de texto) → valor | Lo usa el Word en |
|---|---|---|---|
| InsTot | Fila que sigue a "Resto de las actividades" | col B "Principales proveedores (suma de los cuatro primeros)" → col C % (todos, si hay menos de cuatro) | Sección 2, "El X% … proviene de" |
| InsTot | Fila siguiente | col B "Mapa: resto desde el séptimo" → col C: 100 menos los seis primeros | Mapa, fila Resto de proveedores |
| InsTot | Fila siguiente | col B "Mapa: total" → col C: seis primeros + resto del mapa | Mapa, línea Total de proveedores |
| Clientes | Filas que siguen a "Resto de las actividades" | col A "Mapa: resto desde el séptimo" y "Mapa: total" → col B | Mapa, bloque Clientes |
| Demandas | Bloque D, columna nueva a la derecha | encabezado "Total" → Consumo privado y de gobierno + Exportaciones | Mapa, línea Total de demanda final |
| Comparativos | Bloques A y B, columna D nueva | encabezado "Comparación con la industria" → "mayor", "menor" o "igual" en cada fila de agregado: si la industria es mayor, menor o igual que ese agregado (A: Insumos nacionales; B: Valor agregado bruto) | Secciones 4 y 5, oraciones "mayor a … y menor a …" |
| Origen | Columna F "Destacado" | "Sí" en cada actividad del Top 10 de la tabla (filas con código; no el Total ajustado ni el Resto) cuya col D, Nacional %, vale 100.0 tal como está escrita (un decimal), en cada bloque; sin máximo; ninguna si ninguna vale 100.0. Regla de la maqueta de la matriz de la tutora (24 nov 2026, 9.61 c) | Sección 3, «Destacan por ser 100% insumos nacionales: …», en el orden de la tabla; si no hay ninguna, [PENDIENTE] (D-2) |

Regla de redacción que se queda en el Word porque no produce cifras: "en su totalidad"
cuando un componente del bloque D vale 0.0.

Mientras un campo no exista, el Word no lo sustituye con un cálculo propio: escribe la
oración sin esa cifra o sin esa comparación, marca [PENDIENTE] y lo avisa en consola.

### 5.5 Catálogo de industrias y nombre editorial (E8; contrato de implementación)
La fuente versionada de los metadatos de industria será `motores/catalogo_industrias.py`,
mantenida por el EQUIPO EXCEL. No sustituye las bases de `datos/` ni las modifica. E8
solo declara metadatos; el cambio de cálculo para usar el código rector corresponde a E7.

Cada industria tendrá una clave canónica y estos campos:
- `nombre_editorial`: texto exacto que debe usar el Word (incluye artículo y preposición).
- `codigos`: códigos SCIAN asociados. Cuando un código participa en la jerarquía MIP de
  la industria puede llevar rol `rector` o `desglose`: `rector` significa que representa
  a la industria en la MIP cuando E7 lo active; `desglose` identifica las unidades
  subordinadas y no sustituye al rector mediante suma. Si no hay un rector documentado,
  el catálogo conserva el código sin inventarle un rol. Los códigos fuente 312144
  (Tequila) y 312145 (Mezcal) tampoco reciben por inferencia uno de esos roles.
- `codigo_mip`: opcional, solo para una correspondencia MIP aprobada distinta del código
  de la fuente. Para Tequila y Mezcal se registra `312142` (SCIAN 2018), según la decisión
  del 3 oct; E8 no activa por sí solo esa sustitución en los cálculos. Aclaración del
  22 oct 2026: la correspondencia NO está activada. La MIP de Tequila y Mezcal queda
  PENDIENTE por criterio de la responsable (README, "Decisiones"; `CLASES_SIN_MIP` de
  `ejecutar.py`): se entregan los Censos y no se calcula una MIP con un código sustituto
  hasta que exista la MIP con SCIAN 2023 o se apruebe la equivalencia en
  `EQUIVALENCIAS_MIP`.
- `aliases`: nombres alternativos de entrada solo cuando los flujos reales no coinciden
  con la clave canónica. Hoy: `textilconfecc` → `textil_y_confeccion` y
  `chocolate` → `chocolate_y_confiteria`.

Contrato Excel → Word: en la hoja `Validacion`, sección "1. Qué se corrió", la etapa 1
escribe en columna A el rótulo exacto `Nombre editorial` y en columna B el
`nombre_editorial` del catálogo. Si falta la industria o ese campo, la celda queda vacía y
la etapa 1 emite un AVISO; no se inventa ni se reconstruye el nombre. El EQUIPO WORD lo
lee en W6 y no mantiene una segunda tabla ni decide el nombre por su cuenta.

Clave SCIAN de la industria (16 oct 2026, acuerdo Lázaro–Alejandro a partir de los doce CSV
de Calzado de la tutora, que encabezan cada tabla con "3162 - Fabricación de calzado"): en
la misma sección 1 de `Validacion`, tres filas con rótulo EXACTO en columna A y el valor en
columna B: `Código rector` ("3162"), `Nombre rector` ("Fabricación de calzado", el nombre
que publica la MIP para ese código) y `Nivel rector` ("Rama", "Clase", "Subsector" o
"Sector"). Las escribe `unidad_clave` de `motores/mip_por_industria.py`: el código rector
del catálogo (E7) o, con una sola unidad SCIAN, esa unidad (es la que representa a la
industria en la MIP y la que se grafica). Con dos o más unidades y sin rector, las tres
celdas quedan vacías y la sección 4 lleva un AVISO; no se elige una por cuenta del programa.
El EQUIPO WORD las lee con `rector_desde_validacion` (`reporte_mip.py`): el Word pone una
línea "Clave SCIAN 2018 de la industria: …" bajo el encabezado del capítulo y los CSV de
`maqueta/` la llevan en el título de las seis tablas de cadenas de valor y como etiqueta de
fila en Demandas (prompts 03 y 06). Si faltan, van sin clave y lo avisan en consola.

### 5.6 Hojas `Oraciones` e `Importancia_clases` del Excel 01 de Censos (E11 y E13, 19 oct 2026)

Las escribe `motores/generar_indicadores_SELECTOR.py` (sección 5b) en
`01_Estratos_<Ind>_COMPLETO_Formateado.xlsx`, como hojas de VALORES fuera de las hojas finales:
no cambian ninguna hoja que lean las gráficas, `verificar_ce` ni el Word.

- `Oraciones` (la lee el Word, no se exporta a CSV): fila de encabezados con los textos
  EXACTOS `Sección del Word`, `Rótulo`, `Valor`, `Regla`, `Origen (indicador, hoja)`; solo el
  agregado (bloque 1). Nueve rótulos exactos (y cinco más de 'Clase que destaca', abajo): "Estratos que concentran producción y
  personal", "Tendencia uso de tecnología por tamaño", "Tecnología más utilizada",
  "Tecnología más utilizada, porcentaje", "Estratos con más ventas por internet", "Tendencia
  financiamiento por tamaño", "Fuentes principales de financiamiento", "Estratos con menor
  participación de mujeres que de hombres", "Tendencia discapacidad por tamaño". Listas de
  estratos o fuentes separadas por "; " con los rótulos de estrato del 01; tendencias:
  "creciente", "decreciente", "creciente con excepción de <estrato>", "sin tendencia"; y los
  textos "ninguno", "ninguna", "todos". Celda vacía = no se pudo decidir (nunca un valor
  inventado); el Word deja [PENDIENTE]. Reglas y umbrales: prompt 05, "Oraciones
  comparativas"; constantes `UMBRAL_CONCENTRACION` y `N_FUENTES` del motor. La oración de
  ventas por internet no tiene constante desde el 22 oct 2026 (C7a): compara cada estrato
  con el promedio simple de los estratos con dato.
  Con dos o más unidades, cinco rótulos exactos más, para la página 3 del Word,
  "Importancia de las clases" (C-A1, pedido P-18 del prompt 03; los lee `word_inicio.py`):
  "Clase que destaca" (la unidad con artículo, nivel, código y nombre: "la clase 316211
  Fabricación de calzado con corte de piel y cuero", "la rama 3361 …", "el subsector 315
  …"), "Clase que destaca, criterio" ("los tres porcentajes" o "producción bruta") y
  "Clase que destaca, unidades económicas", "Clase que destaca, producción bruta" y "Clase
  que destaca, personal ocupado" (los tres % de esa unidad, como números, un decimal).
  Regla: la unidad que sola tiene el % más alto en unidades económicas, personal ocupado y
  producción bruta, con criterio "los tres porcentajes" (la oración de la maqueta VF de
  Calzado, p. 3); si ninguna gana en las tres, RESPALDO: la de mayor producción bruta, con
  criterio "producción bruta", porque mide el peso económico de cada unidad y las unidades
  económicas solo cuentan establecimientos. El respaldo es provisional: la tutora decide
  si se queda o si en ese caso los cinco valores quedan vacíos (opción A). Empates, con las
  cifras a un decimal: uno en el primer lugar de cualquier medida impide "los tres
  porcentajes"; en producción bruta desempata el mayor personal ocupado y luego el orden
  de la tabla. Si a una unidad le falta una cifra, los cinco valores quedan vacíos.
  Origen: hoja `Importancia_clases` (cada unidad sobre el total del bloque 1, las mismas
  cifras de un decimal), función `_clase_que_destaca` del motor. El Word escribe "por los
  porcentajes más altos" si el criterio empieza con "los tres" y "por su producción
  bruta" en otro caso; sin el nombre o sin los tres %, deja [PENDIENTE].
  Propuesta por unidad (PR #89 del EQUIPO EXCEL, 2 nov 2026; formato adoptado por el EQUIPO
  WORD el mismo día): con dos o más unidades, DEBAJO de la nota de la hoja, cuatro rótulos por
  unidad con su código entre paréntesis para no pisar los de la industria: "Unidad (<código>)"
  ("la clase 316214 Fabricación de calzado de hule"), "Tamaños que concentran (<código>)"
  ("medianas; grandes"), "Concentra también el personal ocupado (<código>)" ("sí" o "no")
  y "Tamaños sin unidades económicas (<código>)" ("grandes" o "ninguno"). Los lee
  `word/censos.py` para las oraciones por unidad de la maqueta VF p. 47 y los títulos de las
  gráficas `ce01_tamano_<código>.png` de las pp. 48 y 49 (prompt 05, "Sección 1 por clase").
  La regla (60 % acumulado de producción bruta; personal si esos tamaños reúnen 50 %) es
  hipótesis por confirmar con la tutora (9.43). Desde el 3 nov 2026 (E20), también los ocho
  rótulos comparativos de la industria por unidad, con el mismo formato: "Tendencia uso de
  tecnología por tamaño (<código>)", "Tecnología más utilizada (<código>)", "Tecnología más
  utilizada, porcentaje (<código>)", "Estratos con más ventas por internet (<código>)",
  "Tendencia financiamiento por tamaño (<código>)", "Fuentes principales de financiamiento
  (<código>)", "Estratos con menor participación de mujeres que de hombres (<código>)" y
  "Tendencia discapacidad por tamaño (<código>)". Mismas reglas y valores posibles que los de la
  industria, sobre el bloque de la unidad y sin sus estratos con 0 unidades económicas absolutas
  (`_filas_comparativas_unidad`, `_estratos_con_unidades`); los lee `word/censos.py`.
- `Importancia_clases` (la exporta `exportar_csv.py`; el Word no la usa): solo si hay más de
  una unidad. Fila 1 título general ("Importancia de las clases/ramas/subsectores que componen
  la industria"), fila 2 denominación del agregado, fila 3 encabezados `Clase` (o `Rama`,
  `Subsector`, `Unidad`), `Denominación`, `Unidades económicas`, `Producción bruta`, `Personal
  ocupado`; una fila por unidad, código SCIAN como texto; nota al pie con la base. Cifra =
  absoluto de la unidad / absoluto del "Total de la actividad" del bloque 1 × 100, un decimal.

### 5.7 Excel de series `Series_<Industria>_Resultados.xlsx` (PROPUESTA del EQUIPO WORD para la familia mensual, 30 oct 2026; la confirma el EQUIPO EXCEL, 9.46)

Lo que `motores/series_mensuales.py` entrega al escritor del Excel (EQUIPO EXCEL) y lo que el
Word leerá después. Sigue la "Especificación del Excel de series" del prompt 07; aquí se fijan
los rótulos de la parte mensual y, desde el 2 nov 2026, los del PIB trimestral (S1 y S2,
`motores/series_pib.py`, reparto de 6.3). Las hojas S3, S7 y S8 las propone el EQUIPO EXCEL
en el mismo formato.

- PIB trimestral (2 nov 2026): `S1_PIB_trimestral` = `Periodo`, `Marca`, la serie de la
  industria a precios de 2018 (`3162 - Fabricación de calzado`) y `Unidad`, desde el primer
  trimestre con dato (1993/01). `S2_PIB_manufacturas` = `Periodo`, `Marca`, `31-33 -
  Industrias manufactureras` y la industria, las dos a precios corrientes, la columna derivada
  `Participación de <código> en 31-33 (%)` (cuatro decimales, para la gráfica) y `Unidad`. A
  los totales del Banco ("Total sector 31-33") se les pone el nombre SCIAN del tramo anterior
  de la ruta. Rótulos de `Oraciones`: "Periodo PIB", "Variación anual PIB, último trimestre",
  "Unidad PIB" (la unidad tal como la publica el INEGI) para la página 4; "Periodo
  participación" y "Participación en manufacturas, último trimestre" (un decimal, desde los
  valores publicados) para la página 6. Sin serie de la industria (9.42, 9.49) o sin
  manufacturas (9.49), la hoja lleva su motivo en la primera celda y los rótulos van vacíos.

- Hojas: `S4_EMIM_volumen`, `S5_EMIM_personal`, `S6_EMIM_remuneraciones`, `S9_INPC`,
  `S10_INPP`. Columnas: `Periodo` ("2026/08", como lo publica el INEGI), `Marca` ("p1",
  "r1" o vacía), una columna por serie con encabezado `<código> - <nombre>` o el nombre tal
  como lo publica el INEGI cuando no hay código ("Índice general", "INPP con Petróleo y con
  Servicios", "38 Calzado") y, al final, `Unidad`. Orden de las series: manufacturas (31-33) o
  índice general, industria, clases en el orden del catálogo. Una hoja sin datos lleva solo
  su motivo en la primera celda (S6 mientras la tutora no dé la fórmula de la página 91).
- Hoja `Oraciones` (columnas `Sección del Word`, `Rótulo`, `Valor`, `Regla`, `Origen`):
  rótulos exactos de la familia mensual, una fila por cifra del texto automático:
  "Periodo EMIM"; "Variación anual volumen EMIM, manufacturas / industria / clase <código>";
  "Variación anual personal EMIM, manufacturas / industria / clase <código>"; "Variación
  anual remuneraciones EMIM, industria / clase <código>" (vacíos por ahora); "Periodo INPC",
  "Variación anual INPC general", "Índice INPC general, último mes", "Variación anual INPC
  genérico", "Índice INPC genérico, último mes", "Nombre del genérico" (con varias
  agrupaciones, textil, las siguientes llevan el nombre al final del rótulo); "Periodo INPP",
  "Base INPP" (la unidad de la serie, "Base Julio 2025=100"), "Variación anual INPP, general
  / industria / clase <código>", "Índice INPP general, último mes", "Índice INPP industria",
  "Índice INPP clase <código>"; y "Periodo precios" (igual a los dos anteriores cuando INPC e
  INPP cierran el mismo mes; vacío con motivo si no). Los periodos van en texto ("agosto de
  2026"). `Valor` vacío = no se pudo calcular; `Origen` dice por qué (sin dato en el
  periodo, industria sin rector 9.42, campo `inpc` ausente 9.48 j, fórmula de la página 91
  pendiente). `Valor` = "No se publica" (texto, desde el 2 nov 2026, B1) = la fuente no
  publica la serie de ese código; es el único caso en que el Word escribe la nota "no se
  publica(n) en <fuente>", y un vacío lleva [PENDIENTE] con el motivo. El escritor del Excel
  deja ese texto tal cual en la celda. Reglas: variación anual = (último periodo / mismo periodo del año
  anterior − 1) × 100, un decimal, mitad hacia arriba; índice = valor publicado, un decimal;
  siempre el último periodo aunque traiga marca (tutora, 23 oct); si falta el dato en ese
  periodo no se corre el periodo hacia atrás.
- Hoja `Validacion`, una fila por hoja: archivo (IQY o libro XLSX), dirección consultada o
  libro y hoja, estado ("actualizada", "con copia anterior", "leída del tabulado", "sin
  datos"), fecha y hora de la descarga, copia CSV usada, fecha de los datos, observaciones,
  primer y último periodo con su marca, unidad y base, códigos pedidos, recibidos y no
  publicados, notas y fuente del INEGI; más la lista de avisos. Es el origen de cada cifra
  (sección 11).
- Lo que el módulo devuelve en Python (para el escritor): `hojas` {nombre: {"tabla" con la
  forma del núcleo (encabezados, series, filas), "fuente", "motivo"}}, `oraciones`,
  `validacion`, `avisos` y `archivos_faltantes` (patrones para `consola.tarjeta_insumo`).

## 6. Tareas de cada equipo

EQUIPO EXCEL
1. Chartsheets y tablas con el aspecto de la maqueta.
2. Cálculo de los agregados y hoja `Comparativos` (5.2).
3. Exportación de las imágenes `graficas/` (5.3) o decisión de la alternativa.
4. No mover los anclajes de 5.1.
5. Entregar un Excel de prueba de Cerveza con todo lo anterior para que el Word se
   pruebe contra la maqueta real.

EQUIPO WORD
1. Reescribir la estructura del documento como la maqueta: sin portada, encabezados
   de sección, párrafos justificados, notas al pie, márgenes 0.5", título centrado con
   "Porcentaje" en renglón aparte y fuente "Fuente: INEGI. Elaborado con base en la
   Matriz de Insumo-Producto, 2018." bajo cada gráfica. Mismo orden de bloques que la
   maqueta.
2. Textos: plantillas llenadas con datos y oraciones comparativas calculadas;
   todo adaptativo, sin archivos por industria (sección 7).
3. Lector de la hoja `Comparativos` con omisión y aviso si no existe.
4. Inserción de los PNG de `graficas/` con el respaldo provisional.
5. Mapa de encadenamientos dibujado por el Word (sección 8; hecho el 15 sep 2026).
6. Prueba con las 10 industrias que ya tienen Excel MIP; comparación contra la
   maqueta de cerveza.
7. Actualizar LEEME/README al final (PR aparte).

EQUIPO WORD, después de que el EQUIPO EXCEL entregue Comparativos y graficas/
(en una rama corta, p. ej. `word-integracion`, y a main por PR):
1. Traer su entrega y correr `python3 reporte_mip.py` con TODAS las industrias. La
   consola dice qué gráfica sigue provisional y qué página sigue pendiente.
2. Revisar las advertencias de Comparativos (cinco conceptos, filas que sumen 100,
   nombre de la industria igual al de InsTot). Si la hoja se desvía del layout de
   5.2, acordar quién ajusta.
3. Ajustar los anchos de imagen a las proporciones reales de los PNG y confirmar
   que cada sección sigue cabiendo en una página.
4. Comprobar que desaparecen todas las notas "gráfica provisional" y los
   [PENDIENTE]; decidir con la responsable si el dibujo provisional se conserva
   como red de seguridad o se retira del código.
5. Cerrar con la responsable los pendientes 9.6, 9.8, 9.14 y los P-6 y P-9 del
   prompt 03 (marcadores, nota metodológica y nombre del archivo). P-10 (mapa)
   quedó resuelto el 15 sep 2026.
6. Actualizar el manual (9.11) y el LEEME con el flujo completo.
7. Regenerar los Word de cerveza y de una industria agregada (p. ej. calzado),
   compararlos contra la maqueta y entregarlos a la responsable para visto bueno.

### 6.1 Tareas acordadas el 28 sep 2026 (contrato confirmado)

Alejandro (EQUIPO EXCEL, los pasos de Excel: `ejecutar.py`, `motores/`, prompts 01 y 02)
en una rama corta `alejandro/...`, a main por PR:
- E1. HECHO el 29 sep 2026 en la rama `alejandro/e1-campos-5-4` (cinco commits, pendiente de
  PR): los siete campos de la 5.4 existen con sus rótulos exactos; detalle en la bitácora.
  Escribir los campos de la sección 5.4 en InsTot, Clientes, Demandas, Comparativos y
  Origen, y anotarlos en los prompts 01 y 02.
- E2. Origen de los datos en su etapa (sección 11 y pendiente 9.22): en la hoja
  Validacion, la unidad (millones de pesos a precios básicos, 2018), de qué filas y
  columnas de la MIP sale cada hoja y las cifras del agregado; en el código y el prompt
  01, la razón económica de cada decisión (comercio, matriz Doméstica, VBP = Insumos +
  VAB, agregado sin consolidar), confirmando o corrigiendo la propuesta de la 11.3.
- E3. HECHO el 2 oct 2026 en la rama `alejandro/censos-e3-e4`: Censos documenta en
  `generar_indicadores_SELECTOR.py` la columna, encabezado, unidad, significado y
  denominador de los 12 indicadores; se atendieron los puntos (n) a (s) de 9.22,
  incluida la aclaración de que el 05 mide informalidad solo en micro de hasta 5 personas.
- E4. HECHO por el EQUIPO EXCEL el 2 oct 2026 en la rama `alejandro/censos-e3-e4` para
  9.25 (a)-(e): se fijaron las hojas finales de los 12 Excel CE como valores, se
  normalizaron estratos, `Nivel` marca el agregado en 09, los denominadores cero quedan
  vacíos en hojas finales y se generan los 12 PNG en `Indicadores_CE/graficas/` solo
  después de una verificación CE sin errores. 9.25 (f) quedó como tarea E11 (decisión del 3 oct 2026).
- E5. (2 oct 2026: revisada `correccion-e2` (PR #30) después de fusionada, sin observaciones;
  9.10 resuelto. Siguen pendientes 9.18 / `limpieza-flujo-mip`, 9.2, 9.4, 9.5 y 9.12.)
  Revisar los cambios del EQUIPO WORD en `ejecutar.py` (9.18 y `limpieza-flujo-mip`),
  dar el visto bueno a `graficas_png.py` (9.2) y resolver 9.4, 9.5, 9.10 y 9.12.
- E6. Correr `python3 ejecutar.py` (opción 3) con todas las industrias antes de cada PR.

Lázaro (EQUIPO WORD, el Word: `reporte_mip.py`, prompts 03 y 05, sección 7.2 del 04)
en ramas cortas `word-...`, a main por PR:
- W1. HECHO en `trazabilidad-datos`: origen de cada cifra en el prompt 03 y en el código,
  ficha de los 12 indicadores CE en el prompt 05, consola con el Excel y las hojas
  leídas, "consumo privado" sin "hogares", y la sección 2 leyendo su cifra del Excel.
- W2. HECHO el 1 oct 2026 en la rama `word-sin-calculos` (detalle en la bitácora).
  Cuando llegue E1 (rama `word-sin-calculos`): leer los campos de la 5.4 y retirar
  del Word los cálculos que quedan (Resto y Total del mapa, comparaciones de las
  secciones 4 y 5, selección de destacados de la sección 3), sin sustituirlos por nada
  propio. Correr las 15 industrias y comprobar que no queda ningún [PENDIENTE].
- W3. Llevar a la responsable las preguntas de 9.17 (incluida la 10, textos de 9.23) y a
  la tutora las decisiones C-1 a C-5 y C-8 del prompt 05.
- W4. (29 sep: PROGRAMADO en la rama `word-censos-capitulo`, función `capitulo_censos` de `reporte_mip.py`, según el prompt 05 v0.5; las cifras que lee son idénticas a las del Excel en las seis industrias. Falta: los doce PNG de E4 (9.25) y la decisión C-9 para las ocho oraciones comparativas; siguen abiertos C-6, C-7 y C-10.) Con el capítulo de Censos aprobado y E4 entregado: pasar el prompt 05 a contrato y
  programar el Word de Censos con el mismo principio, solo lectura.
- W5. Al final, en un PR aparte de archivos compartidos: LEEME, README y manual (9.11).

Orden: E1 → W2. Mientras tanto, la sección 2 de los Word lleva [PENDIENTE] y el resto del
documento conserva su comportamiento actual. Nadie edita archivos del otro equipo; lo que
se necesite del otro lado se pide en la sección 9.

### 6.2 Tareas de la revisión del programa de la tutora (decisiones del 3 oct 2026)

Origen: `documentos/Revision_programa_tutora_2026-10-01.md`, sección 8. Antes de programar,
el EQUIPO EXCEL escribe en la sección 5 el contrato de cada campo nuevo (hoja, rótulo
exacto, columna), igual que en la 5.4; el Word no lo lee hasta que esté escrito.

Alejandro (EQUIPO EXCEL):
- E7. IMPLEMENTADO Y PROBADO el 5 oct 2026 en `alejandro/e7-codigo-rector`. Usa el código
  propio de la industria cuando existe en la MIP y deja las clases como desglose. Hay 7
  industrias comprobadas y documentadas: Calzado, Cemento, Hule, Farmacéutica,
  Restaurantes, Mensajería y Construcción. Cualquier rector adicional queda por confirmar.
  La comparación antes/después se conserva como evidencia técnica; no bloquea la integración
  mientras el cambio cumpla el objetivo y pase las verificaciones del proyecto.
- E8. Catálogo de industrias versionado (decisiones 1, 4 y 8; propuesta en la sección 8 de
  la revisión): códigos, código rector y rol `rector`/`desglose` cuando esa jerarquía esté
  documentada, nombre editorial por industria y la clase 312142 para Tequila y Mezcal
  (registrada como `codigo_mip`, sin activar: la MIP de esas dos industrias sigue pendiente,
  ver 5.5).
  La etapa 1 escribe el nombre editorial en Validacion.
- E9. IMPLEMENTADO el 4 oct 2026 en la rama `alejandro/e9-origen-top10-resto`: Origen con Top 10 + fila "Resto" con su nacional e importado (decisión 2). Queda pendiente documentar la decisión del rótulo de la fila Total para poder cerrar 9.5; la adaptación del Word corresponde a W6.
- E10. HECHO el 4 oct 2026 por Alejandro (commit 60b646f, rama `alejandro/e10-consumo-gobierno`,
  en main): `ROTULO_CONSUMO` en `graficas_png.py` y Demandas, gráficas y PNG dicen "Consumo
  privado y de gobierno"; cierra 9.22 (e). (Anotado el 19 oct 2026; el plan no lo registraba.)
  Rótulo "Consumo privado y de gobierno" en Demandas, sus gráficas y sus PNG (decisión
  7). Coordinar el día con Lázaro: el Word busca hoy el encabezado "Consumo Privado".
- E11. HECHO el 19 oct 2026 por Lázaro en `motores/generar_indicadores_SELECTOR.py` (archivo
  del EQUIPO EXCEL), con acuerdo de Alejandro en la reunión de ese día, rama
  `censos-oraciones-importancia`: hoja `Oraciones` en el Excel 01 con nueve campos (uno por
  oración, la sección 3 lleva nombre y porcentaje), su regla y su origen en cada fila
  (contrato en 5.6; criterios en el prompt 05, "Oraciones comparativas"). Los criterios los
  acordaron Lázaro y Alejandro; FALTA que los revise la tutora (9.43).
  Censos (decisión 5, C-9): un campo por cada una de las 8 oraciones comparativas, con
  reglas y umbrales que se acuerden con la responsable antes de programar.
- E13. HECHO el 19 oct 2026 (misma rama y mismo acuerdo que E11): hoja `Importancia_clases`
  en el Excel 01 (participación de cada unidad en UE, producción bruta y personal del
  total de la industria, con los absolutos de `Rama_y_clases_detectadas`); resuelve 9.37 y
  CSV-4; `exportar_csv.py` la saca como `ImportanciaClases_<Ind>.csv` (prompt 06 v0.5).

Lázaro (EQUIPO WORD):
- W6. Leer lo que entreguen E7, E8 y E9: nombre editorial desde Validacion en lugar del
  nombre adaptativo (9.8), tabla de Origen con Resto y, si cambia el último bloque, el
  título de las tablas. PARTE E8 HECHA el 5 oct 2026 (rama `w6-nombre-editorial`): el Word
  lee "Nombre editorial" de Validacion; el adaptativo queda solo como respaldo con aviso.
  Faltan las partes que dependen de E7 y E9.
- W7. HECHO el 3 oct 2026 (directo a main). Consumo (decisión 7): aceptar el encabezado nuevo antes de que llegue E10, para que
  nada se rompa el día del cambio, y escribir "consumo privado y de gobierno" en las
  secciones 6 y 7 y en el mapa.
- W8. HECHO el 19 oct 2026 (rama `censos-oraciones-importancia`): `reporte_mip.py` lee la hoja
  `Oraciones` (`oraciones_ce`) y escribe las ocho oraciones con las plantillas de la maqueta
  (prompt 05 v0.6); sin hoja o sin valor deja [PENDIENTE] con el motivo. Comprobado con las
  seis industrias: 8 de 8 en todas, ningún [PENDIENTE] de C-9.
  Leer los campos de E11 y retirar los 8 [PENDIENTE] del capítulo de Censos.
- W9. Llevar a la responsable la decisión 6 (demanda final con FBKF relevante) y la 3
  (páginas por unidad SCIAN), y preparar con Alejandro lo que se le ofrece a la tutora
  (decisión 10). Dato nuevo para la decisión 6 (16 oct 2026): los CSV de Calzado de la
  tutora toman la demanda intermedia y final del bloque A de Demandas (sin FBKF ni
  VarExist: 16.4 / 83.6); el Word y los CSV del programa usan el bloque B (16.5 / 83.5).

Consola legible (acuerdo Lázaro–Alejandro, 12 oct 2026; sin dependencias nuevas):
- W10. HECHO el 12 oct 2026 (rama `consola-legible`): módulo compartido `consola.py` (portada
  por paso, barra de avance por industria, ✔ ⚠ ✖, resumen final; colores solo en terminal,
  ASCII si la consola no escribe los símbolos) y `reporte_mip.py` conectado a él. Además,
  si se corre el paso 2 sin Excel MIP (caso de la tutora), un recuadro explica la causa y
  ofrece correr `ejecutar.py` (opción 3, todas) ahí mismo; aviso si los Excel son más viejos
  que `datos/`. Prompt 03 v2.6; `empaquetar.py` incluye `consola.py`; LEEME y CLAUDE.md al día.
- E12. HECHO el 12 oct 2026 por Lázaro en `ejecutar.py` (archivo del EQUIPO EXCEL), con
  acuerdo previo con Alejandro y por indicación del dueño del repo; Alejandro lo revisa en
  el PR #39. Solo presentación: portada "PASO 1 de 2", menús con `consola.pregunta`, barra de
  avance e "Industria i de n" (las integradas cuentan en el total: se leen los bloques de
  todas las hojas antes de calcular), ✔/⚠/✖/▸ en lugar de los prefijos `[CE OK]`, `[MIP]`,
  `[ZIP]`, `[ATENCIÓN]`, errores que detienen en recuadro rojo, y `consola.resumen` al final
  con el mismo contenido del RESUMEN anterior (estado CE y estado MIP por industria) más un
  veredicto en una línea. `_Tee` escribe `registro.txt` sin códigos de color
  (`consola.sin_codigos`). Los mensajes de `motores/` (`[CE VERIF]`, `[CE PNG]`, "cargando
  matrices") no se tocaron: salen tal cual bajo la barra de su industria; si Alejandro quiere
  pasarlos a `consola.py`, es suyo.

- E14. HECHO el 16 oct 2026 por Lázaro en `motores/mip_por_industria.py` (archivo del
  EQUIPO EXCEL), con acuerdo previo de Alejandro, rama `word-csv-clave-scian`: función
  `unidad_clave` y filas "Código rector", "Nombre rector" y "Nivel rector" en Validacion
  (contrato en 5.5), con AVISO cuando la industria tiene varias unidades y ningún rector.
  No cambia ningún cálculo ni ninguna hoja de datos. Alejandro lo revisa en el PR.
- W12. HECHO el 16 oct 2026, misma rama: `reporte_mip.py` lee la clave
  (`rector_desde_validacion`) y la escribe bajo el encabezado del capítulo (prompt 03, P-11);
  `exportar_csv.py` la pone en los títulos de las seis tablas de cadenas de valor de
  `maqueta/` y como columna de unidad en Demandas (prompt 06 v0.4). Los doce CSV de Calzado
  de la tutora quedan en `prompts/referencias/csv_tutora_2026-10-16/` sin tocar.

Sin tarea por ahora: punto 9 (Censos en un solo Excel); sugerencia de no hacerlo en esta
ronda, en la sección 8 de la revisión, por confirmar.

### 6.3 Series del INEGI y maqueta final de Calzado (acuerdo Lázaro–Alejandro, 22 oct 2026)

Origen: `documentos/Maqueta_Calzado_y_plan_2026-10-22.md` (y .docx), a partir de la
maqueta final `prompts/referencias/MaquetaCalzado26_VF.pdf` (97 páginas, 19 oct 2026) y de los
dos enlaces de la tutora: `sinegi.page.link/4mTj` → programa PIB trimestral base 2018;
`sinegi.page.link/6GNA` → Banco de Indicadores, tema 600917 = "Cuentas nacionales ›
Producto interno bruto trimestral, base 2018 › Valores a precios de 2018". Ahí están el
inventario completo de la maqueta (sección 2), las series S1 a S13 (sección 7), la
arquitectura (8), el reparto (9 y 9.1) y los principios de reproducibilidad (10).

Decisiones tomadas:
- Un tercer programa, `series_inegi.py` (paso 1b), con `motores/series_inegi.py` (núcleo),
  `motores/series_scnm.py`, `motores/series_mensuales.py` y `motores/graficas_series.py`.
  `ejecutar.py` no cambia. Escribe `resultados/<Industria>/Series/Series_<Industria>_Resultados.xlsx`
  (una hoja por serie con columnas Periodo, Valor, Unidad; hojas Oraciones y Validacion) y
  `Series/graficas/*.png`. El Word lo lee como tercer insumo y omite con aviso si falta.
- Acceso a los datos por IQY, sin token (sugerencia de la tutora): los IQY viven en
  `datos/series/<industria>/`, uno por consulta; el programa lee la dirección del IQY, pide
  la tabla con `urllib`, guarda un CSV con fecha y calcula desde esa copia; sin internet
  usa la última copia y lo avisa. Nada de claves ni direcciones escritas en el código.
  La API con token queda solo como reserva documentada.
- La etapa 1 (series) calcula todo lo derivado (variación anual del último periodo,
  participación industria / manufacturas, ranking de las 86 ramas, deflactación a pesos de
  2018) y escribe la regla en Oraciones y el origen en Validacion (IQY, fecha de descarga,
  último periodo, unidad). El Word no calcula.
- Reparto por fuente para que los dos aprendan las dos: Alejandro, núcleo + familia SCNM
  (S1 PIB trimestral, S2 participación, S3 ranking, S7 puestos, S8 remuneraciones
  anuales); Lázaro, familia mensual (S4 volumen EMIM, S5 personal EMIM, S6 remuneraciones
  EMIM, S9 INPC, S10 INPP) en `motores/series_mensuales.py`, archivo del EQUIPO EXCEL,
  con acuerdo previo y revisión de Alejandro en el PR (como E11, E13 y E14). La
  deflactación se escribe una sola vez en la familia mensual y S8 la reutiliza. Auditoría
  cruzada con el prompt 04: cada uno comprueba las series del otro desde el CSV.
- El orden de capítulos del Word pasa al de la maqueta (Producción antes de Cadenas de
  valor); todo se repite por clase (decisión 3 del 3 oct, ya no opcional).
- La maqueta de Calzado cierra: 9.4 (clientes Top 10, como el programa), 9.5 (origen Top
  15 sin Resto), 9.36 (comparativo de tres filas), decisión 6 de W9 (bloque A de Demandas).
  Pendientes de anotar en cada prompt cuando se programen.
- Lo que se conserva del diseño del programa (delegación de la tutora del 21 oct, bitácora
  del 22 oct). Del Excel, decisión del EQUIPO EXCEL: rótulo "Total ajustado (sin comercio)"
  en Origen (9.5); rótulo "Total" en InsTot (la VF dice "Total de insumos"); barras y paleta
  de los PNG (9.2, P-5); nombre editorial del catálogo (E8); rótulo "Consumo privado y de
  gobierno" (E10; el consumo de gobierno vale 0 en todas las unidades de las seis
  industrias, así que la cifra es la misma). Del Word, propuesta del EQUIPO EXCEL; decide el
  EQUIPO WORD (P-12): conservar la terna de destacados de la sección 3, la oración "El X% …
  cuatro" de la sección 2 y la sección 4 (comparativo de origen). Las páginas por clase
  (W-D) ya cumplen la estructura de la maqueta; P-14 (PNG o tablas por clase) sigue sin
  decidir. El comparativo del VBP (9.36, tres filas en la VF y cinco en el programa) sigue
  en revisión entre los equipos.
- DECISIÓN DEL 29 OCT 2026 (Lázaro y Alejandro, reunión): VÍA HÍBRIDA de importación de
  series, por fuente. (a) IQY automático, sin token, en todo lo que lo ofrece: Banco de
  Indicadores (S1, S2, S3, S7, S8, INPC e INPP generales) y herramienta de índices de
  precios (INPC por genérico, INPP por rama y clase; formato distinto, fijado en
  `pruebas/lector_precios_iqy.py`). (b) XLSX manual del tabulado interactivo de la EMIM
  (S4, S5, S6): una descarga al mes, con el periodo completo (índices desde 2007, absolutos
  desde 2018), un solo archivo para todas las industrias; no se acumula porque el INEGI
  revisa meses anteriores; lo lee `motores/lector_emim_xlsx.py`. (c) XLS o CSV del SAIC para
  Censos por entidad e históricos, una vez por censo. (d) Descartado: API, token y cualquier
  registro. Regla de escala: descargar por fuente con todas las ramas y clases manufactureras
  en archivos comunes (`datos/series/comunes/`) y recortar por industria con el catálogo
  (`motores/catalogo_industrias.py`); agregar una industria es una fila en el catálogo.
  Sin cerrarse a futuro: la descarga automática del XLSX de la EMIM (imitar la petición del
  navegador) se puede probar aparte en `pruebas/` y, si resulta estable varios meses, se
  incorpora; nunca en el flujo hasta entonces. Esta decisión sustituye el "uno por consulta"
  y el `datos/series/<industria>/` de la decisión de IQY de arriba para las series comunes;
  los IQY de Calzado se rehacen como comunes. Detalle y comparación de las cuatro opciones:
  `documentos/Exploracion_fuentes_series_2026-10-28.md`, secciones 4 a 6.
- DECISIÓN DEL 30 OCT 2026 (Lázaro y Alejandro, reunión): el GENÉRICO DEL INPC DE CADA
  INDUSTRIA vive en el catálogo `motores/catalogo_industrias.py` (opción 1 de las tres
  discutidas; descartadas: diccionario en `series_mensuales.py`, para que ese módulo se dedique
  a calcular, y hoja aparte en `datos/series/claves_series.xlsx`, para no tener dos catálogos).
  Razón: una industria se describe en un solo lugar (nombre editorial, códigos SCIAN y ahora
  su índice de precios), `obtener(clave)` ya lo usan las tres etapas y el Word escribe el
  rótulo "Nombre del genérico" sin código nuevo. Contrato del campo, para que lo implemente
  el EQUIPO EXCEL: en cada entrada, `"inpc": {"nombre": "<texto tal como lo escribe el INEGI
  en la herramienta de índices de precios>", "tipo": "agrupación" | "genérico"}`, o
  `"inpc": None` cuando el consumidor no compra lo que la industria produce (cemento,
  construcción, autotransporte, mensajería, mezcal): entonces la página 92 va con el INPC
  general y una nota, nunca se inventa. Solo el nombre, no la clave: la clave viaja en el IQY
  común del INPC (`datos/series/comunes/S9_inpc_*.iqy`) y el lector empareja por el nombre
  que devuelve el INEGI (regla de no claves en el código). Si una industria necesita más de
  una agrupación (textil: 29 a 37), el campo acepta una lista y cada una va en su renglón; no
  se promedian índices (sería un cálculo sin ponderador). Tabla propuesta por industria:
  sección 8 de `documentos/Exploracion_fuentes_series_2026-10-28.md`; la valida la tutora
  (prompt 03, P-21). Pasos: Alejandro agrega el campo a las 18 entradas y Lázaro vuelve a
  bajar el IQY común del INPC con esas series (hoy solo trae las de Calzado) y lo lee desde
  `series_mensuales.py`.
- REPARTO DEL 2 NOV 2026 (propuesta de Lázaro, aceptada por Alejandro): para descargar al
  EQUIPO EXCEL, Lázaro toma S1 y S2 (PIB trimestral, páginas 4 y 6) en
  `motores/series_pib.py`, mismo molde y mismas condiciones que `series_mensuales.py` (archivo
  del EQUIPO EXCEL, revisión de Alejandro en el PR); archivo aparte para no chocar con
  `series_scnm.py`, que queda para S3, S7 y S8. Alejandro sigue con S3, S7, S8, el escritor del
  Excel de series, `graficas_series.py` y `series_inegi.py` raíz. Si en una semana (9 nov) las
  gráficas y el escritor no avanzan, se reabre la válvula de abajo (Lázaro toma
  `graficas_series.py` con acuerdo previo) y se le ofrece también el escritor.

Tareas (peso: S uno o dos días, M una semana, L dos o más). Mismo orden para los dos:

Alejandro (EQUIPO EXCEL):
- S-A (M). HECHO el 25 oct 2026 (rama `alejandro/s-a-iqy-catalogo`): IQY de S3 y de
  S7-S8 en `datos/series/calzado/` y catálogo `datos/series/claves_series.xlsx` (134
  claves, nombres devueltos por el Banco con `pruebas/nombres_por_clave.py`); hallazgos en
  el prompt 07 v0.3. Texto original: IQY de Calzado desde el Banco (uno por consulta) y
  catálogo `datos/series/claves_series.xlsx` con la lista de la sección 7 del documento.
- S-B (L). Núcleo `motores/series_inegi.py` + `series_inegi.py` probado con S1; después
  `motores/series_scnm.py` con S2, S3, S7 y S8. Desde el 2 nov 2026 S1 y S2 son de Lázaro
  (W-I); a `series_scnm.py` le quedan S3, S7 y S8.
- S-C (M). `motores/graficas_series.py` para las diez series, aspecto de la maqueta.
- C-A (M). Por clase en la etapa 1: campos de 5.4 en cada bloque, gráfica del VAB con
  rama y clases, rótulo "Resto de las clases", oraciones por clase (VAB clase contra
  industria); `Oraciones` e `Importancia_clases` por clase con las variantes nuevas (9.43).
  Pedidos del 22 oct 2026 (W-F, prompt 03 P-18): PNG `ce13_importancia_clases.png` en
  `Indicadores_CE/graficas/` (barras agrupadas de la maqueta, p. 3) y fila "Clase que
  destaca" en la hoja Oraciones (clase de mayor participación con sus tres porcentajes).
- C-B (L). Bases nuevas de Censos cuando la tutora las entregue: entidades, históricos
  2004-2024, totales por sector, DENUE.
- S-E (S). LEEME: cómo regenerar los IQY si el INEGI cambia la dirección.

Lázaro (EQUIPO WORD):
- W-A (M). HECHO el 22 oct 2026 (rama `word-modulos-prompt-07`): `prompts/07_Series_INEGI.md`
  v0.1 BORRADOR (series S1 a S10, cálculos derivados con su razón económica, propuesta de
  contrato 5.7, PNG, lectura del IQY, pendientes S-1 a S-7; Alejandro lo corrige como dueño
  de la etapa 1) y `reporte_mip.py` partido en `word_lectores.py`, `word_formato.py` y
  `word_censos.py` solo moviendo bloques: los seis Word y los 226 CSV salieron idénticos
  (comparación parte por parte del docx y byte a byte de los CSV). `empaquetar.py`, README,
  CLAUDE.md y prompts 03 y 05 actualizados. Texto original: `prompts/07_Series_INEGI.md`
  borrador a partir del documento (Alejandro lo corrige como dueño de la etapa 1); partir
  `reporte_mip.py` en módulos por capítulo sin cambiar el resultado.
- W-B (L). HECHA la primera parte el 30 oct 2026 (rama `word-series-mensuales`, PR por
  revisar por Alejandro): `motores/series_mensuales.py` recorta los archivos comunes a una
  industria del catálogo y devuelve, con la forma del núcleo, las hojas S4 (volumen EMIM), S5
  (personal EMIM), S9 (INPC general y genérico del campo `inpc`) y S10 (INPP general, industria
  y clases, base leída de la unidad), las filas de `Oraciones` con los rótulos del prompt 03
  v2.11 y las de `Validacion`; `deflactar` (mensual y anual, regla D-6) escrita una vez para
  que `series_scnm.py` la reutilice. S6 (página 91) queda sin datos con el motivo hasta que la
  tutora dé la fórmula. Reproduce la maqueta en feb 2026: INPC general 4.0 % y 144.3, "38
  Calzado" 1.7 %, INPP 3162 3.0 % y 126.0, 316211 3.3 % y 126.3, 316219 0.3 % y 123.1; la
  variación EMIM calculada coincide con la que publica el tabulado (3162: 1.9 % ago 2026, 0.1 %
  dic 2025, −14.9 % jun 2024). Probado en las 17 industrias sin internet (`--solo-copias`).
  `motores/lector_precios_iqy.py` (antes en `pruebas/`) es su lector del INPC y el INPP.
  Contrato propuesto en 5.7. Pruebas: `pruebas/test_series_mensuales.py` (22 casos) y
  `pruebas/prueba_series_mensuales.py`. Texto original: `motores/series_mensuales.py` (S4, S5,
  S6, S9, S10) con la deflactación, con acuerdo y revisión de Alejandro.
- W-C (L). Capítulo Producción y tarjetas en el Word; `exportar_csv.py` con las tablas
  nuevas (prompt 06).
- W-D (L). CADENAS DE VALOR HECHO el 22 oct 2026 (rama `word-clases-cadenas`, módulo
  `word_clases.py`): páginas por clase en proveedores, origen y clientes y oraciones por clase
  en demandas y demanda final, según los patrones de la maqueta de Calzado (prompt 03,
  "Páginas y oraciones por clase", P-12 a P-15). Cerveza sale idéntica; en las demás se
  conservan todos los párrafos anteriores. CENSOS POR CLASE, PARTE DE LECTURA HECHA el 23 oct 2026 (rama
  `word-censos-clases-lectura`): oraciones por clase en las secciones 5, 8 y 12 del prompt 05
  (ingresos por internet, informales, informales por sexo), leídas de los bloques por clase
  de los Excel 08, 05 y 12. FALTAN las oraciones comparativas por clase (campos por clase en
  `Oraciones`, E20) y las galerías de gráficas por clase (PNG por clase, pedir en E20).
  2026-11-02: E20 AVANZA del lado del EQUIPO EXCEL (PR #89 a #91 en `main`): PNG por unidad de
  tamaño, tecnología, ventas e ingresos por internet, financiamiento, sexo por estrato y
  discapacidad, y tablas por unidad de tipos de tecnología y fuentes de financiamiento; y la
  propuesta por unidad de la sección 1 en `Oraciones` ("<rótulo> (<código>)", 5.6). SECCIÓN 1
  POR CLASE HECHA en el Word (rama `word-censos-tamano-clases`, VF pp. 47 a 49), y también las
  galerías por unidad de las secciones 2 a 7, 10 y 11 (VF pp. 50 a 88; prompt 05, "Secciones
  por clase"). 2026-11-03: E20 HECHA, fase 1 (rama `word-e20-oraciones-unidad`; acuerdo del 3
  nov: la escribe el EQUIPO WORD con revisión del EQUIPO EXCEL): oraciones comparativas por unidad
  de las secciones 2, 3, 4, 6, 7, 10 y 11, con las reglas de la industria; contra la VF de
  Calzado, 29 de 31 iguales. FALTA la fase 2: las variantes de la VF por clase ("sobresale el
  estrato…", "excepto en el de…"), como hipótesis para la tutora.
  Texto original: Word por clase en cadenas de valor y Censos, con los bloques que ya existen
  en los Excel (puede empezar sin esperar nada).
- W-E (M). HECHA la parte mensual el 1 nov 2026 (rama `word-series-paginas`): `word_series.py`
  escribe las páginas 76 (personal EMIM), 91 (remuneraciones EMIM: [PENDIENTE] con el motivo
  mientras no haya fórmula), 92 y 93 (INPC) y 94 y 95 (INPP) leyendo la hoja `Oraciones` del
  Excel de series por rótulo (5.7) y los nombres de clase de los encabezados de cada hoja; las
  clases no publicadas van en nota al pie; sin PNG en `Series/graficas/` la gráfica queda
  [PENDIENTE]. También la página 5 (volumen EMIM) en el bloque de producción (W-C). Faltan las
  páginas 75 y 90 (S7, S8) y 4, 6 y 7 (S1 a S3): cuando el EQUIPO EXCEL entregue sus hojas.
  2026-11-02: páginas 4 y 6 HECHAS con S1 y S2 (W-I). 2026-11-03: páginas 7, 75 y 90
  PROGRAMADAS en el Word (rama `word-series-scnm-paginas`) con los rótulos del prompt 03; salen
  en cuanto el Excel de series traiga S3, S7 y S8 (EQUIPO EXCEL, `motores/series_scnm.py`, con
  sus PNG `s03_ranking.png`, `s07_puestos.png` y `s08_remuneraciones_anuales.png`); mientras,
  [PENDIENTE] con el motivo.
  Probado con el Excel provisional de `pruebas/escribir_excel_series_provisional.py` en las seis industrias con resultados;
  sin Excel de series los seis Word salen idénticos. Texto original: Secciones de S5 a S10
  (páginas 75, 76, 90 a 95 de la maqueta).
- W-F (M). PÁGINAS 2, 3 y 97 HECHAS el 22 oct 2026 (rama `word-inicio-clasificadores`,
  módulo `word_inicio.py`; prompt 03, "Páginas de apertura y cierre", P-16 a P-18). Pedidos a
  la etapa 1 en C-A: PNG `ce13_importancia_clases.png` y fila "Clase que destaca" en
  Oraciones; en el catálogo (E22 del documento del 22 oct): organismo de la delimitación y
  descripción SCIAN por clase. FALTA el capítulo de estados y las páginas históricas (cuando
  llegue C-B). Texto original: Delimitación, importancia de las clases (hoja
  `Importancia_clases`) y clasificadores; capítulo de estados y páginas históricas cuando
  llegue C-B.
- W-G (M). Auditoría de los capítulos nuevos (prompt 04); LEEME, README, manual (9.11) y
  `empaquetar.py` con el paso 1b y `datos/series/`.
- W-H (L). HECHA la primera parte el 30 oct 2026 (rama `word-tarjeta-insumos`): tarjeta de
  instrucciones para la base que falta. `datos/series/comunes/INSTRUCCIONES.md` describe cada
  archivo común (qué es, herramienta del INEGI, pasos de descarga, cada cuánto, qué hace el
  programa con él) en secciones con el renglón `Archivo: <patrón>`; `consola.tarjeta_insumo`
  localiza la sección por el nombre del archivo y la muestra en recuadro; sin sección, pide
  agregarla, no inventa pasos. Las rutas y nombres del INEGI viven en ese texto, no en código.
  Enganchada en `pruebas/recorte_por_catalogo.py`. PEDIDO al EQUIPO EXCEL: que `series_inegi.py`
  la llame cuando falte un IQY o un XLSX de `datos/series/comunes/` (una línea, ya probada).
  Siguientes piezas de la misma idea, por acordar: tablero de insumos al arrancar (semáforo por
  industria y fuente; el ámbar "copia vieja" necesita `fecha_datos` del núcleo) y aviso "¿qué
  cambió?" (periodo de la copia contra el que publica hoy el INEGI). Descartado por ahora por
  decisión de Lázaro (30 oct): doble clic (`Iniciar.command`/`.bat`) y buzón de entrada.
- W-I (S). HECHA el 2 nov 2026 (rama `word-series-pib`, reparto de esta fecha): S1 y S2 en
  `motores/series_pib.py` (recorta los IQY comunes del PIB trimestral con el código de la
  industria de `series_mensuales.codigos_industria`; hojas, `Oraciones` y `Validacion` con la
  forma de 5.7; `pruebas/test_series_pib.py`, 14 casos) y páginas 4 y 6 del Word en
  `word/series.py`. IQY común nuevo `S2_pib_trimestral_corrientes_*.iqy` (las 117 series a
  precios corrientes, claves +736, comprobadas una por una) con copia del 2 nov: la
  participación de la página 6 va a precios corrientes porque así reproduce la maqueta (D-5,
  9.45). Calzado: PIB 2T 2026 −1.8 % (4T 2025 −6.2 %; la maqueta dice −6.0 %, revisión del
  INEGI ya anotada en el prompt 07) y participación 0.3 %, igual que la maqueta. Cemento,
  Farmacéutica, Hule, Construcción, Restaurantes y Mensajería tienen PIB; las demás quedan con
  [PENDIENTE] y su motivo (9.42 y 9.49).

Válvula: si S-B se atrasa, Lázaro toma `graficas_series.py` con acuerdo previo y
Alejandro revisa el PR. Contrato de las hojas nuevas: se escribe en una sección 5.7 antes
de que el Word las lea. Falta un IQY real de la tutora para fijar el formato de la
dirección y de la tabla; hasta entonces el formato de lectura es provisional.

### 6.4 Industria gráfica, rama 3231 (pedido de la tutora y acuerdo Lázaro–Alejandro, 5 nov 2026)

PRIORIDAD: la maqueta final queda en pausa (lo abierto sigue abierto, sin trabajo nuevo) y el
equipo se centra en la industria gráfica, SCIAN 3231 "Impresión e industrias conexas" y sus
tres clases (la 17.ª industria: eran 15 y llegaron dos solicitudes más). La tutora prepara su
presentación en unas dos semanas y quiere avances conforme salgan.

Lo que pidió la tutora (reunión del 5 nov 2026):
- Solo Excel, sin gráficas ni maquetas (las gráficas las hace ella). Cada Excel con una hoja de
  cálculos con fórmulas (absolutos y porcentajes) y otra con los datos finales en porcentajes:
  así son ya los 12 Excel de Censos (hojas `Calc` y final).
- La parte de la matriz ya la tiene; falta Censos Económicos. La rama 3231 no viene en ninguno
  de los dos archivos de "variables requeridas" (no se había solicitado).
- Fuente: tabulados de los Censos Económicos 2024 que la tutora descargó a la carpeta
  compartida (Fuentes > Censos Económicos > Censos Económicos 2024, versión "correctos"; 98
  archivos, etiquetados por tema: financiamiento, personal ocupado, discapacidad, compras,
  formal/informal y por clase). El más grande trae el país por entidad y por sector a clase,
  pero SIN separar por tamaño de establecimiento.
- Variables: las marcadas en amarillo (lista por recibir); mencionó unidades económicas,
  personal ocupado total (hombres y mujeres) y producción bruta total.

Reparto:
- EQUIPO EXCEL (Alejandro): análisis exploratorio de esos archivos; elige los que sirven y los
  deja en una carpeta acordada; agrega la rama 3231 en `datos/Parametros_Industrias.xlsx` y en
  `motores/catalogo_industrias.py` (nombre editorial, código rector).
- EQUIPO WORD (Lázaro): un programa nuevo en la raíz (nombre propuesto `armar_variables_ce.py`)
  que lee esos Excel, localiza por contenido la rama 3231 y sus clases (nunca por posición) y
  escribe un Excel con el formato de "variables requeridas" (una hoja por industria; por unidad,
  "Total de la actividad" y los seis estratos de personal ocupado; las columnas que lee
  `motores/generar_indicadores_SELECTOR.py`), con una hoja de origen (archivo, hoja, fila y
  columna de cada cifra). Escribe en `resultados/`; copiarlo a `datos/` lo hace una persona
  (nada escribe en `datos/`). Luego se corre `python3 ejecutar.py` con la industria nueva.

Riesgo principal (por resolver antes de programar): los 12 indicadores se calculan por estrato
de personal ocupado. Si los tabulados elegidos no traen el desglose por tamaño, solo saldrían
los totales: buscar tabulados "por tamaño de la unidad económica" de la rama 3231 y sus clases.
Una variable que no esté en las bases se omite y se avisa (no se rellena ni se estima).

Avance del 10 nov 2026. El EQUIPO EXCEL revisó los 96 tabulados (`inventario_excels.xlsx`: 4
útiles por clase, 55 parciales, 37 no aplican; base principal el 37, informalidad el 31) y
entregó el primer libro (`IndustriaGrafica_3231_avance_09nov.xlsx`): unidades, personal,
producción, remuneraciones, mujeres y hombres por rama, tres clases y los seis estratos, con
fórmulas (`Valores_Absolutos`) sobre la copia del tabulado 37 (`Fuente_37`). El riesgo de los
estratos queda resuelto para esas variables; los temas de discapacidad, tecnología, ventas por
internet y financiamiento solo existen a nivel rama.

`armar_variables_ce.py` (EQUIPO WORD) ya arma la base con ese libro. Contrato del insumo:
- Hoja `Valores_Absolutos` (o la que se indique con `--hoja-insumo`), con una fila de
  encabezados que tenga `Código` y `Estrato`; `Código` = "Rama 3231", "Clase 323111"; `Estrato` =
  "Total de la actividad" o uno de los seis del motor. Las columnas se reconocen por su
  ENCABEZADO, no por su posición: el EQUIPO EXCEL puede agregar o mover columnas.
- Encabezado de cada variable: el texto de la base (fila 3 de la hoja de Calzado) o una de las
  equivalencias declaradas en el programa (`EQUIVALENCIAS`: "Unidades económicas", "Personal
  ocupado", "Producción bruta total (mdp)", "Remuneraciones (mdp)"). Los que se repiten en la
  base ("Total", "Sí", "No", "Unidades económicas") van con su sección delante:
  "<sección de la fila 2> > <encabezado>", por ejemplo "Obtuvieron financiamiento > Sí". Un
  encabezado que no se reconoce no se usa y se avisa.
- Una celda que no es número ("No disponible") es dato faltante, no cero. Estrato sin ninguna
  cifra: su renglón no se escribe (el motor lo trata como estrato que la base no trae y deja
  vacías sus celdas). Las columnas `Desde`, `Hasta` y `Disponible` son anotaciones.
- Salida en `resultados/Variables_CE_armadas/`: la base (una hoja) y un libro `_origen` con el
  archivo, hoja, celda y fórmula del insumo de cada celda. Copiar la base a `datos/` lo hace
  una persona.

Documentos del EQUIPO EXCEL (10 nov 2026), en `documentos/industria_grafica/`:
`Bases_CE2024_industria_grafica.pdf` (informe de la revisión, 7 páginas; versionado),
`inventario_excels.xlsx` (una fila por tabulado; hoja "Vista rápida") y
`IndustriaGrafica_3231_avance_09nov.xlsx` (el primer insumo de `armar_variables_ce.py`; el 12 nov
se borró de la carpeta porque lo reemplaza `IndustriaGrafica_3231_etapa2_final.xlsx`). Los Excel
no se versionan (`.gitignore` ignora los `.xlsx` de las subcarpetas); Alejandro conserva los
originales y el programa que los genera (`analizar_bases_ce.py`, en su carpeta local). Excepción
desde el 16 nov 2026: `IndustriaGrafica_3231_etapa2_final.xlsx` sí se versiona (`.gitignore`).

Lo que dice el informe y cambia el alcance (por decidir con la tutora):
- Tabulados útiles por clase: 37 (base principal: clase × 12 estratos), 31 (informalidad por
  clase, pero con 4 estratos), 38 (por edad de la unidad, no por sexo) y 47 (producción bruta y
  componentes, sin estratos).
- Discapacidad (22), tecnología digital (80), ventas por internet (25) y financiamiento (18)
  existen SOLO para la rama 3231 y con 4 estratos ("0 a 10", "11 a 50", "51 a 250", "251 y
  más"). "Hasta 2", "3 a 5" y "6 a 10" solo existen por separado en el 37. Los datos de Calzado
  en 6 estratos y por clase venían de otra fuente que no cubre la industria gráfica.
- Regla del EQUIPO EXCEL, que el equipo adopta (CLAUDE.md: nunca estimar): no se reparten
  valores de la rama entre las clases ni se separa "0 a 10" en tres; tampoco se reconstruye un
  dato suprimido restando totales menos parciales. Celda vacía o "No disponible" = dato
  suprimido por el INEGI, no cero. Los universos parciales (solo establecimientos grandes, o
  pequeños y medianos) no se suman ni se comparan con los totales.
- Consecuencia para los 12 indicadores: 01, 09 y 10 salen completos (rama y clases, 6 estratos).
  02, 03, 04, 06, 07, 08 y 11 solo para la rama y con "0 a 10" en lugar de los tres estratos
  micro: el motor hoy solo acepta los 6 estratos de `STRATA` (cambio del EQUIPO EXCEL si se
  decide incluirlos). 05 y 12 (informalidad): el motor cuenta como informales solo las unidades
  de hasta 5 personas (definición censal, C-8); con "0 a 10" no se puede aplicar.
- Hallazgos en las fuentes: el 96 (`turnce24_07`) de la carpeta compartida estaba dañado y se
  sustituyó por la copia oficial del INEGI (avisar a quien administra la carpeta); en 58 y 59
  (compras y ventas en el exterior) cuatro columnas traen cifras idénticas también en la
  publicación del INEGI (consultado con la tutora); el 36 (`GENNCE24_01`) no está en la carpeta
  de la tutora (que confirme si lo excluyó); en la base de Cemento, "Emisión de títulos de
  deuda" dice 0 donde el INEGI publica 1 (coincide con el aviso de `verificar_ce`: "el agregado
  dice 0 y la suma de los demás bloques da 1"; revisar la hoja de Cemento, EQUIPO EXCEL).

Probado el 10 nov en una copia aparte del programa (sin tocar `datos/`): `ejecutar.py` acepta
la base (encabezados OK, 4 bloques, 12 Excel, 0 errores). Son correctos el 01 (63 porcentajes
iguales a la hoja `Porcentajes` del EQUIPO EXCEL), el 09 y el 10. NO se pueden entregar todavía
el 02 al 08, el 11 y el 12: el motor lee una celda vacía como 0 y, mientras el insumo no traiga
esas variables, publica 0.0 % en todo.

Versión final del EQUIPO EXCEL (12 nov 2026): `IndustriaGrafica_3231_etapa2_final.xlsx` y el
resumen `Hallazgos_Industria_Grafica_3231.docx`, en `documentos/industria_grafica/` (los dos se
versionan; el Excel desde el 16 nov 2026). Trae las hojas `Valores_*` y `Porcentajes_*` de cada tema (tabulados
37, 31, 22, 80, 25 y 18), las copias `Fuente_*` y la hoja `Plantilla_3231`, ya con el acomodo de
la hoja de Calzado (más un renglón extra "0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)" por unidad y
columnas de control). Los textos "Solo en 0 a 10", "Solo a nivel rama" y "No disponible" son
datos que no existen o no se publican, no ceros; los renglones "Comprobación" son controles.

`armar_variables_ce.py` lee ahora esa hoja directamente (se busca por nombre: primero
`Plantilla_3231`, si no `Valores_Absolutos`): reconoce cada columna por su encabezado y su sección,
copia los números (354), deja vacías las celdas con texto y anota su motivo, no copia el renglón
"0 a 10" (el motor no tiene ese estrato) ni las columnas de control, y no escribe el renglón de un
estrato sin ninguna cifra. Las 48 columnas que lee el motor coinciden una por una con la plantilla.

Resultado con `ejecutar.py` (copia aparte, 12 nov): 12 Excel, 0 errores. Comprobado con una
prueba de marcador: cada celda vacía de la base se llenó con 777777 y se volvió a correr; una cifra
que cambia depende de un dato que no existe. SIN CEROS FALSOS (7): 01, 09 y 10 (rama y clases) y
06, 07, 08 y 11 (solo rama; las micro quedan en blanco porque el motor divide entre cero o no
publica el estrato, y las clases no aparecen). Los ceros del 07 son reales (p. ej., ninguna
unidad de 251 o más usó gobierno). Coinciden con el documento de hallazgos (tecnología 65.4,
81.4, 90.5, 97.0; ventas por internet 15.3, 28.4, 32.3, 26.9; financiamiento 12.3, 25.8, 38.0,
32.8; discapacidad 1.9, 4.8, 10.6, 13.4). CON CEROS FALSOS (5), porque el motor lee la celda
vacía como 0: 02, 03 y 04 (estratos micro de la rama y las tres clases completas, total
incluido), 05 (todo: la rama sale 0 y es 38.0 % de las UE) y 12 ("Hasta 2", "3 a 5" y "Hasta 5
(suma)" en rama y clases; el total sí es correcto). Esos 5 no se entregan hasta resolver 9.52 (f)
y (i)/(j). Para la tutora: los 7 Excel válidos (con la nota de que las micro solo existen juntas
como "0 a 10") y, para los demás temas, las hojas `Porcentajes_*` del libro del EQUIPO EXCEL.

Acuerdo sobre el insumo (12 nov 2026, pregunta de Alejandro): en el libro del EQUIPO EXCEL que lee
`armar_variables_ce.py`, un dato que no existe o no se publica va con TEXTO en la celda ("Solo en 0
a 10", "Solo a nivel rama", "No disponible"), no con la celda vacía. El programa lo reconoce, deja
la celda vacía en la base y anota el motivo en el libro de origen; una celda vacía no dice por qué
falta y no se distingue de un hueco por error. Los ceros reales (informalidad en 11 o más, tamaño
sin unidades) van como 0 NUMÉRICO. Temas que solo existen para la rama: así como vienen en
`Plantilla_3231` (texto "Solo a nivel rama" en las celdas de las clases y "Solo en 0 a 10" en las
micro de la rama) y con el renglón extra "0 a 10" por unidad, con esa etiqueta en la columna de
Estrato: el programa lo reconoce, no lo copia mientras el motor no tenga ese estrato y lo anota;
si la tutora acepta "0 a 10" (9.52 i), ese renglón es el que se leería. El texto no debe llegar al motor: una base con texto en
columnas de números lo detiene (`TypeError`, probado con `VariablesCE_3231_motor.xlsx` el 12
nov); la base que entra a `ejecutar.py` la arma `armar_variables_ce.py`, sin textos. La prueba de
Alejandro con la misma base sin textos (`..._motor_sin_texto.xlsx`) dio los mismos 12 Excel que la
nuestra, salvo la clase 323120: sus estratos "No disponible" iban vacíos y el motor los publicó en
0.0; `armar_variables_ce.py` no escribe esos renglones y el motor los deja en blanco.

Dónde se corrigen los ceros falsos (todo en `motores/generar_indicadores_SELECTOR.py`, EQUIPO
EXCEL; la base ya llega bien):
- (1) `read_blocks_ws` lee cada celda con `valor or 0`: una celda vacía (dato que no existe) se
  vuelve 0 y se publica 0.0 %. Cambio: conservarla como "sin dato" y que cada indicador deje en
  blanco el porcentaje que dependa de ella. Corrige 02, 03 y 04 y los renglones micro del 12.
  Afecta a los 12 indicadores: probar con las 13 industrias.
- (2) Informalidad, 05 y 12 (sujeto a la respuesta de la tutora, 9.52 j): `make_ue_informales` y
  el indicador 12 suman "Hasta 2" + "3 a 5", que el INEGI no separa (tabulado 31: solo "0 a 10").
  Como una unidad informal tiene, por definición censal, 5 personas o menos, el total de
  informales de la unidad es el de "hasta 5": numerador = total de informales (31), denominador =
  unidades de "Hasta 2" + "3 a 5" (37). Rama 3231: 7 627 / 17 154 = 44.5 %; 323111 40.0 %;
  323119 44.4 %; 323120 48.9 % (cálculo de comprobación del EQUIPO WORD, no publicado). "Hasta 2"
  y "3 a 5" por separado quedan en blanco. Es una cifra DERIVADA que mezcla dos tabulados del
  mismo censo (mismo total de UE comprobado por el EQUIPO EXCEL): se documenta en el código y en
  el prompt 05, y se aplica como rasgo ("informalidad publicada solo junta"), no por industria.
Quién lo hace: el EQUIPO EXCEL, o el EQUIPO WORD con su revisión en el PR si así lo acuerdan
(como E20).

DECISIÓN (Lázaro y Alejandro, 12 nov 2026): se repara lo del cero (motor: una celda sin dato no se
publica como 0.0 %) y antes se le comenta a la tutora el hallazgo, con la pregunta de si en los
Excel hay que distinguir el TIPO de blanco. Los cinco casos y cómo quedarían:
| Caso | Ejemplo (industria gráfica salvo que se diga) | Libro del EQUIPO EXCEL | Base armada | Excel final, ya reparado |
|---|---|---|---|---|
| 1. Cero de verdad (el INEGI publica 0) | informalidad en unidades de 11 o más; ninguna unidad de 251 o más usó gobierno | 0 numérico | 0 | 0.0 (se publica) |
| 2. Dato oculto por confidencialidad | clase 323120, estratos de 11 o más ("Estratos agrupados") | "No disponible" | vacío (renglón no escrito si no tiene ninguna cifra) | en blanco; nunca 0 ni reconstruido restando |
| 3. Celda vacía sin explicación | no ocurre aquí; en otras bases: Cemento (una celda de "Otra fuente"), Hule 326212 "De 251 y más" | — | vacío | en blanco y con aviso para revisión humana (hoy: 0 y aviso) |
| 4. El INEGI no genera el dato así | temas por clase ("Solo a nivel rama"); micro separadas ("Solo en 0 a 10") | texto con el motivo | vacío | en blanco |
| 5. No hay unidades en el estrato (denominador 0) | clase 323111, más de 500 personas | 0 en unidades | 0 | en blanco ("no aplica"); ya funciona así |
Solo el caso 1 se ve como 0. El motivo de cada blanco queda celda por celda en el libro de origen
de `armar_variables_ce.py`; para la tutora, una nota en cada Excel ("las celdas en blanco son
datos que el INEGI no publica…"). PREGUNTA PARA LA TUTORA (9.52 k): ¿basta el blanco con su nota,
o distinguimos el tipo en el propio Excel con una marca (p. ej. "n.d." no disponible y "n.p." no
se publica)? Una marca la tendrían que entender también las gráficas y el Word.

ACUERDO (Lázaro y Alejandro, 12 nov 2026): quien ARMA la base y quien la REVISA son personas y
programas distintos.
- EQUIPO EXCEL (Alejandro) ARMA: un programa suyo genera, a partir de su libro (`Plantilla_3231`),
  la base limpia en formato de variables requeridas, como hizo a mano con
  `VariablesCE_3231_motor_sin_texto.xlsx`. Reglas de esa base: (a) una sola hoja, con los
  encabezados de la hoja de Calzado (filas 1 a 3) y el nombre de la industria como pestaña (la
  clave del catálogo, p. ej. `Grafica`); (b) solo números: ningún texto en las columnas de
  variables; (c) sin las columnas de control (BA a BE); el renglón "0 a 10" se escribe como "0 a
  10" SOLO con las columnas que el INEGI publica únicamente así (las tres micro de esa unidad dicen
  "Solo en 0 a 10") más la D (unidades económicas, denominador del motor; es la suma de las micro
  del tabulado 37 y se comprueba), y no se escribe si ninguna columna se publica así (cambio del 17
  nov 2026, rasgo «micro solo en 0 a 10"; antes no se copiaba); (d) el renglón de
  un estrato sin NINGUNA cifra no se escribe (si se deja vacío, el motor lo publica en 0.0, como
  pasó con la clase 323120 en la prueba del 12 nov); (e) valores, no fórmulas que apunten a otras
  hojas; (f) los ceros reales como 0 numérico; (g) nombre de archivo fijo, con fecha, que se
  acordará (p. ej. `VariablesCE_<Industria>_<AAAA-MM-DD>.xlsx`). El libro con texto se sigue
  entregando: es la fuente de la que sale la base y la que da el motivo de cada blanco.
- EQUIPO WORD (Lázaro) REVISA: `armar_variables_ce.py` se convierte en revisor (`revisar_variables_ce.py`).
  Lee la base limpia y el libro con texto y, sin modificar nada, clasifica cada celda de la base
  contra la misma celda de `Plantilla_3231` (las dos tienen el mismo acomodo):
  | En la base | En la plantilla | Clasificación |
  |---|---|---|
  | número igual | el mismo número | cifra correcta |
  | 0 | 0 | cero real |
  | vacío | "No disponible" | confidencial |
  | vacío | "Solo a nivel rama" o "Solo en 0 a 10" | el INEGI no lo genera así |
  | vacío | vacío | vacío sin explicación: AVISO, revisión humana |
  | estrato con 0 unidades | — | sin unidades (no aplica) |
  | número distinto, texto en la base, renglón todo vacío, estructura que el motor no acepta | — | ERROR: la base no se usa |
  Salida: veredicto en consola ("aprobada" o "no usar") y un Excel con la clasificación celda por
  celda y el resumen, en `resultados/`. Esa clasificación es la que daría las marcas ("n.d.",
  "n.p.") si la tutora pide distinguir el tipo de blanco (9.52 k).
- Flujo: libro del EQUIPO EXCEL → su generador → base limpia → revisor del EQUIPO WORD →
  si "aprobada", una persona la copia a `datos/` → `ejecutar.py`. Nada escribe en `datos/`.
- Transición: hasta que el generador del EQUIPO EXCEL exista, `armar_variables_ce.py` sigue
  armando la base como respaldo; cuando exista, se le quita el armado y queda solo como revisor,
  para que no haya dos programas que armen la misma base.
- La reparación del cero en el motor (9.52 f) sigue haciendo falta: el revisor detecta los
  blancos, pero quien los publica como 0.0 % es el motor.

Revisor HECHO (12 nov 2026, EQUIPO WORD, rama `word-revisor-variables-ce`): `armar_variables_ce.py`
se renombró `revisar_variables_ce.py` y ya no arma nada. Uso: `python3 revisar_variables_ce.py`
(la base más reciente de `resultados/base_limpia/` contra el único libro con hoja `Plantilla_` de
`documentos/`) o con las dos rutas. Empareja por unidad, estrato y columna (encabezado y sección),
con tolerancia relativa de 1e-12 (17 contra 16 dígitos, aviso de Alejandro del 12 nov). Estatus:
cifra publicada, cero real, no aplicable (0 en un estrato sin unidades), confidencial («No
disponible»), solo agregado («Solo a nivel rama», «Solo en 0 a 10»), faltante sin explicación
(aviso) y ERROR. Veredicto APROBADA / REVISAR / NO USAR (código de salida 0 / 2 / 1) y reporte
`resultados/revision_variables_ce/Revision_<base>.xlsx` (hojas Resumen, Problemas y Celdas), con
el SHA-256 de los dos archivos. Con la base del #116 y el libro final: APROBADA, 1 344 celdas
(306 cifras, 48 ceros reales, 30 confidenciales, 960 de solo agregado), mismo SHA del libro que
el generador (37f8b6ce…a3a832); único aviso, la pestaña `Grafica` aún no estaba en el catálogo
(la da de alta el #117). 11 pruebas con libro y base sintéticos
(`pruebas/test_revisar_variables_ce.py`).


### 6.5 Encargo de la tutora: arquitectura propia, auditoría, teoría de sistemas y CMD (acuerdo Lázaro–Alejandro, 18 nov 2026)

La tutora encargó al equipo: (1) su PROPIO documento de arquitectura y revisiones, hecho de
forma crítica (qué sirve, qué no y por qué), no una copia de su Arquitectura v4.3 ni de su
CCR-1.2; (2) auditar los resultados y procesos del motor; (3) investigar la teoría de
sistemas y "el CMD" (sus posibilidades).

Plan acordado, en este orden:
1. **Estabilizar `main` (9.54).** Fusionar `cero-falso` → `ce-grupos-industria` →
   `grafica-titulo-gitignore` (PR de Alejandro) → `ce-cero-a-diez` (Lázaro; Approve de
   Alejandro) → #108 (Lázaro; resuelve sus choques con `ce-cero-a-diez` en el motor,
   `word/censos.py` y la bitácora al traer `main`) → `word-clase-sin-tema` (Lázaro). Después, una persona copia a `datos/`
   la base definitiva de la industria gráfica (la genera el EQUIPO EXCEL con el libro versionado del #123 después de fusionar `ce-cero-a-diez`, porque el generador de `main` no escribe "0 a 10" hasta entonces; pasa el revisor con APROBADA y su huella se anota en `herramientas/verificar_bases.py` en un PR del EQUIPO EXCEL; la del 17 nov fue de prueba) y saca la del 13 nov. Decidir qué hacer con
   las ramas viejas `alejandro/c3-origen`, `alejandro/ce-total-p59` (#92) y
   `alejandro/series-emim-calzado` (#74).
2. **Auditoría cruzada (9.55)** sobre `main` ya estable: cada quien audita el lado del otro,
   recalculando desde la fuente (prompt 04). Detalle en la guía, sección 5.
3. **Documentos de arquitectura en paralelo (9.56)**: cada quien con su IA, sin ver el del
   otro, con el índice, la tabla de revisión crítica y las reglas de evidencia de
   `documentos/arquitectura/GUIA_documento_arquitectura.md`. La teoría de sistemas va como
   marco del documento (sección 2 del índice), no como tarea aparte. Razón: dos revisiones
   independientes encuentran más que una, y un índice y criterios comunes hacen que se
   puedan comparar renglón por renglón.
4. **Comparar y unificar** en `documentos/arquitectura/Arquitectura_Equipo.md` (y su Word
   para la tutora).
5. **"CMD" (9.57, resuelto el 18 nov):** es la consola de Windows; la tutora mostró que desde
   ahí se pueden hacer revisiones del programa directamente. Se investiga dentro de los
   documentos de arquitectura (sección 6 del índice): qué revisiones se corren hoy desde la
   consola y cuáles convendría agregar.

**Calendario y traspaso (18 nov 2026).** Lázaro (EQUIPO WORD) termina su servicio social el
**18 dic 2026**; Alejandro (EQUIPO EXCEL) sigue un poco más. Antes hay exámenes finales (fechas
por anotar); después, más horas disponibles. Estimación del 18 nov: 1 a 2 semanas para el motor
de Censos y MIP estable y auditado; 4 a 6 más para la maqueta completa de Calzado; 2 a 3 para
lo que pidió la tutora (en parte en paralelo). No cabe todo antes del 18 dic, así que se
prioriza:

| Semana | Objetivo | Quién |
|---|---|---|
| 18 a 22 nov | 9.54: fusionar los PR y copiar la base nueva a `datos/`; arrancar la auditoría cruzada | Los dos |
| 23 nov a fin de exámenes | 9.55 auditoría cruzada y 9.56 documentos de arquitectura con la IA (avanzan con menos horas) | Los dos |
| Después de exámenes al 11 dic | Pendientes del Word que solo conoce Lázaro: nota de "clase que la fuente no publica", páginas de series ya hechas, paginación; documento de arquitectura del equipo | Lázaro; Alejandro revisa |
| 11 a 18 dic | TRASPASO: Alejandro queda como dueño de `reporte_mip.py`, `word/`, `exportar_csv.py`, `revisar_variables_ce.py` y los prompts 03 y 06; lista de lo que queda abierto, con dueño y cómo retomarlo; manual de uso (9.11) al día | Lázaro entrega, Alejandro recibe |

Lo que pase del 18 dic (lo que falte de la maqueta completa de Calzado: series S3, S7 y S8,
contrato 5.7, CSV de la maqueta) queda con Alejandro, con el traspaso escrito. Regla para que
el traspaso funcione: desde ahora, todo PR del EQUIPO WORD lo revisa Alejandro el mismo día o
al siguiente, para que conozca ese código antes de recibirlo.

### 6.6 Cierre del motor con las 17 industrias (tutora y acuerdo Lázaro–Alejandro, 24 nov 2026)

**Prioridad de la tutora (reunión del 24 nov).** Antes de cualquier alcance nuevo, CERRAR EL
MOTOR con las 17 industrias de la planeación (`datos/Planeacion_17_Industrias_para Python.xlsx`),
cada una con sus productos completos: (1) Excel para auditar, con datos absolutos y fórmulas;
(2) Excel de resultados, con porcentajes y gráficas, sin fórmulas ni absolutos, que es el que
usa el Word; (3) CSV; (4) Word completo, con sus textos y sin gráficas faltantes. Cada maqueta
lleva **revisión humana visual contra el documento original**. No se pasa a lo siguiente sin
terminar lo anterior; no se pierden las características de cada industria (rasgos); el
programa queda presentable para quien continúe. Después, PowerPoint (selección de gráficas con
formato institucional, distinta por industria) y al final el dashboard. Arquitectura única
entre los dos. Preguntas abiertas para ella: `documentos/Preguntas_tutora_2026-11-24.md`.

**Estado al 24 nov.** Corren 12 de las 17. Faltan Construcción (23), Farmacéutica (3254),
Química (325110), Mensajería y Paquetería (492) y Autotransporte de Carga (484): ya están en
el catálogo y su MIP se puede generar; les falta la base de Censos.

**Cómo se consiguen las cinco bases (acuerdo del 24 nov).** Alejandro convierte en programa lo
que hizo a mano para la industria gráfica: leer los tabulados de los Censos 2024 y armar el
libro con la hoja `Plantilla_<código>`. Después, como con la gráfica, `generar_base_limpia.py`
genera la base, `revisar_variables_ce.py` la revisa y una persona la copia a `datos/`.

**Reparto: dueño por industria, revisión cruzada (acuerdo del 24 nov).** Quien arma una
industria no la revisa (acuerdo del 12 nov, 6.4).

| | Alejandro (EQUIPO EXCEL) | Lázaro (EQUIPO WORD) |
|---|---|---|
| Dueño de (base, Excel, Word y CSV) | Construcción, Mensajería y Paquetería, Autotransporte de Carga | Química, Farmacéutica |
| Revisa las del otro (revisor, revisión humana del Word y muestra contra el tabulado) | Química, Farmacéutica | Construcción, Mensajería y Paquetería, Autotransporte de Carga |
| Además | Programa que arma los libros desde los tabulados | Revisión humana de los Word de las 12 industrias que ya corren |
| Arreglos de código | Motor, gráficas, base (sus archivos) | Word, CSV y revisor (los suyos) |

Razones: (a) un control no vale si lo hace quien armó el producto; (b) cada quien arregla sus
propios archivos, así que no se cruzan cambios; (c) Alejandro hace el Word de sus tres
industrias con Lázaro como revisor, así que aprende el Word trabajando y el traspaso del 11 al
18 dic (6.5 y 9.58) queda casi hecho; (d) la carga es pareja: programa nuevo más tres industrias contra dos
industrias más la revisión de las doce existentes.

**Arranque.** Una industria PILOTO entre los dos (Química) para probar de punta a punta el
programa nuevo de bases y ver qué casos trae; después, en paralelo.

**Control nuevo: muestra contra el tabulado del INEGI.** Con el libro armado por programa, el
revisor solo comprueba que los dos programas coinciden, no que leyeron bien el INEGI (con la
gráfica el libro era manual). Por eso, en cada industria, quien revisa compara una muestra de
cifras directamente contra el tabulado: el total y dos estratos de cada tema, como mínimo, y
anota el resultado en la bitácora.

**Calendario (lo más que se pueda al 18 dic).**

| Semana | Alejandro | Lázaro |
|---|---|---|
| 24 a 28 nov | Fusionar sus PR; programa de bases; tabulados de las cinco | `word-clase-sin-tema`; CSV de las 12; revisión humana de Calzado, Cemento y Gráfica |
| 1 a 5 dic | Piloto Química con Lázaro; base de Construcción | Química (dueño); revisión humana de Cerveza, Chocolate, Automotriz y Textil |
| 8 a 12 dic | Mensajería y Autotransporte; Word de Construcción | Farmacéutica (dueño); revisión de Construcción; revisión humana de Hule, Juguete, Lavanderías y Restaurantes |
| 15 a 18 dic | Word de Mensajería y Autotransporte | Revisión de esas dos; cierre del traspaso del Word; arquitectura única mínima |

Meta al 18 dic: las 17 industrias; mínimo asegurado, las 12 actuales revisadas más Química y
Farmacéutica. Lo que no alcance pasa a enero (Alejandro). Depende de: los tabulados de las
cinco antes del 1 dic (cumplido: están en la carpeta local de Alejandro, inventarios del 25 y
27 nov; la pregunta A-1 a la tutora queda resuelta), las fechas de exámenes (9.58; Alejandro no
tiene; Lázaro, un examen el viernes 4 dic) y las respuestas de la tutora sobre Tequila y Mezcal, los dos Excel
separados y los tamaños fuera de la manufactura.

**Condiciones para pasar de semana (29 nov 2026, Lázaro, con los ajustes de Alejandro del 30 nov
en el #139).** Cada semana empieza solo si se cumplió lo que necesita de la anterior; si no, esa
parte se corre una semana y se anota aquí.

| Al cerrar la semana | Se necesita | Para qué |
|---|---|---|
| 24 a 28 nov | `main` estable (todos los PR fusionados); programa de bases en marcha (#141 y #142); tabulados de las cinco en la carpeta de Alejandro | Empezar el piloto de Química el 1 dic |
| 1 a 5 dic | Química: base revisada por Alejandro (revisor y muestra contra el tabulado) y copiada a `datos/`, con su Excel, Word y CSV. Catálogo de Autotransporte con 484, 4841 y 4842 (4842 solo en el catálogo, no en Parametros, #140) y Parametros con 3231 (#140); los hace Alejandro. Base de Construcción armada | Que Alejandro revise el Word de Química y Lázaro la base de Construcción |
| 8 a 12 dic | Farmacéutica armada (base revisada por Alejandro y en `datos/`); base de Construcción revisada; las 12 industrias actuales con revisión humana del Word | Dedicar la última semana a las industrias de Alejandro, al Word de Farmacéutica y al traspaso |
| 15 a 18 dic | Farmacéutica completa (Word revisado); bases de Mensajería y Autotransporte revisadas; traspaso del Word cerrado (empieza el 11 dic); arquitectura única mínima | Entrega del 18 dic; lo que falte pasa a enero (Alejandro) |

Estado de la condición del 24 a 28 nov (2 dic 2026): el piloto de Química empezó el 1 dic con los
PR #140 a #145 abiertos. No contradice la condición de «`main` estable»: esos PR son el propio
programa de bases (catálogo, diseño, lector de tabulados, S3, preguntas y revisor) y se fusionan
esta semana; `main` no tenía cambios pendientes de las semanas anteriores.

Tequila y Mezcal (9.63) no bloquea el piloto ni ninguna otra industria: su condición es «9.63
decidido antes de armar la base de Tequila y Mezcal» (pregunta F-1 a la tutora).

**Dos revisiones distintas (ajuste de Alejandro del 30 nov).** (1) La revisión de la BASE
(`revisar_variables_ce.py` y la muestra contra el tabulado del INEGI) se hace la misma semana en
que se arma y antes de copiarla a `datos/`. (2) La revisión humana del WORD se hace la semana
siguiente. Quien arma una industria no revisa ninguna de las dos.

| Semana | Revisión de la base | Revisión humana del Word |
|---|---|---|
| 1 a 5 dic | Alejandro: Química (dentro del piloto) | — |
| 8 a 12 dic | Alejandro: Farmacéutica (armada al 12 dic). Lázaro: Construcción | Alejandro: Química |
| 15 a 18 dic | Lázaro: Mensajería y Autotransporte (Alejandro las entrega antes del 15 dic) | Alejandro: Farmacéutica (completa al 18 dic). Lázaro: Construcción, Mensajería y Autotransporte |

**Orden de recorte si hay atraso (Alejandro, 30 nov).** Se protege el mínimo: las 12 industrias
actuales más Química y Farmacéutica. Mensajería y Autotransporte pasan a enero antes que
cualquier revisión de ese mínimo.

**Días hábiles.** Las semanas se nombran como en la reunión del 24 nov, pero el 5, el 12 y el 19
de diciembre caen en sábado: el último día hábil de cada semana es el viernes 4, 11 y 18 dic. El
viernes 4 dic Lázaro tiene examen; lo que el calendario del #141 le pone ese día (cierre de
Química) se hace el jueves 3 o se recorre.

**Por repartir: calendario nuevo (pendiente al 2 dic).** Alejandro preparó una propuesta para
terminar las 17 industrias antes del 18 dic, con las revisiones cruzadas y el traspaso, ahora que
los dos tienen más tiempo; se revisa con la tutora y con las IA de cada uno, y con lo que se
acuerde (responsables, fechas y entregables) se reescribe esta sección y la bitácora antes de
fusionar el #139. Mientras tanto, la semana del 8 al 12 dic carga demasiado a Lázaro
(Farmacéutica, revisión de Construcción, cuatro revisiones humanas e inicio del traspaso).
Alejandro pide además la lista de los pendientes del Word que solo conoce Lázaro (6.5), para
repartirla bien.

**Propuesta de calendario de cierre (reunión del 2 dic 2026).**

Objetivo: concluir las 17 industrias de la Planeación, incluyendo sus entregables, revisiones cruzadas, correcciones y transferencia de conocimiento, antes del cierre conjunto del 18 de diciembre.

| Fecha límite | Meta |
|---|---|
| 4 dic | Metodología aprobada e integración de los PR correspondientes. |
| 8 dic | Generador CE y piloto de Química. |
| 11 dic | Las 17 industrias generadas. |
| 15 dic | Las 17 industrias revisadas. |
| 17 dic | Correcciones y transferencia completadas. |
| 18 dic | Cierre conjunto. |

**Acuerdos entre ambos equipos (2 dic):**

- EQUIPO EXCEL: incorporar la propuesta de calendario al PLAN mediante el PR #139.
- EQUIPO WORD: unificar las dudas metodológicas de ambos equipos para consultarlas con la tutora.
- Ambos equipos: fusionar los PR en orden, respetando sus dependencias y revisiones.
- Mantener comunicación constante sobre avances, dudas, modificaciones y posibles atrasos.

**Estado:** propuesta pendiente de consultar a la tutora en la reunión del 3 dic de 2026. Una vez acordada, se actualizará el calendario definitivo, las responsabilidades y las condiciones de avance de esta sección.

Se mantienen los criterios de revisión independiente de las bases y los Word, así como la obligación de resolver las observaciones antes de aprobar cada industria.

## 7. Textos del Word: todo adaptativo, sin archivos por industria

Decisión (2026-09-08): el texto se arma SOLO con los datos del Excel MIP; no hay
archivos de texto por industria. En la maqueta hay tres tipos de párrafo y así se
resuelve cada uno:

- Numéricos: se llenan con los datos. Ejemplo: "El 67.7% del total de insumos ...
  proviene de: Fabricación de envases..., Elaboración de malta y Cultivo de cebada
  grano" (suma de los cuatro primeros proveedores). "el 67.2% fueron de origen
  nacional y el 32.8% importados. Destacan por ser 100% nacionales: ..." (filas de
  Origen con 100.0; si no hay ninguna, las tres de mayor contenido nacional).
- Comparativos: se calculan con la hoja `Comparativos`. Ejemplo: "fue mayor a la que
  generaron la economía nacional y las industrias manufactureras y menor a la de los
  servicios y los comercios".
- Los que en la maqueta eran cualitativos ("botella cerrada en tiendas de
  abarrotes", "bares y restaurantes") se sustituyen por la misma idea dicha con
  datos: "su producción se utiliza en actividades como <dos primeros clientes>" y
  "corresponde principalmente a <tres primeros clientes con su %>". La oración del
  consumo privado queda como definición general, sin ejemplo por industria.

Nombre de la industria en la prosa, también adaptativo: una sola unidad SCIAN →
"la industria de elaboración de cerveza" (nombre de la actividad); agregado →
"la industria Calzado" (nombre de la carpeta, tomado de la hoja Validacion, sin
número de orden). Si la responsable quiere nombres más pulidos, se decide después
(pendiente 9.8).

Los textos fijos de la maqueta (definiciones de MIP, valor agregado, demanda
intermedia y demanda final) se copian tal cual, iguales para todas las industrias.

## 8. Fuera de alcance por ahora

- Mapa de encadenamientos: YA NO está fuera de alcance. Desde el 15 sep 2026, a
  petición de la tutora, `reporte_mip.py` lo dibuja como esquema de tres columnas
  (proveedores de InsTot → actividad principal → clientes de Clientes, más Consumo
  privado y Exportaciones del bloque D de Demandas y un resumen con las cifras de
  VAB, Origen y Demandas). Contrato en el prompt 03, sección "Mapa de
  encadenamientos". No viene de `graficas/`. Visto bueno de la responsable: 9.14.
- Lo cualitativo del mapa de la maqueta (ilustración de la fábrica, íconos por
  actividad, descripción de la actividad): no sale del Excel y no se genera.

## 9. Pendientes por decidir

- [x] 9.1 RESUELTO (2026-09-08): la maqueta y su Excel se versionan en `prompts/referencias/` (excepción `!prompts/referencias/*.xlsx` en .gitignore). La carpeta MEJORAR MAQUETA desapareció.
- [ ] 9.2 Gráficas al Word: PNG exportados por el EQUIPO EXCEL (única opción; ver 5.3). 2026-09-17: los ocho PNG ya se generan en la corrida de `ejecutar.py` (`comparativos.py` el comparativo; `motores/graficas_png.py` los otros siete, escrito por el EQUIPO WORD con acuerdo del EQUIPO EXCEL, rama `graficas-png`, PR pendiente de revisión de Alejandro). Queda por cerrar: visto bueno de Alejandro al código, paleta (P-5) y que la responsable apruebe el aspecto.
- [x] 9.3 RESUELTO (2026-10-02, EQUIPO EXCEL). Definición de los agregados "Industrias manufactureras", "Servicios", "Comercios", "Economía nacional" (sectores SCIAN): manufactureras = 31; economía nacional = los 20 sectores que publica la MIP18 (11, 21, 22, 23, 31, 43, 46, 48, 51 a 56, 61, 62, 71, 72, 81 y 93); servicios = 48, 51 a 56, 61, 62, 71, 72, 81 y 93 (sin el 22); comercios = 43 y 46. Confirmadas por la auditoría 9.15; documentadas en el prompt 02 y en Validacion (sección 3b, con los códigos sumados en cada fila).
- [x] 9.4 RESUELTO el 2026-10-22 (delegación, regla 1): se queda Top 10 + Resto en Clientes, como el programa. Evidencia: la maqueta VF de Calzado, p. 38, trae Total + Top 10 + Resto 17.9, igual que la hoja Clientes de la corrida del 21 oct (agregado de Calzado). También lo registra 9.47. Texto original: Clientes: la maqueta muestra Top 14 + Resto (3.7); el programa hoy da Top 10 + Resto. ¿Cuál se queda? — EQUIPO EXCEL decide, EQUIPO WORD lee lo que venga. 2026-10-16: en sus CSV de Calzado la tutora lista Top 15 en Clientes y en Origen (rama y clases), así que su número tampoco es fijo (14 en Cerveza, 15 en Calzado).
- [ ] 9.5 Origen: la maqueta muestra Total + Top 10 y llama "Total" a lo que el programa llama "Total ajustado (sin comercio)". ¿Se cambia el rótulo o la nota? — EQUIPO EXCEL. 2026-10-03: se adopta Top 10 + Resto como la tutora (tarea E9); el rótulo de la fila Total se decide en E9. 2026-10-04: E9 ya implementa Top 10 + Resto y mantiene por ahora el rótulo vigente "Total ajustado (sin comercio)"; 9.5 permanece abierto hasta documentar la decisión del rótulo.
- [ ] 9.6 Preguntar a la responsable: en la maqueta, el mapa dice Consumo privado 43.8 % y Exportaciones 56.3 %, pero el texto y la gráfica dicen 41.7 % y 58.3 %. Y la nota de demanda final termina con "SUGIERO REPENSAR ESTO".
- [x] 9.7 RESUELTO (2026-09-11): la rama del EQUIPO EXCEL fue `alejandro/graficas-excel`, fusionada a main por PR #3. `Modificar-gráficos` quedó obsoleta y se borra.
- [ ] 9.8 Preguntar a la responsable si aceptan los nombres adaptativos de industria ("la industria Calzado", "la industria de elaboración de cerveza") o prefiere nombres fijos (sección 7). 2026-10-03: DECIDIDO nombres editoriales por tabla fija (tareas E8 y W6); se cierra cuando el Word los lea. 2026-10-05: el Word ya los lee (W6 parcial). Queda que la responsable apruebe los 15 textos de `motores/catalogo_industrias.py` y que el EQUIPO EXCEL ponga nombre a Tequila y Mezcal antes de que entre la base de 6 industrias (9.13).
- [ ] 9.9 Prompts unificados (8 sep 2026): revisar en equipo los "Pendientes por decidir" al final de cada prompt. Resumen: P-1 gráficas en el mismo Excel o en archivo aparte (`_con_Graficas.xlsx`); P-2 nombre limpio de industria desde la etapa 1; P-3 y P-7 gráficas y subsecciones por unidad SCIAN o solo agregado; P-4 Chartsheets Gdemandas/GdemFinal/Gvab; P-5 paleta morada frente a colores de la maqueta; P-6 marcadores transitorios; P-9 página final de nota metodológica y nombre del archivo Word; P-10 mapa (resuelto 2026-09-15).
- [x] 9.10 RESUELTO (2026-10-02, EQUIPO EXCEL): `ejecutar.py` y `motores/mip_por_industria.py` citan ya `prompts/02_Graficas_Excel.md` y `prompts/04_Auditoria.md`; `empaquetar.py` no tenía nombres viejos. Texto original: los comentarios de `ejecutar.py`, `empaquetar.py` y `motores/mip_por_industria.py` todavía citan los nombres viejos de los prompts (PROMPT_AUDITORIA.md, PROMPT_graficas_excel); actualizarlos cuando toquen esos archivos.
- [ ] 9.11 COMPARTIDO, al final: `documentos/Manual_de_Uso_y_Replicacion.docx` no describe el paso 2 (reporte Word) ni la maqueta, Comparativos ni graficas/. Actualizarlo cuando el flujo completo esté cerrado.
- [x] 9.12 COMPROBADO el 2026-11-10 con la base corregida de 9.13: carpetas `resultados/Juguete/`, `Hule/`…, `PAQUETE_Juguete_CE_y_MIP.zip` y fila Industria de `Validacion` ("Hule") salen sin número; además la base nueva ya no trae números en los nombres de hoja. Texto original: (2026-10-20, Alejandro, commit fc48381: `safe_name` del motor CE quita el prefijo numérico del nombre corto; falta comprobar con la base de 6 industrias, en stand-by por 9.13, que carpeta, ZIP, Excel y fila Industria de Validacion salgan sin número.) EQUIPO EXCEL: la responsable no quiere números pegados al nombre de la industria ("1Juguete", "5Hule"). Vienen del nombre de hoja del Excel CE y `ejecutar.py` los usa tal cual para la carpeta `resultados/<hoja>/`, el ZIP `PAQUETE_<hoja>_...`, el archivo `MIP_<hoja>_Resultados.xlsx` y la fila Industria de `Validacion`. Quitar el número de orden al inicio del nombre de hoja (el Word ya lo quita de su lado desde 2026-09-11, en el archivo de salida y en la prosa).
- [x] 9.13 RESUELTO el 2026-11-10: la tutora entregó la base corregida `VariablesCE_Requeridas_6_Industrias_VALORES_10nov26.xlsx` (hojas Juguete, Tequila, Mezcal, Lavanderías, Hule y Restaurantes, sin las hojas `…Edos` y sin número de orden en el nombre). Frente a la versión en espera solo cambia la columna U (tecnología digital "No"): 103 celdas, ninguna otra cifra. Comprobado: Sí + No = total de UE en los 104 renglones con dato; encabezados validados por el motor. El usuario la copió a `datos/` y borró `datos/en_espera/`. Ese mismo día la tutora indicó que la versión buena es la de VALORES: la misma base con las fórmulas convertidas en valores (cifras idénticas a la versión LIMPIO que entregó antes, salvo el decimal 15 de los resultados de fórmula); la LIMPIO se borró de `datos/` y se corrió de nuevo todo con la de VALORES, con el mismo resultado. Corrida completa del 10 nov: `ejecutar.py` opción 3 con 13 industrias (las 6 de 02NOV25, las 6 recuperadas y la integrada Tequila y Mezcal), 12 Excel CE por industria, verificación OK, 0 errores; MIP de Juguete, Lavanderías, Hule y Restaurantes; Tequila y Mezcal sin MIP (clases SCIAN 2023, ya documentado); `reporte_mip.py`: 10 Word sin errores. Avisos que quedan: Hule, clase 326212, estrato "De 251 y más" vacío (los estratos suman el total, 53 UE: no hay unidades grandes, no es un hueco); Juguete sin nombre editorial (9.53). Texto original: ADVERTENCIA DE DATOS (tutora, 2026-09-11): en `datos/VariablesCE_Requeridas_6_Industrias.xlsx`, bloque "UE que utilizaron algún tipo de tecnología digital" (columnas T "Sí" y U "No"), las dos columnas traen el MISMO número en TODAS las filas de las seis industrias (Juguete 21 filas, Tequila 7, Mezcal 7, Lavanderías 7, Hule 34, Restaurantes 28). Ejemplo Juguete total: 1055 UE, Sí = 194, No = 194; Restaurantes total: 722 635 UE, Sí = 119 903, No = 119 903. Eso es imposible: Sí + No debe dar el total de UE (columna D) y aquí no da en ninguna fila. En `VariablesCE Requeridas_02NOV25.xlsx` el mismo bloque sí cuadra (Calzado: 9123 = 1810 + 7313) en todas las filas de las seis industrias. NO se corrige en el programa ni se toca `datos/`: es un error de captura en la base y lo tiene que resolver la tutora o quien la preparó (probablemente una columna quedó copiada sobre la otra; no sabemos cuál de las dos es la buena). Impacto: el indicador `02_Uso_de_TICs` (motor `generar_indicadores_SELECTOR.py`, columna "digital_si") y cualquier gráfica o párrafo del Word que hable de uso de tecnología digital para esas seis industrias quedan bajo sospecha hasta que llegue la base corregida. Observación menor vista de paso: en 02NOV25, hoja Cerveza, la columna AF "No realizaron ventas por internet" está vacía en las 7 filas. AMPLIACIÓN (EQUIPO WORD, 2026-09-28, revisando la trazabilidad de los indicadores CE): en la base en espera hay además (a) columnas AF/AG de ventas por internet que parecen invertidas (Lavanderías: 38 654 de 38 859 UE "sí vendieron"; Restaurantes: 601 708 de 722 635); (b) ingresos de las UE que no venden por internet (AI) casi en cero y AJ casi igual al total AH; (c) producción bruta (F) e ingresos (AH) unas mil veces mayores de lo esperable para "millones de pesos" (Tequila F = 71 170 441): probablemente vienen en miles de pesos. Afectan a los indicadores 01, 03 y 08. Llevarlo a la tutora junto con lo de T/U. En las otras cinco hojas de 02NOV25 cuadran D = N = AE = T + U = AF + AG = AK + AL y E = I + J. 2026-10-22: ESCALADO A LA TUTORA (delegación: no se puede resolver con evidencia ni en el programa). La base de seis industrias sigue en espera con Sí = No en las 104 filas (21 + 7 + 7 + 7 + 34 + 28, las de arriba). Va en `documentos/Preguntas_tutora_2026-10-22.md`, sección D. Mientras, siguen en espera 9.12 y el nombre editorial de Tequila y Mezcal (9.8).
  - STAND-BY acordado (tutora, 2026-09-11): la base `VariablesCE_Requeridas_6_Industrias.xlsx` se deja de usar hasta que llegue la versión corregida. Cómo: cada integrante mueve su copia local a `datos/en_espera/` (el programa solo busca `VariablesCE*.xlsx` directamente en `datos/`, así que ahí ya no la ve; `datos/*.xlsx` no está en git, por eso lo hace cada quien). Comando desde la raíz del repo: `mkdir -p datos/en_espera && mv "datos/VariablesCE_Requeridas_6_Industrias.xlsx" datos/en_espera/`. Cuando llegue la corregida, se copia a `datos/` con el mismo prefijo `VariablesCE` y se borra la de `en_espera/`. Efectos mientras dure: (a) `ejecutar.py` solo ofrece las 6 industrias de 02NOV25; (b) `empaquetar.py` exige dos bases CE; DECIDIDO 2026-10-06 (Lázaro): si la segunda está en `datos/en_espera/`, empaqueta con AVISO y esa carpeta no viaja en el ZIP; si no está en ningún lado, sigue siendo ERROR; (c) lo que ya exista en `resultados/` de Juguete, Tequila, Mezcal, Lavanderías, Hule y Restaurantes no se regenera y el Word lo seguiría viendo en su menú; no entregar esos indicadores CE ni sus Word. La parte MIP de esas industrias (MIP18 + Parametros) no depende de esta base y no está afectada.
- [ ] 9.14 Mapa de encadenamientos (2026-09-15): la tutora pidió que el Word lo contenga y el EQUIPO WORD lo genera desde `reporte_mip.py` (rama `word-mapa-encadenamientos`). Preguntar a la responsable si el esquema le sirve tal cual o prefiere su propia ilustración; en ese caso habría que acordar con el EQUIPO EXCEL un PNG en `graficas/` (prompt 02) que el Word insertaría en lugar del suyo. Relacionado con 9.6: en la maqueta el mapa dice 43.8 % / 56.3 % y el Word usa el bloque D de Demandas (41.7 % / 58.3 %), igual que la sección 7. 2026-09-24: a petición de la responsable, la columna derecha quedó en dos bloques separados, CLIENTES (porcentaje de la demanda intermedia, con "Demanda intermedia: X% de la producción" en el encabezado) y DEMANDA FINAL (rosa, porcentaje de la demanda final, con "Y% de la producción"), para que no se lean como una sola lista que suma 100; mostrarle así el mapa.
- [x] 9.15 RESUELTO el 2026-10-22: (a) el prompt 04, sección 3, punto 1, ya lista las quince hojas en su orden ("lista vigente desde el 25 sep 2026"), comprobado el 22 oct; (b) resuelto el 29 sep con E1 (9.22 t). Texto original: Auditoría independiente (2026-09-17, EQUIPO WORD): se ejecutó el prompt 04 sobre las 6 industrias de 02NOV25 (recálculo celda por celda desde `MIP18Completa.xlsx` con lector propio, sin usar `motores/`): 2 959 celdas, 0 hallazgos, APROBADO CON OBSERVACIONES; el reporte queda en `resultados/AUDITORIA.md` (no se versiona). Confirma que 'Servicios' = 48-49, 51 a 81 y 93 (sin el 22) reproduce exacto la maqueta y `Componentes_VBP_Cerv.xlsx`, y que con el 22 y sin el 93 no; con eso se puede cerrar 9.3. Decisión (2026-09-18): NO se versiona un programa de auditoría (la rama `auditoria-independiente` y su PR #10 se cerraron sin fusionar y se conservan por si se retoma); la auditoría se corre con el prompt 04 cada vez que se pida. Pendientes que deja: (a) el prompt 04, sección 3, lista diez hojas y el Excel trae trece desde Comparativos; (b) el porcentaje "El X% … proviene de las siguientes actividades" del Word era una suma que hacía `reporte_mip.py` (cuatro primeros de InsTot). DECIDIDO (2026-09-28, reunión con Alejandro): el Word no hace ningún cálculo; la etapa 1 escribe la cifra en InsTot (contrato en 5.1) y el Word ya la lee de ahí. Falta que el EQUIPO EXCEL la escriba (9.22 t).
- [x] 9.16 CERRADO el 2026-10-22 (EQUIPO EXCEL): no se optimiza en esta ronda. La medición queda como referencia por si la corrida se vuelve lenta con las series del INEGI y las clases. Texto original: Revisión de optimización (EQUIPO WORD, 2026-09-17), medida con cProfile sobre las 6 industrias de 02NOV25: `ejecutar.py` opción 3 tarda 9.3 s y `reporte_mip.py` 9.7 s con 17 Excel (0.3 s por Word). De los 9.3 s, 5.6 s son leer las 12 hojas de MIP18Completa.xlsx (5.0 s solo las tres de Clase) en `motores/lector_mip.py`, una vez por nivel; 3.4 s son los 12 Excel CE por industria (`generar_indicadores_SELECTOR.py`: 1.5 s de estilos por celda y 0.8 s de `validate_workbooks`, que vuelve a abrir los 12 archivos recién escritos). Para el EQUIPO EXCEL, si lo considera útil: (a) caché en disco de las hojas ya leídas (pickle en una carpeta ignorada por git, invalidada por tamaño y fecha del archivo MIP): la prueba fuera del repo pasa de 5.6 s a 0.05 s y ocupa 8 MB; (b) validar los libros CE en memoria antes de guardarlos en vez de reabrirlos. El resto no vale la pena tocarlo. En el Word no hay nada que optimizar.
- [x] 9.18 RESUELTO (2026-09-24). **Las gráficas de todas las industrias se pisaban.** La opción 2 de `ejecutar.py` escribía los 15 Excel en `resultados/MIP_por_industria/` y todos compartían una sola carpeta `graficas/`. Como los PNG llevan nombre fijo (proveedores.png, origen.png…), cada industria borraba los de la anterior y solo sobrevivían los de la última procesada: el Word los insertaba en los reportes de TODAS. Comprobado en el Word de cerveza, que mostraba los proveedores de autotransporte de carga. Existía desde que se introdujeron los PNG (2026-09-17); la opción 3 nunca lo tuvo porque ya daba una carpeta por industria. Arreglado por el EQUIPO WORD con autorización expresa del dueño del repo para tocar `ejecutar.py` (archivo del EQUIPO EXCEL): (a) la opción 2 crea `resultados/MIP_por_industria/<industria>/` con su Excel y su `graficas/` dentro, y retira al empezar lo que corridas anteriores dejaron suelto; (b) `reporte_mip.py` busca los Excel también en esas carpetas y, si encuentra una `graficas/` compartida por varios Excel, NO inserta esos PNG: usa sus dibujos propios con los datos correctos, lo anota bajo la fuente y lo explica en consola. AVISO AL EQUIPO EXCEL: revisar el cambio de `ejecutar.py` (una función nueva `_limpiar_mip_plana` y tres líneas en `correr_mip_lote`); `motores/` no se tocó. Los Word anteriores a esta fecha traen gráficas de otra industria y no son entregables.
- [ ] 9.19 Reporte Word de Censos Económicos (2026-09-24, EQUIPO WORD). Los 12 indicadores CE existen desde hace meses solo como Excel; nadie los ha llevado a un documento. Se redactó un BORRADOR de propuesta en `prompts/05_Reporte_Word_Censos.md` (v0.1) para llevarlo a la reunión: siete secciones a partir de los 12 indicadores, tomadas de los capítulos que el INEGI hace con Censos en `prompts/referencias/TextilConfPublicado.pdf` (páginas 25 a 32, justo después del capítulo de cadenas de valor que ya replicamos), más la tabla de anclajes de las hojas que hoy escriben los Excel CE. No hay nada programado: primero tiene que aprobarse la estructura. Sus pendientes son C-1 a C-7 al final de ese archivo; los principales: si existe una maqueta del capítulo, qué indicadores entran, si es un Word aparte o un capítulo del actual, y si se fijan los anclajes de los Excel CE como contrato con el EQUIPO EXCEL (equivalente de la sección 5.1 para Censos). DECIDIDO el 2026-09-29 (dueño del repo, con información de la responsable): C-1, sí hay maqueta del capítulo de Censos, pendiente de traer a `prompts/referencias/`; mandará sobre el borrador como la del MIP; C-2, entran los 12 indicadores; C-3, un solo Word por industria, el capítulo va en el documento de cadenas de valor y lo genera `reporte_mip.py`. Ese mismo día llegó la maqueta, `documentos/Maqueta Cemento26.docx` ("Conociendo la industria del cemento", documento completo de unos diez capítulos), y resolvió C-4 (seis estratos agrupados en cuatro tamaños), C-5 (Censos Económicos 2024; cifras idénticas a las de los Excel de cemento) y C-8 (informalidad: hasta 5 personas). ALCANCE: la maqueta se irá generando poco a poco y ahora toca el capítulo de Censos con los 12 indicadores; los capítulos con otras fuentes no entran. PENDIENTE, NO AHORA: evolución de unidades económicas 2003-2025, mujeres frente a otros sectores y su evolución, puestos de trabajo y remuneraciones. ADVERTENCIAS GUARDADAS para comentar más adelante (prompt 05): el indicador 08 mal leído en la maqueta, el desglose por clase SCIAN (P-7, también afecta al capítulo de MIP) y un `#DIV/0!` escrito como dato en un Excel CE (para Alejandro, E4). Siguen abiertos C-6 y C-7. v0.4 (29 sep): estructura según la maqueta y petición al EQUIPO EXCEL (9.25); nuevos C-9 (oraciones comparativas de la maqueta, que el Word no puede escribir por 5.4) y C-10 (rangos de tamaño fuera de la manufactura).
- [x] 9.20 RESUELTO (2026-09-27): `probar_comparativos.py` se borró por decisión del dueño del repo (estaba obsoleto) y `prueba_bloque_a.py` se conserva en `pruebas/`, documentado. Origen del pendiente (2026-09-24): `probar_comparativos.py` (Alejandro, 11 sep) y `prueba_bloque_a.py` (Alejandro, 17 sep) quedaron sueltos en la raíz del repositorio, aunque sus propios encabezados decían que no debían subirse: se fueron pegados a los commits de Comparativos. Se movieron a `pruebas/` con un `LEEME.md` que explica de dónde salen y qué dan hoy; solo se corrigió la ruta a la raíz, su lógica no se tocó. No viajan en la entrega (`empaquetar.py` usa listas fijas y `pruebas/` no está en ellas). AL CORRERLOS HOY: `prueba_bloque_a.py` da 5 de 5; `probar_comparativos.py` da 4 de 5 y marca Servicios como NO, pero **el motor está bien y el script obsoleto**: el script trae su propia copia de las agrupaciones, con el sector 22 y sin el 93, justo la combinación que la auditoría de 9.15 descartó. DECIDE EL EQUIPO EXCEL, que es su dueño: (a) borrarlos, porque el pendiente 9.3 que respondían ya está cerrado, o (b) conservarlos quitándoles las constantes duplicadas para que importen las del motor y no puedan volver a contradecirlo.
- [ ] 9.21 Lectura de los porcentajes del mapa (2026-09-25, EQUIPO WORD, rama `word-mapa-cierra-100`). El mapa mezclaba tres bases y ninguna columna cerraba en 100 en pantalla porque se listaba el Top 10 sin la fila Resto: los proveedores visibles sumaban entre 62 % (Chocolate) y 88 % (TextilConfecc). Corregido en el dibujo, sin tocar cálculos: cada bloque muestra su Resto y una línea Total con la suma real, la base de cada bloque se dice en lenguaje llano ('De cada 100 pesos de insumos'), el resumen central se queda solo con insumos y valor agregado, y una nota al pie advierte que los bloques no se comparan entre sí. Pendiente de equipo: decidir con la tutora si además se pasa todo a una sola base (% del valor de la producción), que obligaría a calcular en la etapa 1; el intento anterior (rama `mapa-una-base`, PR #21) se cerró sin fusionar.
- [ ] 9.22 ORIGEN DE LOS DATOS, parte del EQUIPO EXCEL (acuerdo con la tutora, 2026-09-28; el mapa está en la sección 11). El EQUIPO WORD ya documentó su etapa (`reporte_mip.py`, prompts 03 y 05, 7.2 del 04) y NO tocó `motores/`, `ejecutar.py` ni los prompts 01 y 02. Revisión hecha el 28 sep 2026 leyendo el código; queda para Alejandro confirmarla y dejarla escrita en sus archivos:
  - MIP, documentación: (a) la hoja Validacion no dice la unidad (millones de pesos a precios básicos, 2018) ni de qué fila o columna de la MIP sale cada hoja (UETONI, B.1bV, CP, CG, P.51b, P.52, P.6), ni escribe las cifras del agregado de industria; (b) el prompt 01 justifica el ajuste de comercio, la matriz Doméstica y VBP = Insumos + VAB como "validado contra la referencia": falta la razón económica (propuesta en la sección 11.3); (c) `comparativos.py` dice en su cabecera que el bloque A está PENDIENTE y ya está hecho; (d) el prompt 02 describe proveedores, origen y clientes como tablas y el código dibuja barras; lista 10 hojas y hay 15; `_tabla`, `ENCABEZADO_INSUMOS` y `ENCABEZADO_CLIENTES` de `graficas_png.py` ya no se usan.
  - MIP, decisiones que hay que justificar o corregir: (e) CERRADO el 2026-10-19 por E10 (rótulo "Consumo privado y de gobierno" desde el 4 oct 2026). Texto original: (e) "Consumo Privado" en Demandas es CP + CG (incluye gobierno) y el rótulo no lo dice (ver 9.23); (f) CERRADO el 2026-10-20 (rama `alejandro/9-22f-ya0`): YA0 vale 0 en las 12 hojas de la MIP 2018 y P.7 solo existe en las hojas Total; documentado en el prompt 01 (Demandas) y en `componentes_df`. Texto original: YA0 (discrepancia estadística) se descarta sin mencionarlo: hoy vale 0; (g) Origen escribe 0.0 para un proveedor sin desglose y el prompt 01 pide celda vacía; (h) el agregado de industria suma las compras entre sus propias unidades (3363 como proveedor de 3361) sin consolidarlas: es una decisión económica y hay que decir cuál se toma; (i) Comparativos bloque A compara la industria SIN comercio contra agregados CON comercio (ratificado por la tutora, falta la razón); (j) la fila de la industria en Comparativos se llama como su primera unidad ("Fabricación de automóviles y camiones") aunque sume las tres ramas; (k) Demandas y VAB escriben el "Agregado de industria" aunque haya una sola unidad (en Cerveza sale duplicado); (l) CERRADO el 2026-10-21 (PR #50, `4b2a3a0`): el traslape es intencional por indicación de la responsable (README, "Clase 325411"); cada industria se calcula por separado y `catalogo_industrias.py` lo dice junto al código. Texto original: (l) la clase 325411 está en química y en farmacéutica; (m) CERRADO el 2026-10-21 (rama `alejandro/9-22m-completo`; una primera parte, `7e1cd28`, entró con el PR #50): en las cuatro hojas Doméstica UPPB = DI + DF, DF = suma de componentes y DI = suma del bloque SCIAN (20/78/263/834 filas, tolerancia 0.01, comprobado el 2026-10-20), así que la lectura por posición de UPPB y DI es correcta; en cada corrida la vigila el bloque B de Demandas. Documentado en `lector_mip.py` y en el prompt 01 (Demandas). Texto original: (m) en el lector, DomésticaClase trae sus encabezados en la fila de códigos y DomésticaRama/Clase rotulan "a Total" el total de DF: hoy no altera cifras, pero es frágil.
  - Censos: (n) el mapa de columnas `C` del motor no dice letra, encabezado real, unidad ni significado (la tabla ya está en el prompt 05, "Origen de cada indicador"); (o) justificar en el código los denominadores del 03 (D y no AE), 06 (UE que sí usan tecnología), 07 (UE con financiamiento), 11 (N y no D, sin validar); (p) el 05 calcula la informalidad solo sobre las micro de hasta 5 personas y nada lo dice (C-8 del prompt 05); (q) las celdas vacías se toman como 0 sin aviso; (r) si a una parte de una industria integrada le falta un estrato, `sumar_bloques` da una suma parcial sin aviso; (s) ningún Excel CE, salvo el 12, trae la línea de fuente; `VALIDACION_FORMULAS.docx` dice "validación correcta" pero solo cuenta fórmulas, no coteja cifras; la docstring de `procesar_industria` dice 11 Excel y son 12.
  - Nuevo (2026-09-28): (t) escribir en InsTot la fila "Principales proveedores (suma de los cuatro primeros)" de cada bloque (contrato en 5.1); hasta entonces la sección 2 de los Word sale con [PENDIENTE]. RESUELTO (t) el 29 sep 2026 (E1, rama `alejandro/e1-campos-5-4`): se suman los cuatro primeros % ya redondeados, igual que el Resto; Cerveza da 67.7 como la maqueta y la sección 2 del Word ya sale sin [PENDIENTE].
  - Avance al 1 oct 2026 (PR #29 y rama `correccion-e2`, ver bitácora): atendidos (a), (b), (c), (g), (j) y (k); (d) en parte; (i) documentada, falta la razón de la responsable. Siguen abiertos (e), (f), (h), (l), (m) y los de Censos, (n) a (s).
  - Avance al 2 oct 2026 (rama `alejandro/cierre-comparativos`): (a) completado para Comparativos: Validacion lista las hojas de nivel Sector y, en su sección 3b, las cifras en millones de pesos y los códigos SCIAN de las cinco filas de los dos bloques (con ellas se reproducen a mano los 10 porcentajes de Cerveza); (i) sigue pendiente con la responsable, y la sección 3b deja visible su efecto (Cerveza: insumos de 52 673.3 millones sin comercio en el bloque A y de 57 081.3 originales en el B); (j) revisada por Alejandro con datos reales.
  - Avance al 2 oct 2026 (rama `alejandro/censos-e3-e4`): Censos (n) a (s) atendidos. (n) el mapa `C` documenta letra, encabezado, unidad y significado; (o) quedaron documentados y comprobados los denominadores 03, 06, 07 y 11, incluida la columna N del 11; (p) el 05 explicita que la informalidad corresponde a micro de hasta 5 personas; (q) `verificar_ce` avisa las celdas vacías de la base leídas como 0; (r) una industria integrada usa un solo bloque agregado por pestaña y no se integra si ese total no cuadra con la suma de UE y personal de sus partes; (s) cada Excel CE incluye hoja `Fuente`, `VALIDACION_FORMULAS.docx` reporta controles, errores y avisos reales, y la documentación indica 12 Excel.
  - Avance al 5 oct 2026 (E7, rama `alejandro/e7-codigo-rector`): para las 7 industrias con
    rector documentado, el agregado de InsTot, Origen, Demandas, Clientes y VAB y la fila de
    industria de Comparativos usan directamente el rector; los códigos subordinados se
    conservan como desglose. Sin rector documentado se conserva la suma de absolutos. Esto
    decide (h) para E7 sin inventar rectores adicionales. La comparación antes/después se
    conserva como evidencia técnica y no es condición de integración.
  - Avance al 22 oct 2026 (rama `alejandro/plan-cierres`, delegación de la tutora): (h)
    CERRADO. Sin rector, el agregado suma las compras entre sus propias unidades y no las
    consolida. Razón: la maqueta VF de Calzado publica a la rama como proveedora de sí misma
    (3162, 19.2 % de sus insumos, p. 22) y la publicación del INEGI de textil y confección
    hace lo mismo (`prompts/referencias/TextilConfPublicado.pdf`, p. 16); consolidar quitaría
    un flujo que es parte de la cadena. Con rector (E7) la MIP ya publica la cifra de la rama.
    (i) CERRADO con esta razón económica: "Comparativos, bloque A: la industria se presenta con
    sus insumos sin el comercio proveedor (los mismos de la hoja Origen), para que su porcentaje
    de integración nacional sea una sola cifra en todo el documento: el 64.4 % de Calzado que
    publican la sección 3 y la maqueta VF (p. 28). El comercio se excluye porque en la matriz la
    compra al comercio registra el margen de distribución y no la actividad que produce el
    insumo. Los cuatro referentes se calculan con los valores originales de la MIP, como
    agregados de referencia tal como la MIP los publica; así se reproduce la maqueta (auditoría
    9.15) y lo ratificó la tutora. Limitación: las bases no son homogéneas. En Calzado el margen
    de comercio es 100 % nacional (3 645.8 mdp): con comercio la industria tendría 68.2 %
    nacional en lugar de 64.4 %. La comparación sirve para la dirección (mayor o menor), no para
    medir la diferencia en puntos; en Calzado la dirección no cambia (mayor que manufactureras
    51.3 y economía nacional 61.8; menor que comercios 74.2 y servicios 77.4)." Comprobado el
    22 oct con las funciones del motor, en solo lectura, sobre la corrida de ese día: con
    comercio la dirección frente a los cuatro agregados no cambia en ninguna de las seis
    industrias (porcentaje nacional sin y con comercio: Automotriz 38.3 y 46.6; Calzado 64.4 y
    68.2; Cemento 87.8 y 89.3; Cerveza 67.2 y 69.7; Chocolate 63.0 y 66.3; TextilConfecc 55.5 y
    58.7). El mismo texto está en el prompt 02, "Criterio metodológico del bloque A".
    Queda abierta solo (d) en parte, que va en un PR aparte del EQUIPO EXCEL.
- [ ] 9.23 Textos del Word con contenido económico a revisar (EQUIPO WORD, 2026-09-28). CAMBIO 2026-10-03: el rótulo pasa a "Consumo privado y de gobierno" en Excel y Word (tareas E10 y W7); lo que sigue es la historia. RESUELTO en la reunión del 28 sep: el Word dice "consumo privado", como el rótulo del Excel, sin "de los hogares" (ya aplicado). La oración de la sección 7 NO mezcla bases: "esta se distribuyó en X% … y Y% …" se refiere a la demanda final y X, Y son % de la demanda final (bloque D); solo deja fuera FBKF y VarExist, que en Cerveza suman −0.1. Queda para la responsable: (a) la definición fija de la sección 7 ("el consumo que realizan las familias de manera directa en los hogares", de la maqueta) sigue diciendo "hogares": ¿se conserva o se ajusta?; (b) la sección 6 dice que la demanda final va "directamente al consumidor", pero también incluye exportaciones, inversión y variación de existencias. Relacionado con 9.6.
- [x] 9.24 Cálculos que todavía hace el Word (EQUIPO WORD, 2026-09-28). RESUELTO el 1 oct 2026 con E1 (PR #28) y W2 (rama `word-sin-calculos`): el Word lee los siete campos de la 5.4 y ya no suma, no ordena ni compara; (c) y (d) quedan como reglas de redacción contra el valor escrito (100.0 y 0.0), como dice la 5.4. DECIDIDO el 28 sep: el Word no hará ninguno; los campos que los reemplazan son el contrato 5.4, tareas E1 y W2 de la 6.1. Con la decisión de que el Word no calcula nada (9.15 b), quedan: (a) mapa de encadenamientos: el "Resto" de proveedores y clientes suma las filas 7 a 10 al Resto del Excel, y la línea "Total" de cada bloque suma lo dibujado (9.21); (b) oraciones comparativas de las secciones 4 y 5: el Word compara con > y < la industria contra los cuatro agregados de Comparativos; (c) sección 3: el Word elige los tres proveedores destacados (bienes antes que servicios, sin 5613) y decide "100%" con el umbral 99.95; (d) sección 7: "en su totalidad" con el umbral 0.05. Solo (a) produce cifras nuevas. Propuesta: que la etapa 1 escriba en InsTot y Clientes un "Top 6 + Resto" para el mapa con su total, y en Comparativos una columna "Comparación" (mayor/menor/igual); decidir con Alejandro si (c) y (d) también pasan a la etapa 1 o se aceptan como reglas de redacción.
- [x] 9.25 RESUELTO (2026-10-20): (a)-(e) con E4 (2 oct, rama `alejandro/censos-e3-e4`; (b) y (d) en PR #33) y (f) con E11/W8 (19 oct, sección 5.6). Comprobado el 2026-10-20: 12 PNG en `Indicadores_CE/graficas/` y Word sin avisos en las 6 industrias. Historia: Petición del EQUIPO WORD al EQUIPO EXCEL para el capítulo de Censos (2026-09-29, C-6 del prompt 05). Detalle en el prompt 05, "Lo que el Word necesita del Excel de Censos": (a) fijar como contrato las hojas finales de los 12 Excel CE tal como están hoy; (b) doce PNG, uno por indicador, en `Indicadores_CE/graficas/` (`ce01_tamano.png` … `ce12_informales_sexo.png`) con el aspecto de la maqueta y los requisitos de 5.3; (c) columna `Nivel` que marque el agregado en la hoja Tablas del 09, que hoy está ordenada por participación; (d) celda vacía en lugar del texto `#DIV/0!` (82 celdas en cemento, indicadores 02, 03, 04, 06, 07, 08, 10 y 11); (e) los mismos rótulos de estrato en los 12 archivos (08, 06 y 07 hoy difieren); (f) los campos de las oraciones comparativas, solo si C-9 decide que las escribe el programa. Responde el EQUIPO EXCEL (E4). 2026-10-03: (b) y (d) atendidos con el PR #33 (12 PNG; cero `#DIV/0!` en los 72 Excel CE); (f) queda como tarea E11.
- [ ] 9.26 Orden de la terna de la sección 3 (EQUIPO WORD, 2026-10-01). Con W2 el Word ya no ordena: cita los tres proveedores con "Sí" en Destacado en el orden de la tabla de Origen (por valor de compra). Antes los ordenaba por Nacional %, de mayor a menor. Mismos tres proveedores y mismas cifras; cambia el orden en cinco de las seis industrias (en Cerveza: vidrio 93.4, envases metálicos 90.0 y cebada 100.0). Si el equipo o la responsable prefieren el orden por contenido nacional, que la etapa 1 escriba el orden en la columna Destacado ("1", "2", "3" en lugar de "Sí") y el Word lo sigue; es un cambio de contrato de la 5.4.
- [ ] 9.27 Petición del EQUIPO EXCEL al EQUIPO WORD (2026-10-02, rama `alejandro/cierre-comparativos`): (a) confirmar que `nombre_en_comparativos` de `motores/mip_por_industria.py` da el mismo texto que `nombre_limpio` de `reporte_mip.py` en las 15 industrias, para que la fila de la industria en las gráficas de Comparativos y la prosa del Word digan lo mismo; (b) confirmar que el lector del Word en la hoja Validacion busca exactamente la fila "Industria" de la sección 1: la nueva sección 3b agrega filas con rótulos "Comparativos — <concepto>" (con ese prefijo, ninguna empieza con "Industria"). No hay cambio de contrato: Comparativos y sus anclajes de 5.2 y 5.4 no se movieron.
- [x] 9.28 RESUELTO el 2026-10-22 (delegación, regla 3, decisión del equipo): Cemento se publica con la base tal cual (el indicador 07 del agregado dice 0.0 %) y no se corrige ni se suman las clases. La nota existe: `verificar_ce` lo informa en cada corrida como aviso de datos ("el agregado dice 0 y la suma de los demás bloques da 1. Se publica lo que dice el agregado"), en consola, en `registro.txt` y en `VALIDACION_FORMULAS.docx` ("La anomalía ya está en la base del INEGI. Se informa; no se corrige."). Razón: corregir sería poner una cifra que el INEGI no publica. A la tutora solo se le informa (Preguntas del 22 oct, sección D). Texto original: ADVERTENCIA DE DATOS CE (tutora, 2026-10-02): Cemento, estrato "De 251 y más", columna AS "Emisión de títulos de deuda": el agregado de la rama 3273 trae 0, pero la clase 327310 trae 1. El programa conserva la base y no corrige ni sustituye la cifra. Impacto: el indicador 07 del agregado publica 0.0 %; al sumar las clases sería 16.7 %. Llevar la inconsistencia a la tutora.
- [x] 9.29 RESUELTO el 2026-10-22 (C1, PR #54, f998a66; delegación, regla 1): las hojas finales de Censos usan el ROUND de Excel (mitad hacia arriba), la misma regla que sus fórmulas. Evidencia: la maqueta VF publica el valor de ROUND de Excel en los 4 casos de Calzado que difieren (06, 3162, De 51 a 250: 6.3, p. 53; 07, 316211, Proveedores, Hasta 2: 6.3, p. 69; 03, 316219, 3 a 5: 2.3, p. 61; 11, 316219, 3 a 5: 1.3, p. 88). Cambiaron 18 celdas finales (Calzado 4, Cemento 2, Textil 1, Automotriz 6, Chocolate 5). Corrida del 22 oct desde main: 0 avisos de redondeo. Texto original: REDONDEO CE (decisión pendiente, 2026-10-02): las hojas finales se escriben hoy con `round()` de Python, mientras las hojas de cálculo usan `ROUND` de Excel. En la corrida real de las seis industrias hay 18 porcentajes que difieren en 0.1 por la regla de desempate (ejemplo: 10/32 = 31.25 → 31.2 en Python y 31.3 en Excel). `verificar_ce` los reporta como avisos, no como errores. Acordar con Lázaro/tutora qué regla debe ser la publicada antes de cambiar el cálculo.
- [x] 9.30 Consola legible en `ejecutar.py` (2026-10-12). RESUELTO el mismo día: E12 hecha por Lázaro en `ejecutar.py` con acuerdo de Alejandro (detalle en 6.2 y bitácora). Queda a criterio del EQUIPO EXCEL pasar también a `consola.py` los mensajes de `motores/` (`[CE VERIF]`, `[CE PNG]`, "cargando matrices", `AVISO DATOS`).
- [ ] 9.36 CSV DE REFERENCIA (tutora, 2026-10-15): la misma tarde llegaron sus seis CSV de Cerveza (`ClientesCerv`, `DemandasCerv`, `VABCerv`, `InsumTotCerv`, `InsumosNacioanlesImportadosCerv`, `ImpactosCerv`): son las tablas del Word, una por gráfica, solo el agregado, con título editorial. `exportar_csv.py` las reproduce en `resultados/<Industria>/CSV/maqueta/` con los lectores de `reporte_mip.py`; todas las cifras coinciden salvo Top 14 contra Top 10 (9.4), tres contra cinco conceptos en VAB y la fila Resto de nacional/importado (E9). Falta que la tutora revise `resultados/Cerveza/CSV/maqueta/` (prompt 06, CSV-1), diga de dónde sale `ImpactosCerv.csv` (CSV-2; el 16 oct 2026 se identificó el origen del total, ver 9.40), decida los rótulos de las filas Total (CSV-3, ligado a 9.5) y confirme el recorte de Censos en `maqueta/` (CSV-7, resuelto el mismo día: los doce indicadores entran con lo que dibuja cada gráfica).
- [x] 9.37 RESUELTO el 2026-10-19 (E13, hoja `Importancia_clases` del Excel 01, sección 5.6; `ImportanciaClases_<Ind>.csv` en `maqueta/`; las 15 cifras de Calzado iguales al ejemplo de la tutora). TABLA "IMPORTANCIA DE LAS CLASES" (EQUIPO EXCEL, tarea propuesta E13, 2026-10-15): el prompt específico de la tutora ("Hoja 3") pide la tabla Clase | Unidades económicas | Producción bruta | Personal ocupado en porcentaje de la rama. No existe en ningún Excel; sus cifras son la participación de cada clase en el total de `Rama_y_clases_detectadas` (01): 3813/9123 = 41.8, 51092.2/68786.0 = 74.3, 74736/117425 = 63.6 para 316211, idénticas al ejemplo de la tutora. `exportar_csv.py` no la calcula (presentación no calcula): hace falta una hoja final nueva en el 01 (o un Excel 13) con su origen en el prompt 05; en cuanto exista, se exporta sola (agregar su nombre de hoja a `HOJAS_CE` si no es uno de los cinco actuales).
- [x] 9.38 RESUELTO el 2026-10-20 por Alejandro (commit cad07ac en `alejandro/e7-codigo-rector`): `CSV/` no entra al PAQUETE; los CSV se entregan aparte con `exportar_csv.py`. CSV Y PAQUETE ZIP (EQUIPO EXCEL, 2026-10-15): `zip_paquete` de `ejecutar.py` mete todo lo que hay en la carpeta de la industria; una carpeta `CSV/` de una corrida anterior entraría al ZIP con cifras viejas. Opciones: borrar `CSV/` al empezar la industria, o llamar a `exportar_csv.py` al final de la corrida para que los CSV entren actualizados. Decide el EQUIPO EXCEL; el EQUIPO WORD adapta lo que haga falta.
- [ ] 9.39 ARCHIVOS COMPARTIDOS (W5): agregar `python3 exportar_csv.py` a `LEEME.txt`, `README.md`, `empaquetar.py` (que el ZIP de entrega incluya el programa) y al manual, en el PR aparte de archivos compartidos. 4 nov 2026: hecho en `LEEME.txt`, `README.md` y `empaquetar.py`, junto con `ejecutar_series.py` (rama `compartidos-zip-series-csv`); falta solo el manual .docx.
- [x] 9.40 CERRADO el 2026-10-22 (delegación, regla 1): no se hace la hoja Impactos, porque la maqueta VF de Calzado no trae tabla de actividades impactadas por sector en cadenas de valor (p. 21 a 43). Si la tutora la pide después, se reabre con su regla. Texto original: HOJA "IMPACTOS" (EQUIPO EXCEL y tutora, 2026-10-16): los CSV "03 impactos" de la tutora (Cerveza y Calzado, rama y clases) cuentan actividades proveedoras por sector. Su total coincide EXACTO con el número de proveedores con compra positiva en la matriz Total de la MIP (3162: 118; 316211: 206; 316212: 169; 316213: 170) y el sector primario también, pero su reparto secundario / terciario no se reproduce con ninguna agrupación SCIAN (rama: ella 2 / 12 / 104; la MIP 2 / 56 / 60 con 11 = primario, 21 a 33 = secundario, 43 en adelante = comercio y servicios). Preguntarle su regla; si se adopta, es una hoja nueva de la etapa 1 con su origen en el prompt 01 (el exportador no calcula). Detalle en el prompt 06, comparación de Calzado.
- [ ] 9.41 TABLAS POR CLASE EN `maqueta/` (tutora y responsable, 2026-10-16): la tutora entrega cada tabla también por clase (bloques lado a lado, con la clave de cada clase). El programa las tiene solo en `hojas_excel/`. Depende de la decisión 3 del 3 oct (páginas por unidad); si se quiere, es presentación (CSV-9 del prompt 06).
- [ ] 9.42 CLAVE SCIAN EN INDUSTRIAS SIN RECTOR (EQUIPO EXCEL, 2026-10-16): automotriz, chocolate, juguetes, química y textil tienen varias unidades y ningún rector en el catálogo; sus Validacion llevan las filas "Código rector" / "Nombre rector" / "Nivel rector" vacías, y el Word y los CSV van sin clave con aviso. Decidir si se documenta un rector cuando exista en la MIP (como se hizo con 3162, 3273, 23, 3254, 3262, 722, 492) o si esas industrias se identifican solo por el nombre editorial (CSV-8 del prompt 06). 2026-10-22: PARTE DE CÓDIGO RESUELTA (C2, PR #55, 1fcbc9b): el aviso de industria sin rector se escribe como AVISO en Validacion y `ejecutar.py` lo cuenta como aviso, no como error ("0 errores, 1 avisos" en TextilConfecc, Automotriz y Chocolate en la corrida del 22 oct). Sigue abierta la decisión documental.
- [ ] 9.43 CRITERIOS DE LAS ORACIONES COMPARATIVAS DE CENSOS (tutora; anotado 2026-10-19). En la reunión del 19 oct 2026 Lázaro y Alejandro revisaron y aceptaron los criterios con los que la etapa 1 decide las ocho oraciones (prompt 05, "Oraciones comparativas: hoja Oraciones"; sección 5.6): concentración = estratos por producción hasta 50 % acumulado de producción y de personal; tendencia = cada estrato contra el anterior, con una sola excepción permitida; tecnología más utilizada = fila mayor del 06; ventas por internet = estratos con % estrictamente mayor que el promedio simple de los estratos con dato (desde el 22 oct, C7a; antes: superar el Total y duplicarlo); fuentes principales = las dos mayores del 07; sexo = estratos con Mujeres < Hombres. FALTA que la tutora los revise; si cambia un umbral, se ajusta la constante del motor (`UMBRAL_CONCENTRACION`, `N_FUENTES`) y el prompt 05, sin tocar el Word. Verificar también, abriendo el Word, que las secciones 1 a 4, 6, 7, 10 y 11 del capítulo de Censos siguen cabiendo en su página ahora que la oración ocupa hasta tres renglones en lugar del marcador de uno. 2026-10-22: VENTAS POR INTERNET RESUELTA (C7a, PR #64, rama `alejandro/9-43-ventas-casa`, 37bc326; delegación, regla 1). Regla nueva: estratos con % estrictamente mayor que el promedio simple de los % de los estratos con dato, sin el Total; se retira `FACTOR_VENTAS`. Razón: el Total pondera por unidades económicas y lo dominan las micro; el promedio simple compara cada estrato con el estrato típico. Evidencia: rama 3162, promedio 14.15, quedan De 51 a 250 (24.2) y De 251 y más (43.4), las medianas y grandes de la maqueta VF (p. 59); también 316213 (medianas y grandes) y 316219 (De 6 a 10 y De 11 a 50). Las otras siete oraciones de la rama 3162 coinciden con la maqueta VF (comparación del 21 oct). Siguen abiertas las variantes por clase (C-A, E20), el prompt 05 (l. 141 menciona `FACTOR_VENTAS`; lo actualiza el EQUIPO WORD) y la revisión de que cada sección quepa en su página.
- [ ] 9.17 Preguntas para la responsable (reunión pendiente; anotado 2026-09-18 por el EQUIPO WORD). Llevarlas juntas:
  1. Gráficas del Word: ¿tablas lisas y pastel plano como en la maqueta (lo que hoy exportan los PNG), o prefiere las barras horizontales que dibujaba el Word? Paleta: azul #94DCF8 y rosa #E49EDD en encabezados, pasteles azul/naranja, columnas #BDD7EE/#F8CBAD (P-5 del prompt 02).
  2. Mapa de encadenamientos: en la maqueta el mapa dice Consumo privado 43.8 % y Exportaciones 56.3 %, pero el texto y la gráfica dicen 41.7 % y 58.3 %; el Word usa el bloque D de Demandas (41.7 / 58.3). ¿Cuál va? (9.6)
  3. Nombres de industria: ¿acepta los adaptativos ("la industria Calzado", "la industria de elaboración de cerveza") o quiere un nombre pulido por industria, que tendría que venir de la etapa 1? (9.8, P-2, P-8)
  4. ¿Le sirve el mapa de encadenamientos como esquema de tres columnas que dibuja el Word, o prefiere su propia ilustración? (9.14)
  5. ¿Una subsección por unidad SCIAN además de la síntesis agregada, o solo el agregado como hoy? (P-3, P-7)
  6. ¿Página final "Nota metodológica y fuente" tomada de Validacion? ¿Se renombra el archivo Word, que hoy conserva "estilo_Automotriz"? (P-9)
  7. Clientes: la maqueta muestra Top 14 + Resto y el programa Top 10 + Resto; ¿cuál se queda? (9.4)
  8. Origen: la maqueta llama "Total" a lo que el programa llama "Total ajustado (sin comercio)"; ¿se cambia el rótulo o la nota? (9.5)
  9. Base 6_Industrias: sigue en stand-by por las columnas Sí/No idénticas; ¿ya hay versión corregida? (9.13)
  10. Definición de consumo privado con "hogares" y "directamente al consumidor" en la sección 6 (9.23).

- [x] 9.44 RESUELTO el 2026-10-22: Lázaro bajó el primer IQY (tema 600917, series 3162 y 31-33, 1993 a 9999) a `datos/series/calzado/`; `pruebas/prueba_iqy.py` lo lee sin token y guarda la copia CSV; el formato queda escrito en el prompt 07, "Cómo lee un IQY el programa". Decidir con Alejandro (S-A) si las copias CSV fechadas se versionan o solo viajan en el paquete. 2026-10-25 (S-A, Alejandro): se versionan, como hasta ahora, porque son la evidencia de la cifra; la de S3 no se guarda mientras el lector quite columnas por valores iguales (prompt 07, hallazgos del 25 oct). Texto original: IQY DE MUESTRA (tutora, 2026-10-22): hace falta un IQY generado en la versión nueva del Banco de Indicadores (tema 600917) para fijar el formato de la dirección y de la tabla que devuelve.
- [ ] 9.45 DECISIONES DE LA MAQUETA FINAL PARA LA TUTORA (2026-10-22; lista única para la reunión en `documentos/Preguntas_tutora_2026-10-22.md` y .docx, sustituida el 24 nov por `documentos/Preguntas_tutora_2026-11-24.md`, que reúne las secciones 4 y 6 del documento del plan, los pendientes S del prompt 07 y los P-12 a P-18 del prompt 03): precios corrientes o constantes para participación y ranking (D-5); deflactor y regla de las remuneraciones a pesos de 2018 (D-6); genérico del INPC por industria; qué clases publican EMIM e INPP y cómo avisar las que faltan; bases de Censos por entidad, históricas, totales por sector y DENUE (D-8); fracciones arancelarias del comercio exterior (D-9); significado de las notas "COMBO" de la maqueta; redacción única de las fuentes; de dónde salen sus series de la EMIM por clase y si acepta índices construidos desde los absolutos del Banco (S-8 y S-9 del prompt 07). 2026-10-25: D-6 resuelta para las series anuales con la maqueta (S-3 del prompt 07); se agrega si las páginas anuales 75 y 90, que no dicen FIJO, se actualizan a 2025 p1 (S-11 del prompt 07). 2026-11-02 (EQUIPO WORD), EVIDENCIA PARA D-5: la gráfica de participación de la página 6 se reproduce a precios corrientes trimestre por trimestre (Calzado 1993: 1.01, 1.01, 1.19, 1.09; 2025: 0.26, 0.27, 0.30, 0.28; 4T 2025 = 0.3 %, el texto de la maqueta) y a precios de 2018 no (0.77 % en 1993); el ranking de la página 7 (S3) ya usa el valor agregado a precios corrientes y da el lugar 59. Por la regla 1 de la delegación (si la VF lo muestra, está decidido) se propone cerrar D-5: series a precios constantes, participación y ranking a precios corrientes. Lo confirma Alejandro en el PR de `word-series-pib`; detalle en `motores/series_pib.py`.
- [ ] 9.46 CONTRATO 5.7 (EQUIPO EXCEL, 2026-10-22): antes de que el Word lea el Excel de series, escribir en la sección 5 el contrato de `Series_<Industria>_Resultados.xlsx` (nombre de cada hoja, columnas Periodo/Valor/Unidad, rótulos de Oraciones, filas de Validacion) y los nombres fijos de los PNG de `Series/graficas/`.
- [ ] 9.47 CIERRES QUE TRAE LA MAQUETA DE CALZADO (2026-10-22): 9.4 queda en Top 10 + Resto en Clientes (la maqueta de Calzado lo usa así); 9.5 Origen con Top 15 y sin fila Resto; 9.36 comparativo del VAB con tres filas (manufacturas, industria, economía nacional); decisión 6 de W9 con el bloque A de Demandas (16.4 / 83.6 en Calzado). Cada equipo lo anota en su prompt cuando lo programe y marca aquí el cierre. 2026-10-22, EQUIPO EXCEL: 9.4 cerrado (arriba). Bloque A (decisión 6 de W9): propuesta del EQUIPO EXCEL, bloque A para todas, con una nota en Automotriz de que la composición de la demanda final no incluye la inversión (FBKF + VarExist = 13.5 % de la demanda final del agregado, corrida del 21 oct); así no hace falta un campo nuevo en 5.4. Pendiente de confirmar con Lázaro, junto con quién escribe la nota. 9.5 (Top 15 sin Resto) lo programa el EQUIPO EXCEL en C3. 9.36 sigue en revisión entre los equipos. 2026-10-23: el Word y los CSV ya usan el bloque A en la industria y en las clases (prompt 03 v2.10, prompt 06); FALTA del EQUIPO EXCEL el pastel `demanda_ab` de `graficas_png.py`, que todavía lee el bloque B (línea `_ultima_fila_demandas(..., r"^B\..*FBKF")`): con Calzado el texto dice 16.4 / 83.6 y el pastel 16.5 / 83.5 hasta que cambie. 2026-10-30, EQUIPO EXCEL: HECHA la parte del EQUIPO EXCEL (rama `alejandro/pastel-demanda-bloque-a`): el pastel `demanda_ab` lee el bloque A de Demandas, las mismas celdas que el texto (si un Excel viejo no lo trae, el B con aviso); en las seis industrias el pastel da las cifras del texto (Calzado 16.4 / 83.6). FALTA del EQUIPO WORD, en `reporte_mip.py`: el subtítulo "Porcentaje respecto a la producción total" (línea 934), que describe la base del bloque B; los comentarios de las líneas 909–911 y 927–928, que dicen "bloque B", y el aviso de la línea 938 ("su bloque B"). 2026-11-02, EQUIPO WORD: HECHA (rama `word-correcciones-zip`): la línea de unidades del pastel dice "Porcentaje", como la maqueta VF p. 36, y los comentarios, el aviso y el prompt 03 (v2.13) nombran el bloque A.
- [ ] 9.48 QUÉ SIGUE EN SERIES (reunión Lázaro–Alejandro, 2026-10-30; con el núcleo ya en `main`, PR #77, y la tarjeta de insumos, PR #79). EQUIPO EXCEL: (a) reescribir `alejandro/series-emim-calzado` sobre el núcleo (hoy agrega otro `motores/series_inegi.py` y choca con `main`): un solo núcleo, el escritor del Excel de series aparte, sin "Calzado" ni códigos escritos en el código, rótulos de `Oraciones` del prompt 03 (detalle en `documentos/Nota_Alejandro_series_2026-10-29.md`); (b) fusionar `alejandro/emim-xlsx-fuente` (limpia contra `main`); (c) escribir el contrato 5.7 (9.46) antes de que el Word lea; (d) fusionar o cerrar `alejandro/c3-origen` (limpia desde el 23 oct). 24 nov: se guarda sin fusionar hasta retomar la maqueta (acuerdo del 19 nov; ver 9.54); (e) que `series_inegi.py` llame `consola.tarjeta_insumo` cuando falte un IQY o un XLSX; (f) borrar en GitHub las ramas ya fusionadas. EQUIPO WORD: (g) HECHA la primera parte el 30 oct 2026 (rama `word-series-mensuales`, detalle en W-B y contrato propuesto en 5.7); falta la revisión de Alejandro y, cuando la tutora dé la fórmula, S6; (h) las once páginas del Word del prompt 03 v2.11 cuando exista el 5.7; (i) paginación del Word de Calzado. ORDEN DE FUSIÓN: emim-xlsx-fuente → series-emim-calzado reescrita → series_mensuales → páginas del Word. DECIDIDO el mismo día: el genérico del INPC por industria vive en el catálogo `motores/catalogo_industrias.py` (campo `inpc`, contrato en 6.3, DECISIÓN DEL 30 OCT); lo agrega Alejandro (tarea j) y Lázaro rebaja el IQY común del INPC con esas series. TUTORA (9.45): fórmula de la página 91, variante del INPP general, nombre del genérico por industria, clases no publicadas por la EMIM y el INPP. 2026-11-02: S1 y S2 pasan al EQUIPO WORD (reparto en 6.3, W-I hecha); al EQUIPO EXCEL le quedan S3, S7, S8, el escritor, las gráficas y `series_inegi.py` raíz. PEDIDOS al EQUIPO EXCEL por W-I: registrar en el prompt 07 `motores/series_pib.py` (fila "Programa" y tabla de series: S2 a precios corrientes), el IQY nuevo y la regla de la participación (cuatro decimales en la hoja, un decimal en la oración), y agregar sus 117 claves (734407 a 734587) al catálogo `datos/series/claves_series.xlsx`; que el escritor del Excel de series (rama `alejandro/excel-series`) escriba también las hojas S1 y S2 que devuelve `series_pib.series_pib`, como ya lo hace `pruebas/escribir_excel_series_provisional.py`.
- [ ] 9.49 PIB TRIMESTRAL DE LAS INDUSTRIAS SIN SERIE PROPIA (EQUIPO WORD, 2026-11-02; decide el equipo, y la tutora si hace falta). El PIB trimestral del INEGI llega a rama (4 dígitos) en las manufacturas y a subsector en los servicios. Sin serie propia quedan, con [PENDIENTE] y su motivo en las páginas 4 y 6: Cerveza, Tequila y Mezcal (clases 312120, 312144 y 312145; el nivel que las contiene es 3121 Industria de las bebidas), Lavanderías (8122; 812 Servicios personales) y Autotransporte (4841; 484 Autotransporte de carga). Sin participación en las manufacturas (página 6), por no ser manufactureras: Construcción, Restaurantes y Mensajería (sí tienen página 4). Las que no tienen rector (Automotriz, Textil, Chocolate, Juguetes, Química) esperan a 9.42. Opciones: (a) dejarlas así; (b) usar el nivel publicado que las contiene con una nota en el Word ("el INEGI publica el PIB trimestral hasta la rama 3121, que incluye además…"), que cambia el sujeto de la oración; (c) para las no manufactureras, medir la participación contra el PIB nacional o su sector. No se programa ninguna hasta que se decida: usar el nivel superior atribuiría a la industria el PIB de otras actividades.
- [ ] 9.50 PEDIDOS AL EQUIPO EXCEL DEL 2 NOV 2026 (EQUIPO WORD; para la reunión del 3 nov). (a) Revisar y fusionar el PR de `word-correcciones-zip-revision` (mismas correcciones del #94, que se revirtió por entrar sin revisión) antes de regenerar el ZIP de la tutora. (b) Correr `pruebas/prueba_ce_tablas_por_clase_vf.py` (necesita `pdftotext`; en la Mac no está): el #91 entró a `main` con las pruebas de tamaño (102 cifras) y por clase (231) en 0 diferencias, falta esa. (c) p. 59: el commit de la barra Total ya está revisado en `ce-total-p59-solo` con la fila 4 del prompt 05; si se acepta, se fusiona esa rama y se cierra el #92 como reemplazado (y entonces se borra `alejandro/ce-tablas-por-clase`, su base). (d) E20: oraciones comparativas por unidad de las secciones 2, 3, 4, 6, 7, 10 y 11 del capítulo de Censos (maqueta VF pp. 50, 54 a 58, 59, 65, 69 a 73, 82 y 86) en la hoja `Oraciones`, con el formato "<rótulo> (<código>)" de la propuesta por unidad (5.6); el Word ya trae las galerías y deja un [PENDIENTE] por sección mientras falten. (e) Quitar de la nota de la hoja `Oraciones` "el Word todavía no la lee". (f) Series: que `motores/excel_series.py` escriba también las hojas S1 y S2 (`series_pib.series_pib`) y `motores/graficas_series.py` dibuje `s01_pib_trimestral.png` y `s02_participacion.png`; hoy `pruebas/test_graficas_series.py` falla seis veces con S1 y S2 en el Word. Con eso se retira `pruebas/escribir_excel_series_provisional.py`. (g) El programa de la raíz para las series, `ejecutar_series.py` (nombre DECIDIDO el 3 nov 2026; rama `alejandro/ejecutar-series`, por revisar): sin él, el ZIP no trae páginas de series; falta conectar ahí S1 y S2 (`series_pib`) cuando entre `word-series-pib`. 24 nov 2026: (g) HECHO, S1 y S2 conectados en `ejecutar_series.py` (#126, 924b5e2; bitácora del 24 nov). (h) Acordar la aprobación cruzada de los PR (y, si se quiere, proteger `main` en GitHub).
- [ ] 9.51 DECISIONES DE LA TUTORA, REUNIÓN DEL 3 NOV 2026 (reporte de la reunión; lo marcado "no verificado" salió de una transcripción y se confirma antes de programarlo). APROBADO: (a) las reglas por rasgo como criterio general, con el principio de que un caso nuevo es un rasgo nuevo y nunca una condición con nombre de industria (`CLAUDE.md`, "Reglas de desarrollo"; comprobado el 3 nov: el código no tiene ninguna); rasgos presentados: una sola clase (Cerveza, sin páginas por clase), nivel subsector (Automotriz y Textil), estratos sin unidades económicas (Calzado), clase no publicada (se muestra con su explicación); (b) los datos faltantes: se usa lo disponible, se pone una nota y el programa sigue y avisa; denominador cero: `0`, `ND` o `–` según el caso; (c) la vía híbrida de las fuentes de series, sin objeciones. DECIDIDO: (d) en estructura y redacción manda la maqueta final, SALVO la sección de la matriz (cadenas de valor de la MIP), que tiene su propia maqueta, ya probada, que la tutora dice haber enviado: LOCALIZARLA (¿es `prompts/referencias/ModeloMaqueta_2.docx`?) o pedírsela, y no cambiar esa sección mientras tanto; (e) información confidencial: no aplica, el equipo no ha trabajado con información confidencial; (f) participación y pesos (p. 6 y cálculos verticales): a precios corrientes y valor agregado contra valor agregado, nunca contra el PIB total a precios de mercado (cierra D-5 de 9.45; `motores/series_pib.py` ya divide la industria entre "Total sector 31-33" y no entre "Producto Interno Bruto"). PENDIENTE: (g) reformular la pregunta de las bases históricas del SAIC (la tutora no la entendió). REFORMULADA el 3 nov (EQUIPO WORD), para la próxima reunión: "Para las páginas de los estados (VF pp. 8 a 20) y de la evolución de las unidades económicas y del personal por sexo (pp. 44 a 46 y 78 a 81), la maqueta usa datos de los Censos por entidad e históricos (2004 a 2024) y del DENUE 2025, que no están en las bases que tenemos. ¿Los descargamos nosotros de la consulta pública del SAIC o usted nos pasa esas bases?" Son 17 de las 25 páginas de la VF que el Word aún no tiene; las otras ocho: p. 7 (S3), 75 (S7), 90 (S8), 91 (S6, fórmula) y 96 (comercio exterior, fuente); (h) entregar el DOCUMENTO COMPLETO, condición para pasar a la siguiente etapa; (i) el INPC no se publica por clase sino por producto o grupo: queda pendiente; (j) investigar cómo se usa la MIP para simular choques de demanda (Leontief) y de oferta (Ghosh, con sus críticas de plausibilidad); (k) revisar el dashboard y el motor de impactos que mostró la tutora (contexto, no tarea del programa). PEDIDO al EQUIPO EXCEL: revisar con el criterio (f) el ranking de la p. 7 (S3). SIN RESPUESTA en la reunión, siguen abiertas: las cifras EMIM de las pp. 5 y 76, la regla de tamaños de 316219 (9.43), 9.49, 9.42, la fórmula de S6 y la base del INPP. No verificado: la tutora llamó "FF" a la maqueta de Calzado (casi seguro "VF", `MaquetaCalzado26_VF.pdf`).
- [ ] 9.52 INDUSTRIA GRÁFICA 3231 (sección 6.4, 5 nov 2026): (a) EXCEL: elegir los tabulados de la carpeta de la tutora y confirmar que traen los seis estratos por unidad; (b) EXCEL: 3231 en Parametros y en el catálogo; (c) TUTORA: lista de variables en amarillo; (d) WORD: `armar_variables_ce.py` con hoja de origen; (e) AMBOS: correr `ejecutar.py` con 3231 y mandar a la tutora los Excel conforme salgan. 10 nov 2026: (a) hecho para las seis variables del tabulado 37; (d) hecho (`armar_variables_ce.py`, contrato en 6.4). PEDIDOS al EQUIPO EXCEL: (f) en el motor, que un TEMA que la base no trae para una unidad (columnas vacías: las clases no tienen discapacidad, tecnología, ventas por internet ni financiamiento) se omita con su aviso en lugar de leerse como 0 y publicarse como 0.0 % (rasgo: unidad sin datos de un tema); (g) dar de alta la industria con la clave `Grafica` (o decir cuál, para pasarla en `--hoja`); (h) las gráficas por unidad fallan con `KeyError` cuando a la unidad le faltan estratos (323120): solo avisa, pero el mensaje no es para quien no programa. PREGUNTAS PARA LA TUTORA (informe del EQUIPO EXCEL, 10 nov): (i) ¿acepta tecnología, ventas por internet, financiamiento y discapacidad solo para la rama 3231 y con 4 estratos ("0 a 10" en lugar de los tres micro)?; (j) informalidad: con "0 a 10" no se puede aplicar la definición de hasta 5 personas, ¿se deja fuera o se usa otro corte? Según la respuesta, el EQUIPO EXCEL decide si el motor acepta el estrato "0 a 10". 12 nov 2026: dónde se corrigen (f) y la informalidad, con el cálculo propuesto para "Hasta 5", en 6.4; acuerdo: el insumo del EQUIPO EXCEL marca con texto los datos que no existen. (k) TUTORA (12 nov): comentarle el hallazgo de los ceros falsos y preguntarle si los Excel deben distinguir el tipo de blanco (confidencial, no se publica así, sin explicación, sin unidades) con una marca como "n.d."/"n.p." o basta el blanco con una nota; tabla de los cinco casos en 6.4. DECIDIDO por Lázaro y Alejandro: el cero falso se repara de todos modos. ACUERDO 12 nov (6.4): (l) EQUIPO EXCEL: programa que genera la base limpia desde su libro, con las reglas (a)-(g) de 6.4; (m) EQUIPO WORD: convertir `armar_variables_ce.py` en `revisar_variables_ce.py` (clasifica cada celda: correcta, cero real, confidencial, no se genera, vacío sin explicación, sin unidades, error) y quitarle el armado cuando exista (l); (n) AMBOS: acordar el nombre fijo del archivo de la base. 12 nov: (m) HECHO, `revisar_variables_ce.py` (detalle en 6.4). AVANCE 12 nov (rama `catalogo-grafica`, por revisar): (g) industria dada de alta en `motores/catalogo_industrias.py` con la clave `grafica` (la pestaña `Grafica` de la base), nombre editorial "la industria gráfica", rector 3231 y desglose 323111, 323119 y 323120, sin campo `inpc` (índice por decidir con la tutora, P-21; las series avisan). Probado: el MIP de la industria se arma con sus 3 clases y el rector 3231 (Validacion con nombre editorial y código, nombre y nivel rector; `verificar_excel` sin fallas). (b) Parametros sigue pendiente: está en `datos/` y lo edita una persona. (b) CERRADO el 30 nov 2026: Alejandro agregó a mano a `datos/Parametros_Industrias.xlsx` las clases 323111, 323119 y 323120 con nombre corto `grafica` (huella `95ddcf4eaf32`; bitácora del 30 nov). 17 nov 2026: (i) IMPLEMENTADO en la rama `ce-cero-a-diez` (encima de `ce-grupos-industria` y `grafica-titulo-gitignore`), rasgo «micro solo en 0 a 10»: cuando un tema no trae las micro separadas pero sí "0 a 10", su tabla presenta "0 a 10" (Micros) en lugar de Hasta 2, 3 a 5 y De 6 a 10 (bitácora del 17 nov). (j) «Hasta 5» IMPLEMENTADO el mismo día en la misma rama (bitácora del 17 nov). 19 nov 2026: (i) y (j) RESUELTAS con aprobación verbal de la tutora en la reunión del 13 nov, tomada como opción A y sujeta a ajuste si ella indica otra cosa (bitácora del 15 nov); implementadas en `ce-cero-a-diez`.
- [ ] 9.53 EQUIPO EXCEL (2026-11-10): en `motores/catalogo_industrias.py` la clave es `juguetes` y la hoja de la base nueva se llama `Juguete`; el catálogo no la reconoce y el Word escribe "la industria Juguete" (nombre de respaldo) en lugar de "la industria del juguete". Basta un alias en `ALIASES`: `"juguete": "juguetes"`. Revisar también que las otras cinco claves de la base nueva (`tequila`, `mezcal`, `lavanderias`, `hule`, `restaurantes`) den su nombre editorial: en la corrida del 10 nov solo Juguete cayó al respaldo. AVANCE 12 nov (rama `catalogo-grafica`, por revisar): alias `"juguete": "juguetes"` agregado; `obtener("juguete")` devuelve la entrada de `juguetes` ("la industria del juguete"). No cambia ninguna cifra (Juguete sigue sin rector, aviso 9.42). NO SE PROBÓ DE PUNTA A PUNTA: la base de 6 industrias (`VariablesCE_Requeridas_6_Industrias_VALORES_10nov26.xlsx`, con la pestaña `Juguete`) no está en el `datos/` de Alejandro; falta correr `ejecutar.py` y el Word con esa base para cerrar.
- [x] 9.54 RESUELTO el 24 nov 2026. AMBOS (18 nov 2026, sección 6.5): estabilizar `main` fusionando, en este orden, `cero-falso`, `ce-grupos-industria` y `grafica-titulo-gitignore` (EQUIPO EXCEL abre los PR), `ce-cero-a-diez` (EQUIPO WORD; Approve del EQUIPO EXCEL) y #108 (EQUIPO WORD resuelve sus choques al traer `main`) y, después, `word-clase-sin-tema` (EQUIPO WORD; nota «clase que una fuente no publica» en lugar de [PENDIENTE]; apilada sobre el #108; agregada a esta lista a pedido de Alejandro, 20 nov); copiar a `datos/` la base definitiva de la industria gráfica (la genera el EQUIPO EXCEL con el libro versionado del #123 después de fusionar `ce-cero-a-diez`, porque el generador de `main` no escribe "0 a 10" hasta entonces; pasa el revisor con APROBADA y su huella se anota en `herramientas/verificar_bases.py` en un PR del EQUIPO EXCEL; la del 17 nov fue de prueba); decidir sobre `alejandro/c3-origen`, `alejandro/ce-total-p59` (#92) y `alejandro/series-emim-calzado` (#74). 19 nov: #121, #122 y #123 fusionados; #92 y #74 cerrados sin fusionar (su contenido ya está en `main` o quedó superado); `alejandro/c3-origen` se guarda hasta retomar la maqueta. El commit común de los documentos de arquitectura (guía, regla 6) es el de `main` después de copiar la base nueva a `datos/` y correr todo (propuesta de Alejandro, 19 nov). 24 nov: #108 (a110e04) y #128 (`word-clase-sin-tema`) fusionados; base definitiva de la industria gráfica lista en `datos/` (`VariablesCE_Grafica_2026-11-21.xlsx`, APROBADA por el revisor) y su huella 42b39648d106 anotada en `herramientas/verificar_bases.py` (PR que reemplaza al #125). `alejandro/c3-origen` se guarda sin fusionar hasta retomar la maqueta (acuerdo Lázaro–Alejandro del 19 nov).
- [ ] 9.55 AMBOS (18 nov 2026): auditoría cruzada sobre `main` estable (guía de arquitectura, sección 5): Lázaro audita el motor, `generar_base_limpia.py` y las series; Alejandro audita el revisor, el Word y `exportar_csv.py`. Hallazgos aquí.
- [ ] 9.56 AMBOS (18 nov 2026): documentos de arquitectura propios (`Arquitectura_Lazaro.md`, `Arquitectura_Alejandro.md`) con la guía común; se suben cuando los dos terminen; después, `Arquitectura_Equipo.md`.
- [x] 9.57 RESUELTO el 18 nov 2026: "el CMD" es la consola de Windows (Símbolo del sistema). La tutora mostró que desde ahí se pueden hacer revisiones del programa directamente. Queda como tema de investigación dentro de los documentos de arquitectura (guía, sección 6 del índice: verificación, pruebas y auditoría): qué revisiones se pueden correr hoy desde la consola y cuáles convendría agregar.
- [ ] 9.58 AMBOS (18 nov 2026, sección 6.5, calendario): Lázaro termina el 18 dic 2026; traspaso del EQUIPO WORD a Alejandro la semana del 11 al 18 dic (dueño de `reporte_mip.py`, `word/`, `exportar_csv.py`, `revisar_variables_ce.py`, prompts 03 y 06; lista de pendientes con cómo retomarlos; manual 9.11). Anotar aquí las fechas de exámenes finales de los dos. Fechas (1 dic 2026): Lázaro, un examen el viernes 4 dic; Alejandro, ninguno.
- [ ] 9.59 EXCEL (19 nov 2026, observación 1 de Lázaro en el #121): en `ejecutar.py`, `agregado_de_pestana` comprueba que el bloque 1 de una pestaña sea el total restando "ue" y "personal" de la suma de los demás bloques (`abs(r1[e][k] - rr[e][k])`); desde el #121 una celda vacía ya no se lee como 0, así que si alguna de esas dos viene vacía en una industria integrada de varios bloques la resta falla. Hoy no ocurre: la única integrada (Tequila y Mezcal) tiene un bloque por pestaña. Dueño: EQUIPO EXCEL; se corrige en un PR aparte.
- [ ] 9.60 AMBOS (24 nov 2026, sección 6.6): cerrar el motor con las 17 industrias. (a) EXCEL: programa que arma los libros de Censos desde los tabulados; (b) bases de Construcción, Farmacéutica, Química, Mensajería y Paquetería y Autotransporte de Carga (piloto: Química); (c) dueño por industria y revisión cruzada, con muestra contra el tabulado del INEGI; (d) revisión humana de los Word de las 12 industrias que ya corren; (e) CSV de todas; (f) TUTORA: tabulados de las cinco, Tequila y Mezcal, dos Excel separados y tamaños fuera de la manufactura (`documentos/Preguntas_tutora_2026-11-24.md`).
- [ ] 9.61 (24 nov 2026) Maqueta de la sección de la matriz que envió la tutora el 24 nov (cerveza; `ModeloMaqueta_2.docx` nuevo, distinto del de `prompts/referencias/`): (a) HECHO el 24 nov: copiada a `prompts/referencias/ModeloMaqueta_MIP_2026-11-24.docx` (a pedido de Lázaro) y versionada; (b) WORD, hecho en la rama `word-textos-maqueta-mip`: textos copiados palabra por palabra, frases propias en `word/textos_industria.py`, prueba `pruebas/prueba_word_maqueta_mip.py`; falta el mapa con su esquema nuevo (pregunta D-4); (c) EXCEL, propuesta: marcar «Destacado» en Origen con la regla de la maqueta (actividades con Nacional % = 100.0, en el orden del cuadro) para que el Word vuelva a leer esa columna, y separar consumo privado y de gobierno si la tutora lo pide (D-3). 25 nov 2026: Destacado HECHO del lado EXCEL (rama `alejandro/destacado-regla-maqueta`; regla en 5.4; sin excluir 5613 mientras la tutora no responda D-7). FALTA el WORD (Lázaro): volver a leer Destacado en lugar de elegir él las filas con 100.0, con un lector en `word/lectores.py` (como el `destacados_origen(ws)` que quitó el #129) y la sección 3 de `reporte_mip.py`, conservando el [PENDIENTE] de D-2 si no hay ninguna; se fusiona DESPUÉS de la rama del EXCEL y con `ejecutar.py` vuelto a correr. 26 nov 2026: WORD hecho en la rama `word-destacado-series-pendiente` (después del #135): `destacados_origen(ws)` de vuelta en `word/lectores.py` y la sección 3 lee la marca; mismo texto en los 11 Word. Separar consumo privado y de gobierno sigue esperando D-3; (d) TUTORA: preguntas D-1 a D-8 de `documentos/Preguntas_tutora_2026-11-24.md`.
- [x] 9.62 WORD (24 nov 2026): cuando una industria no trae Excel de series (`resultados/<Industria>/Series/`), `reporte_mip.py` solo deja una nota en la consola («SIN EXCEL DE SERIES… se omiten»), el resumen la marca ✔ y el Word sale sin las páginas de series y sin [PENDIENTE] ni aviso. Caso: Lavanderías antes de la rama `alejandro/catalogo-clave-normalizada` (bitácora del 24 nov). Dueño: EQUIPO WORD. HECHO el 26 nov 2026 en la rama `word-destacado-series-pendiente`: cada tramo de series lleva su encabezado de la maqueta («Producción», p. 4; «Personal ocupado», p. 75), un [PENDIENTE] con el motivo y salto de página, y la consola lo marca ⚠ «sin Excel de series».
- [ ] 9.63 AMBOS (24 nov 2026): decidir si Tequila y Mezcal entra como una industria integrada (Planeación n.º 14, código 312142) y con qué clave del catálogo, o como dos (`tequila` y `mezcal`, como hoy en las series). Hoy la carpeta `Industria_del_Tequila_y_el_Mezcal` no tiene clave en `motores/catalogo_industrias.py` ni en `ALIASES`, así que las series la omiten; tampoco tiene MIP (la MIP 2018 no publica 312144 ni 312145). Relacionado con 9.49 y 9.60 (f).

## 10. Bitácora de cambios al acuerdo

| Fecha      | Equipo | Cambio                                   |
|------------|--------|------------------------------------------|
| 2026-09-08 | WORD   | Primera versión del plan (borrador).     |
| 2026-09-08 | WORD   | Se sube la maqueta de referencia (docx + xlsx); 9.1 resuelto. |
| 2026-09-08 | WORD   | Sección 7: texto 100% adaptativo, sin archivos por industria. |
| 2026-09-08 | WORD   | Carpeta prompts/ unificada con los prompts de la tutora (01-04); pendientes P-1 a P-10 en cada prompt y 9.9/9.10 aquí. |
| 2026-09-08 | WORD   | CLAUDE.md en la raíz (adaptado del COPILOT.md de la tutora); el resto de esa carpeta se descartó por duplicar prompts/01 y LEEME. |
| 2026-09-08 | WORD   | MEJORAR MAQUETA/ se disuelve: sus dos archivos pasan a prompts/referencias/. |
| 2026-09-08 | WORD   | Depuración: empaquetar.py incluye documentos/ (el manual ya no está en la raíz); nombres nuevos de prompts en el manual. |
| 2026-09-08 | WORD   | 9.2 cerrado a una sola opción: PNG exportados por el EQUIPO EXCEL. Sección 6: tareas del EQUIPO WORD después de la entrega Excel. |
| 2026-09-08 | WORD   | Validacion_Programa.xlsx (validación contra las versiones a mano, ago 2026) pasa a documentos/ y se versiona. Por indicación del dueño del repo se corrigió en motores/mip_por_industria.py el valor por omisión ARCHIVO_PARAMETROS ("Parametros_Industrias.xlsx"); aviso al EQUIPO EXCEL. |
| 2026-09-11 | WORD   | PR #3 del EQUIPO EXCEL (gráficas) fusionado a main; 9.7 resuelto. Rama `word-nombres-industria`: el Word limpia el nombre de industria (sin número de orden, sin guiones bajos) en la prosa y en el nombre del archivo; regla anotada en el prompt 03. Nuevo pendiente 9.12 para el EQUIPO EXCEL (números en carpetas, ZIP, Excel y Validacion). |
| 2026-09-11 | WORD   | Advertencia de la tutora documentada como pendiente 9.13: en `6_Industrias.xlsx` las columnas Sí/No de tecnología digital son idénticas en las seis industrias (error en la base, no se corrige aquí). Afecta al indicador 02_Uso_de_TICs y a lo que el Word diga de tecnología digital para esas industrias. |
| 2026-09-11 | WORD   | Stand-by de la base `6_Industrias.xlsx` por indicación de la tutora (detalle en 9.13): se mueve localmente a `datos/en_espera/`, sin cambios de código. Pendiente compartido: mínimo de 2 bases CE en `empaquetar.py`. |
| 2026-09-15 | WORD   | Rama `word-mapa-encadenamientos`: el Word dibuja el mapa de encadenamientos (petición de la tutora); P-10 resuelto; sección 8 y prompt 03 actualizados. Archivos compartidos tocados: prompt 04 (puntos 3, 5 y 6 de la sección del Word) y LEEME (párrafo del mapa). Nuevo pendiente 9.14. |
| 2026-09-17 | WORD   | Rama `graficas-png` (con acuerdo del EQUIPO EXCEL): nuevo `motores/graficas_png.py` y tres líneas en `build_industria` para exportar los siete PNG que faltaban en `graficas/`; prompt 02 actualizado (cómo se exportan y paleta). Verificado: 6 industrias, 0 errores; Word sin notas provisionales; auditoría 0 hallazgos y 48 PNG insertados tal cual. |
| 2026-09-18 | WORD   | Auditoría del prompt 04 ejecutada sobre las 6 industrias (0 hallazgos; confirma la agrupación de Servicios del PR #8) y revisión de optimización con cProfile: detalle en 9.15 y 9.16. Sin código nuevo: el programa de auditoría (PR #10) se cerró sin fusionar por decisión del equipo. |
| 2026-09-24 | WORD   | Rama `pruebas-a-carpeta`: los dos scripts de prueba de Alejandro salen de la raíz a `pruebas/` con un LEEME que los documenta; la raíz vuelve a tener solo `ejecutar.py` y `reporte_mip.py`. Su lógica no se tocó y la decisión de borrarlos o arreglarlos queda para el EQUIPO EXCEL. Detalle en 9.20. |
| 2026-09-24 | WORD   | Rama `word-prompt-censos`: borrador `prompts/05_Reporte_Word_Censos.md` (v0.1), propuesta del capítulo Word de Censos Económicos para presentar a la tutora y a la responsable. Sin código. Detalle y pendientes en 9.19. |
| 2026-09-24 | WORD   | Rama `graficas-por-industria` (toca `ejecutar.py`, del EQUIPO EXCEL, con autorización expresa del dueño del repo; avisar a Alejandro). Corrige que todas las industrias compartieran una sola carpeta `graficas/` en la opción 2 y que el Word acabara insertando las gráficas de la última industria en todos los reportes: ahora hay una carpeta por industria y el Word se defiende si encuentra una carpeta compartida. Detalle en 9.18. Prompts 01, 02, 03 y 04 y LEEME actualizados. Verificado con las 15 industrias: los pasos 1 y 2 corren sin errores y cada imagen de cada Word es, byte por byte, la de su propia industria. |
| 2026-09-24 | WORD   | Rama `word-encuadre-mapa`, petición de la responsable. `reporte_mip.py`: (a) encuadre del Word: interlineado sencillo y 8 pt entre párrafos (con el 1.15 de la plantilla la página 1 se pasaba en Autotransporte y quedaba al límite en otras seis industrias), salto de página como propiedad del primer párrafo de cada sección, "conservar con el siguiente" en encabezados, títulos, unidades e imágenes, idioma es-MX, propiedades del archivo (título y autor; antes decía "python-docx"), anchos fijos en las dos tablas; (b) mapa: columna derecha en dos bloques, CLIENTES y DEMANDA FINAL, con su base rotulada y colores distintos; (c) sección 2: "proviene de las siguientes cuatro actividades" (número en letra); (d) sección 3: la oración de proveedores destacados se arma con los bienes de los diez principales, sin servicios de empleo (suministro de personal); (e) se retira la nota "los datos corresponden al agregado de la industria". Verificado con las 15 industrias: 0 errores, cifras del mapa cotejadas fila por fila contra el Excel con un lector independiente, toda cifra del texto existe en el Excel, ninguna sección se pasa de página (estimación con métricas de Arial). Prompt 03 (v2.2) y prompt 04 (7.2, punto 3) actualizados. Pendiente COMPARTIDO: el párrafo del mapa en LEEME.txt (decir que la columna derecha va en dos bloques) se toca en el PR de archivos compartidos. |
| 2026-09-25 | WORD   | Rama `word-mapa-cierra-100`: cada bloque del mapa cierra en 100 (fila Resto + línea Total con la suma real), bases rotuladas en lenguaje llano, resumen central reducido a insumos y valor agregado, y nota al pie. Solo `reporte_mip.py` y el prompt 03. Verificado en las 6 industrias. Detalle en 9.21. |
| 2026-09-27 | WORD   | Rama `word-mapa-cierra-100`: el mapa se exporta al ancho de texto del documento (7.5" = 19.05 cm) a 300 ppp y sin margen blanco, con tamaños de letra pensados para el impreso (12/10/9/8 pt). Para que quepan a 10 pt, el mapa muestra seis filas por bloque y suma las demás al resto; las tablas de las secciones 2 y 8 conservan las diez. Subtítulo de clientes, contraste del total de demanda final y columna central centrada. |
| 2026-09-27 | WORD   | Rama `word-mapa-cierra-100`: aire entre el título "Mapa de encadenamientos de la industria" y la figura (los títulos de gráfica sin línea de unidades llevan 8 pt de separación) y el recuadro de las fórmulas del VAB pasa a ocupar todo el ancho de texto, de margen a margen. |
| 2026-09-27 | WORD   | Rama `limpieza-flujo-mip` (autorizada por el dueño del repo; toca `ejecutar.py` y `pruebas/`, avisar a Alejandro): (a) `reporte_mip.py` deja de dibujar gráficas provisionales, unas 300 líneas menos; si falta un PNG la página lleva [PENDIENTE] y la consola lo lista; (b) `resultados/registro.txt` es solo de la última corrida y la anterior queda en `registro_anterior.txt`; (c) se borra `pruebas/probar_comparativos.py` (9.20 resuelto); (d) el prompt 04 se actualiza a las quince hojas y cinco Chartsheets reales, y los prompts 03 y LEEME dejan de hablar de provisionales. Verificado: 6 industrias, 0 errores, Word sin marcadores. |
| 2026-09-28 | WORD   | Rama `trazabilidad-datos`, acuerdo con la tutora en la reunión con Alejandro: toda cifra se rastrea hasta la base del INEGI y cada decisión se justifica por su sentido económico. Nueva sección 11 (origen de los datos por etapa), pendientes 9.22 (documentación y decisiones del EQUIPO EXCEL) y 9.23 (textos del Word a revisar con la responsable), ampliación de 9.13. `reporte_mip.py`: cabecera y comentarios con hoja, bloque y columna de cada cifra, las cifras derivadas señaladas, y la consola imprime el Excel y las hojas leídas (el Word no cambia). Prompt 03 v2.3 ("Origen de cada cifra del Word"; mapa 7.5"), prompt 05 v0.2 ("Origen de cada indicador"; oraciones de informalidad, tecnologías, financiamiento e ingresos por internet corregidas; C-8), prompt 04 7.2 (punto 3 al mapa vigente y punto 10 de trazabilidad), CLAUDE.md (regla de origen y justificación). Archivos COMPARTIDOS tocados: CLAUDE.md, PLAN_EQUIPO.md y prompt 04; avisar a Alejandro. Verificado: 17 Word, 0 errores, sin marcadores. |
| 2026-09-28 | WORD   | Rama `trazabilidad-datos`, decisiones de la reunión con Alejandro: (a) el Word no hace ningún cálculo: la cifra de la sección 2 la escribe la etapa 1 en InsTot (contrato nuevo en 5.1, 9.15 b resuelto, tarea 9.22 t); el Word ya la lee y, mientras no exista, marca [PENDIENTE]; (b) "consumo privado" sin "de los hogares"; (c) la sección 7 no mezcla bases (9.23 corregido). Nuevo 9.24 con los cálculos que aún hace el Word (mapa y comparaciones). Prompts 03 y 04 actualizados. Verificado: 17 Word, 0 errores; la sección 2 lleva [PENDIENTE] hasta la entrega del EQUIPO EXCEL. |
| 2026-09-28 | AMBOS  | Contrato CONFIRMADO por Alejandro (EQUIPO EXCEL) y Lázaro (EQUIPO WORD). Regla: el Word no calcula nada (sección 1). Nueva 5.4 con los campos que el Excel escribirá para sustituir los cálculos del Word (principales proveedores, resto y total del mapa, total del bloque D, comparación con los agregados, destacados de Origen). Nueva 6.1 con las tareas E1 a E6 y W1 a W5. 9.24 decidido. |
| 2026-09-29 | WORD   | Decisiones del capítulo de Censos (9.19): C-1 sí hay maqueta, pendiente de traer; C-2 entran los 12 indicadores; C-3 un solo Word por industria generado por `reporte_mip.py`. Prompt 05 pasa a v0.3 con una sección "Decisiones tomadas". Siguen abiertos C-4 a C-8. Sin código. |
| 2026-09-29 | WORD   | Llega la maqueta `documentos/Maqueta Cemento26.docx` (se versiona). Resuelve C-4, C-5 y C-8; alcance: la maqueta se genera poco a poco y ahora toca Censos; queda fuera, por ahora, la evolución de unidades económicas y lo que necesita otras fuentes; tres advertencias guardadas para más adelante. Prompt 05 y 9.19. Sin código. |
| 2026-09-29 | WORD   | Prompt 05 v0.4, hecho DIRECTO en main sin rama ni PR por indicación del dueño del repo (excepción a la sección 4): estructura del capítulo de Censos según la maqueta de cemento (13 secciones: cuáles son lectura, texto fijo, comparativas o pendientes), petición al EQUIPO EXCEL para los Excel CE (propuesta de contrato C-6: hojas, doce PNG (decía "diez" por error, corregido en la rama `word-censos-capitulo`), marcar el agregado en el 09, sin `#DIV/0!` como dato, mismos rótulos de estrato), nuevos C-9 y C-10, pendiente 9.25. También se mueven a esta tabla las dos filas del 29 sep que habían quedado al final del archivo. Sin código. |
| 2026-09-29 | WORD   | Rama `word-censos-capitulo` (W4): `reporte_mip.py` escribe el capítulo de Censos Económicos después de las ocho secciones de MIP, con las doce secciones del prompt 05 (ahora v0.5). Lee solo tres cosas de los Excel CE: el agregado (01), el ingreso de las unidades que venden por internet (08) y la participación por sexo (09); las doce gráficas se toman de `Indicadores_CE/graficas/` (9.25) y, mientras no existan, llevan [PENDIENTE], igual que las ocho oraciones comparativas (C-9). El capítulo de MIP no cambia. Se corrige "diez PNG" a doce en 9.25 y en la fila anterior. |
| 2026-09-29 | EXCEL  | Rama `alejandro/e1-campos-5-4` (E1, cinco commits sobre `cd712ee`, pendiente de PR): `motores/mip_por_industria.py` y `motores/comparativos.py` escriben los siete campos de la 5.4, con los rótulos exactos y sin mover ningún anclaje de la 5.1. InsTot: "Principales proveedores" (suma de los cuatro primeros % redondeados), "Mapa: resto desde el séptimo" (100 − seis primeros) y "Mapa: total"; Clientes: las dos del mapa (texto en col A); Demandas: columna "Total" del bloque D (Consumo Privado + Exportaciones redondeados; celdas vacías si la base es cero, p. ej. Cemento 327320); Comparativos: columna D "Comparación con la industria" (mayor/menor/igual a un decimal); Origen: columna F "Destacado" (misma regla y desempate que `proveedores_destacados` de `reporte_mip.py`, leído sin modificarlo: 0 diferencias en 20,000 casos). Verificado con un programa independiente del motor (no se versiona): 6 industrias de 02NOV25, 109 bloques, 0 fallas; `ejecutar.py` opción 3: 0 errores, verificación OK; el Word de Cerveza sale idéntico (mapa, secciones 2 a 5 y 7) y la sección 2 ya lee 67.7 sin [PENDIENTE]; las cifras del mapa coinciden con las que hoy calcula el Word. Documentado en Validacion (sección 2) y en los prompts 01 (v2.1) y 02 (v2.1). 9.22 (t) resuelto. AVISO AL EQUIPO WORD: W2 puede empezar cuando esta rama llegue a main. Sugerencia menor: si el Word está abierto, `reporte_mip.py` termina con un error técnico (PermissionError) en vez de un aviso como el de `ejecutar.py`. Stand-by de 9.13 aplicado en la copia local de Alejandro (`datos/en_espera/`); las carpetas viejas de esas industrias siguen en `resultados/` y no se entregan. |
| 2026-10-01 | EXCEL  | PR #28 (E1) y PR #29 (`alejandro/e2-origen-datos`, E2) fusionados en main. El #29 llegó sin fila en esta bitácora; la anota el EQUIPO WORD: Validacion dice la unidad (millones de pesos a precios básicos, 2018), de qué fila o columna de la MIP sale cada hoja y las cifras del agregado de industria; razón económica del ajuste de comercio, de la matriz Doméstica y de VBP = Insumos + VAB en el prompt 01; cabecera de `comparativos.py` al día; prompt 02 con las 15 hojas y los PNG de barras; Origen deja vacío (no 0.0) un proveedor sin desglose; Demandas y VAB sin "Agregado de industria" cuando hay una sola unidad; fila de la industria en Comparativos con el nombre de la carpeta. Atiende 9.22 (a), (b), (c), (g) y (k) y en parte (d) (siguen en `graficas_png.py` `_tabla`, `ENCABEZADO_INSUMOS` y `ENCABEZADO_CLIENTES` sin uso); (i) queda documentada como pendiente con la responsable. |
| 2026-10-01 | EXCEL  | Rama `correccion-e2`, hecha por el EQUIPO WORD a pedido del dueño del repo (excepción a la sección 3: toca `motores/` y el prompt 02, la revisa Alejandro antes de fusionar). Tres defectos que dejó el #29 en `motores/mip_por_industria.py`: (1) por la sangría, la fila "Agregado de industria" de la sección 3 de Validacion se escribía también con una sola unidad (en Cerveza repetía las cifras de 312120); (2) por la misma causa, sin ninguna unidad calculada (código no encontrado) `hoja_validacion` fallaba con UnboundLocalError y no se guardaba el Excel que explica el error; (3) la fila de la industria en Comparativos decía el nombre de la carpeta ("TextilConfecc", "Cerveza") y así salía en las gráficas de las secciones 4 y 5 del Word: nueva función `nombre_en_comparativos`, con una unidad su nombre de la MIP ("Elaboración de cerveza", contrato 5.2 y maqueta) y con dos o más "Industria" y el nombre de la carpeta limpio como en la prosa del Word ("Industria Textil Confecc"). 9.22 (j) resuelto. Contrato 5.2 y prompt 02 actualizados. `ejecutar.py` opción 3: 6 industrias, 0 errores, verificación OK; `reporte_mip.py`: 6 Word sin errores. |
| 2026-10-01 | WORD   | Rama `word-sin-calculos` (W2, sobre `correccion-e2`): `reporte_mip.py` lee los campos de la 5.4 y deja de calcular. Mapa: Resto y Total de proveedores y clientes = filas "Mapa: resto desde el séptimo" y "Mapa: total" de InsTot y Clientes, Total de la demanda final = columna "Total" del bloque D de Demandas; sección 3: terna = filas con "Sí" en Destacado de Origen, en el orden de la tabla (9.26); secciones 4 y 5: mayor/igual/menor de la columna D de Comparativos. Se retiran `proveedores_destacados` y `comparar_con_agregados`. "100%" y "en su totalidad" se comparan con 100.0 y 0.0 tal como vienen del Excel (antes, umbrales 99.95 y 0.05). Si falta un campo, la cifra o la oración se omite, la página lleva [PENDIENTE] y la consola lo dice (probado con una copia de prueba de Cerveza sin los campos, fuera de `resultados/`). Verificado con las 6 industrias de 02NOV25 contra los Word anteriores: el mapa y todas las imágenes son idénticos byte a byte; las oraciones de las secciones 2, 4, 5, 6, 7 y 8 no cambian; en la sección 3 cambia solo el orden de la terna (mismos proveedores y cifras; Chocolate igual); 0 [PENDIENTE] en el capítulo MIP; sin advertencias de validación. Prompt 03 v2.4. Solo se corrieron las 6 industrias de `datos/`: la otra base (`6_Industrias`) sigue en espera por 9.13. |
| 2026-10-01 | WORD   | Revisión del programa de la tutora (`Motor_MIP_3_Etapas_v3.8`, carpeta sin versionar en la raíz; la tutora pidió comparar ambos programas): `documentos/Revision_programa_tutora_2026-10-01.md`. Cifras MIP y de Censos idénticas en las 6 industrias; corre en Mac. Su sección 1 lista las diez decisiones para la reunión Lázaro–Alejandro del 2 oct 2026 (rector vs suma de clases, Top 10 + Resto en Origen, páginas por unidad, nombres editoriales, C-9, FBKF, rótulo Consumo, Tequila/Mezcal, Excel único de Censos, qué ofrecer a la tutora). Sin código. Hecho DIRECTO en main sin rama ni PR por indicación del dueño del repo (excepción a la sección 4). |
| 2026-10-02 | EXCEL  | Rama `alejandro/cierre-comparativos` (cierre del comparativo de insumos nacionales e importados), cinco commits sobre `03a3683`. Antes, revisión de `correccion-e2` (PR #30, ya fusionada sin la revisión que pedía la fila anterior): `ejecutar.py` opción 3 con 6 industrias, 0 errores, verificación OK; Cerveza 10 de 10 contra la maqueta en Comparativos y columna D correcta; fila de la industria igual a Origen y VAB; abre en Excel sin reparar. Sin observaciones. Commits: C1 `comparativos.py`: el bloque B deja la fila vacía si falta un código o un dato de una unidad, como ya hacía el bloque A (antes escribía una suma parcial que cerraba en 100; demostrado con datos sintéticos). C2 `mip_por_industria.py`: `verificar_excel` llama a la nueva `_verificar_comparativos` (Chartsheets Gorigencomp, Gvbpinsumos y Gvbpvab; DatosGorigencomp oculta e igual al bloque A; fila de la industria igual a Origen y VAB; coherencia de la columna D): 9 de 9 fallas detectadas en copias del Excel real de Cerveza, contra 0 de 9 del control anterior. C3: Validacion lista las hojas de nivel Sector, explica el bloque B, ya no presenta como validación de la corrida el "5 de 5" de referencia y suma la sección 3b con cifras absolutas y códigos SCIAN; el rango de Gorigencomp queda registrado. G1: Gorigencomp con eje de 0 a 100 (Excel dejaba un hueco a la derecha). C5: comentarios y docstrings al día (código ejecutable idéntico), prompts 01 (v2.2) y 02 (v2.2) y este plan: 9.3 y 9.10 resueltos, avance de 9.22, nueva 9.27. Verificado: `ejecutar.py` opción 3 después de C1, C2, C3 y G1, 6 industrias, 0 errores, verificación OK cada vez; Cerveza celda por celda contra la corrida anterior tras C1 (0 diferencias) y tras C3 (0 diferencias fuera de Validacion; 10 de 10 porcentajes reproducidos desde la sección 3b); G1 cambia solo la gráfica Gorigencomp (comprobado en el XML) y se revisó en Excel. Ningún archivo del EQUIPO WORD tocado. |
| 2026-10-02 | EXCEL  | Rama `alejandro/censos-e3-e4`: cierre técnico E3/E4 del EQUIPO EXCEL. CE2 coloca 06 y 07 por nombre de estrato; CE5 deja vacíos los resultados finales sin universo; CE6 normaliza `STRATA` y marca el agregado; CE7 incorpora `verificar_ce`, cotejo de porcentajes contra su fórmula, `VALIDACION_FORMULAS.docx` con controles reales y bloqueo del paquete ante errores CE; CE8 genera los 12 PNG solo con verificación sin errores; CE1 evita doble conteo en industrias integradas; CE9 documenta el mapa de columnas y agrega hoja `Fuente`. Evidencia de la corrida real: 6 industrias, 0 errores CE y MIP, 72 PNG y 5 727 porcentajes finales cotejados con su fórmula; 18 avisos de redondeo y 2 avisos de datos se conservan como avisos. Commits visibles al cierre: `067eb55`, `cbf0a95`, `57685b3`, `47db818`, `97fac78`, `5bc1974`, `741f365`, `cd51287`, `48357d2`, `1e131b7`. La rama incorporó `main` después del PR #32 mediante el merge `0e0fe82`. |
| 2026-10-03 | AMBOS  | Decisiones de la revisión del programa de la tutora (sección 8 de `documentos/Revision_programa_tutora_2026-10-01.md`): rector, Origen Top 10 + Resto, nombres editoriales por tabla, campos para las oraciones de Censos (C-9), "Consumo privado y de gobierno" y 312142 para Tequila y Mezcal; pendientes: páginas por unidad y demanda final con FBKF. Nueva 6.2 con las tareas E7 a E11 y W6 a W9; notas en 9.5, 9.8, 9.23 y 9.25. Propuestas de la IA, por confirmar: catálogo de industrias versionado (puntos 1, 4 y 8) y no juntar los Excel de Censos en esta ronda (punto 9). |
| 2026-10-03 | WORD   | W7, directo a `main` por indicación del dueño del repo: el Word dice "consumo privado y de gobierno" en la sección 7 y en el mapa, con definición nueva (familias y gobierno), y acepta en Demandas tanto el encabezado nuevo "Consumo privado y de gobierno" (E10) como el anterior "Consumo Privado": Alejandro puede cambiar el rótulo cuando quiera sin romper el Word. Prompt 03 actualizado. Verificado: 17 Word, 0 errores; el rótulo cabe en el mapa. |
| 2026-10-04 | EXCEL  | Rama `alejandro/e9-origen-top10-resto`: antes de programar E9 se fija el contrato de `Origen` en 5.1, como exige 6.2. El bloque pasa a Total ajustado + Top 10 + fila exacta "Resto de las actividades"; el Resto se define desde valores absolutos residuales y sus porcentajes Nacional/Importada se calculan después de sumar esos absolutos, nunca sumando porcentajes. `origen.png` queda contratado con el mismo contenido. No hay cambio de código en este paso. |
| 2026-10-04 | EXCEL  | Rama `alejandro/e9-origen-top10-resto`: implementación E9 después del contrato anterior. `Origen` escribe Total ajustado + Top 10 + fila exacta "Resto de las actividades"; el Resto suma montos absolutos residuales y calcula Nacional/Importada después de agregarlos. Si falta el desglose de algún componente del Resto, ambas celdas porcentuales quedan vacías y se emite aviso. `Gorigen` y `origen.png` consumen el mismo bloque. Evidencia: `py_compile` sin errores; prueba sintética de faltante = `(135.0, None, None)` con `resto_incompleto=True` y caso control = `(135.0, 60.0, 40.0)` con `resto_incompleto=False`; `ejecutar.py` opción 3 después del ajuste, 6 industrias, MIP 0 errores y verificación OK en las 6; Cerveza: Top 10 = 44,127.0, Resto = 8,546.3 y Total ajustado = 52,673.3. Prompts 01 y 02 documentan Top 10 + Resto en v2.4. Ningún archivo del EQUIPO WORD tocado. DEPENDENCIA EQUIPO WORD: W6 debe consumir la fila Resto. |
| 2026-10-05 | EXCEL  | E8, rama `alejandro/e8-catalogo-industrias`: nuevo `motores/catalogo_industrias.py` con códigos de las 15 industrias actuales, 7 rectores documentados, aliases reales `TextilConfecc` y `Chocolate`, nombres editoriales propuestos y correspondencia 312144/312145 → 312142 para Tequila/Mezcal sin activarla en el cálculo. `mip_por_industria.py` escribe `Nombre editorial` en `Validacion`; si falta, deja la celda vacía y emite `AVISO DE CATALOGO` sin sumar un error. Pruebas: `py_compile` OK; 15/15 claves cubiertas; Cerveza y Chocolate con nombre esperado; caso sin catálogo: vacío + aviso + 0 errores + 0 fallas; `python ejecutar.py`, opción 3: 6 industrias activas, MIP 0 errores y verificación OK en las 6, 6/6 nombres editoriales presentes y sin avisos de catálogo. CE conserva solo sus avisos conocidos. E7 no se activa aquí. DEPENDENCIA EQUIPO WORD: W6 lee `Nombre editorial` de `Validacion`. |
| 2026-10-05 | WORD   | W6 (parte E8), rama `w6-nombre-editorial`: `reporte_mip.py` lee la fila "Nombre editorial" de Validacion (nueva `nombre_editorial_desde_validacion`, contrato 5.5) y la usa tal cual en título, mapa, prosa y títulos de gráfica; `nombre_industria` (adaptativo) queda solo como respaldo cuando la fila falta o está vacía, con AVISO en consola y sin inventar nada. Antes, revisión de los PR #34 y #35 de Alejandro (ya fusionados por el dueño del repo): las 15 claves del catálogo coinciden con Parametros_Industrias tras `safe_name`; `ejecutar.py` opción 3, 6 industrias, 0 errores y los 6 nombres editoriales presentes. Verificado el Word con las 6 industrias: 0 errores; contra los Word anteriores, los 144 párrafos de cada uno son idénticos salvo las 28 menciones del nombre, y las 21 imágenes son idénticas salvo el mapa (lleva el nombre al centro; Cemento, el más largo, cabe en tres líneas). Respaldo probado con una copia sintética de Cerveza sin la fila, fuera de `resultados/`. Paginación: la página que más crece es la 1 de Cemento (84 caracteres, una línea); confirmar en Word. Prompt 03 v2.5 (P-8 resuelto). Pendiente para la responsable: aprobar los 15 nombres. |
| 2026-10-05 | EXCEL  | E7, rama `alejandro/e7-codigo-rector` (basada en E8): `mip_por_industria.py` toma el `rol="rector"` del catálogo y lo usa como fuente del bloque `Agregado de industria` y de la fila de industria en Comparativos; los códigos subordinados siguen como desglose. `Validacion` registra desglose, rector, nivel y el código usado por Comparativos. Rectores comprobados: Calzado 3162, Cemento 3273, Construcción 23, Farmacéutica 3254, Hule 3262, Restaurantes 722 y Mensajería 492. Evidencia: `py_compile` y `git diff --check` sin salida; Calzado antes/después cambia solo el agregado de InsTot/Origen/Clientes, Demandas y VAB 0 diferencias y Comparativos registra 3162; Cerveza (sin rector) 0 diferencias en InsTot, Origen, Demandas, Clientes, VAB, Comparativos y hojas auxiliares; `ejecutar.py` opción 2 con TODAS: 15/15 Excel, 0 errores, 15/15 verificación OK y ZIP general. La comparación antes/después queda como evidencia técnica y no como condición de integración, según el criterio de trabajo confirmado por Alejandro el 5 oct: el equipo tiene libertad de implementación mientras cumpla el objetivo y las verificaciones. DEPENDENCIA EQUIPO WORD: W6 consume el resultado cuando E7 llegue a main. |
| 2026-10-06 | AMBOS  | Directo a `main` por indicación del dueño del repo (archivos COMPARTIDOS `empaquetar.py`, `LEEME.txt` y este plan; avisar a Alejandro): se cierra el pendiente compartido de 9.13 (b). `empaquetar.py` cuenta las bases de `datos/en_espera/` para el mínimo de `VariablesCE*.xlsx`: si la segunda base está en espera, genera el ZIP con AVISO en vez de detenerse; si no está en ningún lado, sigue siendo ERROR. `datos/en_espera/` queda fuera del ZIP para no entregar la base suspendida. Verificado: el ZIP sale (29 archivos, 3 Excel en datos/, sin `en_espera`); una copia sin la base en espera da ERROR; descomprimido en otra carpeta, `ejecutar.py` opción 3 corre las 6 industrias con 0 errores y `reporte_mip.py` da 6 Word. |
| 2026-10-12 | WORD   | W10, rama `consola-legible` (acuerdo con Alejandro): nuevo archivo COMPARTIDO `consola.py` (solo biblioteca estándar; colores ANSI únicamente si stdout es terminal y no hay NO_COLOR; símbolos ASCII si la consola no codifica ✔⚠✖; Windows 10+ habilitado) y `reporte_mip.py` conectado: portada PASO 2 de 2, barra de avance e industria i de n, ✔/⚠/▸ con el mismo contenido de antes (ruta, actividad, nombre en la prosa, gráficas, hojas leídas, Censos, pendientes, advertencias), resumen final con una línea por industria. Caso de la tutora (paso 2 sin paso 1): recuadro con la causa (sin `resultados/`, vacía, o solo Censos por la opción 1) y oferta de correr `ejecutar.py` opción 3 ahí mismo (Enter = sí); si no está `ejecutar.py` lo dice; si el paso 1 no deja Excel, recuadro rojo. Aviso si los Excel MIP son más viejos que `datos/`. Verificado: 6 Word idénticos (párrafos e imágenes) a los que genera la versión de `main` con los mismos Excel; los cuatro caminos sin Excel probados en copias fuera del repo, incluido el real (S → corre el paso 1 completo → 6 Word); salida por tubería sin códigos de color. Archivos compartidos tocados avisando: `empaquetar.py` (incluye `consola.py`), `LEEME.txt` (párrafo del flujo), `CLAUDE.md` (lista de compartidos), este plan (3, 6.2 W10/E12, 9.30). `ejecutar.py` y `motores/` no se tocaron: queda E12 para Alejandro. |
| 2026-10-12 | WORD   | E12, misma rama `consola-legible` (PR #39): `ejecutar.py` conectado a `consola.py` por Lázaro, con acuerdo previo con Alejandro y por indicación del dueño del repo (excepción a la sección 3; Alejandro revisa el PR). Solo presentación: ningún cálculo, ruta, nombre de archivo ni texto de verificación cambia; las hojas elegidas se leen antes de calcular para que la barra cuente también las industrias integradas. `_Tee` quita los códigos de color al escribir `registro.txt`. `motores/` no se tocó. Verificado: opción 3 con las 6 industrias, 0 errores, verificación OK; los 6 Excel MIP iguales celda por celda a los de la corrida anterior (salvo la fecha de generación de Validacion); opción 2 (todas) y opción 1 (una) corren; por tubería 0 códigos de color y `registro.txt` limpio; bajo pseudo-terminal los colores se activan y el registro sigue limpio. |
| 2026-10-15 | WORD   | W11, rama `word-exportar-csv`: nuevo `exportar_csv.py` (raíz) y `prompts/06_Exportacion_CSV.md`, por los dos prompts de la tutora recibidos ese día ("Prompt maestro para Claude_CSV" y "Prompt específico para Hoja 3_CSV"). Genera `resultados/<Industria>/CSV/` con un CSV por hoja de tabla (MIP: InsTot, Origen, Demandas, Clientes, VAB, Comparativos; CE: la hoja final de cada uno de los 12 Excel según el prompt 05) y `origen_csv.txt` con el Excel, hoja, bloques, filas y omisiones de cada CSV. Formato de la tutora: título, encabezados, datos; bloques separados por fila vacía con título y encabezados repetidos; sin %, punto decimal, decimales los que muestra el Excel (formato de celda); nada de notas, fuentes ni metadatos. Fuera del CSV: `Validacion`, `Fuente`, `Rama_y_clases_detectadas`, hojas Base/Calc, los campos solo-Word de la 5.4, la columna `Nivel` de CE 09, filas "Nota:", pies y filas de unidad. No calcula nada; al escribir cada CSV lo relee y compara cada cifra con la celda del Excel (21 carpetas, 0 discrepancias, 0 avisos). Pendientes nuevos 9.36 a 9.39 (CSV de referencia, tabla "Importancia de las clases" para el EQUIPO EXCEL, ZIP, archivos compartidos). Sección 3 y CLAUDE.md actualizados con el archivo nuevo. |
| 2026-10-15 | WORD   | W11 (segunda parte), misma rama: con los seis CSV de referencia de la tutora para Cerveza se rehace `exportar_csv.py` en dos juegos. `CSV/maqueta/`: las tablas del Word, una por gráfica del capítulo de cadenas de valor (InsumTot, InsumosNacionalesImportados, ComparativoInsumos, VAB, Demandas con dos bloques, Clientes), solo el agregado, título igual al de la gráfica en el Word con el nombre editorial, leídas con `parse_instot`, `parse_origen`, `parse_comparativos`, `parse_demandas` y `parse_clientes` de `reporte_mip.py` (por eso `exportar_csv.py` importa `reporte_mip`). `CSV/hojas_excel/`: el volcado completo de la primera parte. Números sin ceros de relleno (100, 16, 2.7) como en sus archivos. 21 carpetas, 0 discrepancias. Prompt 06 v0.2 con la comparación y los pendientes CSV-1 a CSV-7. Los dos prompts y los seis CSV de la tutora se versionan sin modificar en `prompts/referencias/csv_tutora_2026-10-15/` (misma regla que el resto de `prompts/referencias/`: no se tocan). |
| 2026-10-15 | WORD   | W11 (tercera parte), rama `word-csv-censos`: `CSV/maqueta/` incluye los doce indicadores de Censos con lo que dibuja cada gráfica del Word (primer bloque = agregado; 05 y 09 completos; 12 todos los bloques), título igual al de la gráfica. Para no duplicar textos, los doce títulos del capítulo de Censos de `reporte_mip.py` pasan a un diccionario único `TITULOS_GRAFICA_CE` (+ `titulo_grafica_ce`) que usan el Word y el exportador; el Word regenerado es idéntico párrafo por párrafo. 36 CSV por industria, 21 carpetas, 0 discrepancias. Prompt 06 v0.3; CSV-7 resuelto (falta que la tutora confirme el recorte). |
| 2026-10-16 | AMBOS  | Clave SCIAN de la industria, rama `word-csv-clave-scian` (E14 + W12, acuerdo Lázaro–Alejandro): la tutora mandó doce CSV de Calzado (seis tablas por rama y por clase; guardados sin tocar en `prompts/referencias/csv_tutora_2026-10-16/`). Cotejo por código: 202 cifras iguales salvo tres "Resto" (Top 15 contra Top 10, 9.4). Lo que faltaba era la clave SCIAN: sus tablas se encabezan con "3162 - Fabricación de calzado" y las nuestras solo con el nombre editorial. Etapa 1 (`motores/mip_por_industria.py`, archivo del EQUIPO EXCEL, editado por Lázaro con acuerdo de Alejandro): `unidad_clave` y filas "Código rector", "Nombre rector" y "Nivel rector" en Validacion (contrato 5.5), sin tocar cálculos ni hojas de datos. Word: línea "Clave SCIAN 2018 de la industria: …" bajo el encabezado (prompt 03 v2.7, P-11). CSV: clave en el título de las seis tablas de cadenas de valor y columna de unidad en Demandas (prompt 06 v0.4). Corrida completa: opción 3 (6) y opción 2 (15), 21 Word y 21 juegos de CSV, 0 discrepancias; aviso en las cinco industrias sin rector (9.42). Hallazgos para otros: origen del total de "impactos" (9.40), tablas por clase (9.41), la tutora usa el bloque A de Demandas (nota en W9) y errores en sus archivos (prompt 06). |
| 2026-10-19 | AMBOS  | E11, E13 y W8, rama `censos-oraciones-importancia` (acuerdo Lázaro–Alejandro en la reunión de ese día; Lázaro edita `motores/generar_indicadores_SELECTOR.py`, archivo del EQUIPO EXCEL, como en E12 y E14; Alejandro revisa el PR). Excel 01 de Censos con dos hojas nuevas de valores (5.6): `Oraciones` (un campo por oración comparativa, con regla y origen) e `Importancia_clases` (participación de cada unidad en el total; 9.37 y CSV-4). `reporte_mip.py` escribe las ocho oraciones desde esa hoja (prompt 05 v0.6; ya no hay [PENDIENTE] de C-9); `exportar_csv.py` saca `ImportanciaClases_<Ind>.csv` y omite `Oraciones` (prompt 06 v0.5). Comprobado con las seis industrias de 02NOV25: verificación CE sin errores, 8 de 8 oraciones en cada Word, 15 cifras de Calzado iguales al ejemplo de la tutora. Se registra además que E10 estaba hecha desde el 4 oct 2026 (commit 60b646f) y cierra 9.22 (e). Pendiente nuevo 9.43: la tutora revisa los criterios. |
| 2026-10-20 | WORD   | PNG temporales, rama `word-graficas-temporales` (acuerdo Lázaro–Alejandro en reunión, por la petición de la tutora de no entregar carpetas de gráficas; la propuesta vino del lado de Alejandro): `reporte_mip.py` redibuja `graficas/` del MIP y de Censos si no existen, con las mismas funciones de `motores/` del paso 1, inserta y, con el Word guardado y completo, borra las dos carpetas; huella SHA-256 por carpeta en consola. Nada en `motores/`. Probado con las 17 industrias en dos corridas seguidas: la segunda redibujó y las huellas y las imágenes incrustadas en los 17 Word fueron idénticas a las de la primera. Contrato en 5.3; prompts 03 y 05 y LEEME al día. |
| 2026-10-20 | AMBOS  | Rama `alejandro/e7-codigo-rector` puesta al día con `main` por Lázaro, a petición del dueño del repo: el merge que traía (160a0cd) era de un `main` del 5 oct, así que la rama había perdido la consola legible (E12), la clave SCIAN (E14), las hojas Oraciones e Importancia_clases (E11/E13) y el exportador CSV, y GitHub la marcaba en conflicto. Se fusionó el `main` actual (único conflicto: este plan, se tomó la versión de main; la rama no traía notas nuevas) conservando los tres cambios de Alejandro: E7 (código rector en `mip_por_industria.py`), 9.12 (`safe_name` quita el prefijo numérico de la pestaña CE) y 9.38 (`zip_paquete` deja `CSV/` fuera del PAQUETE). En `zip_paquete` se corrigió un error de sangría de su commit cad07ac: el `return` quedaba dentro del bucle y el ZIP se cerraba con un solo archivo. Comprobado con las seis industrias: paso 1 sin errores, Word con clave SCIAN y 8 de 8 oraciones, PAQUETE con 13 Excel y sin CSV/. |
| 2026-10-20 | AMBOS  | Petición de la tutora (un solo ZIP por industria y sin carpetas de gráficas en la entrega), rama `paquete-sin-doble-zip`; Lázaro edita `ejecutar.py` y el motor de Censos (archivos del EQUIPO EXCEL) y el `LEEME.txt` compartido, Alejandro revisa el PR. (1) El motor de Censos ya no arma `ZIP_FINAL_<Ind>_Todos_los_Indicadores.zip` dentro de `Indicadores_CE/` (viajaba dentro del PAQUETE con los mismos 12 Excel repetidos) y borra el de una corrida anterior; `VALIDACION_FORMULAS.docx` queda suelto. (2) `zip_paquete` de `ejecutar.py` deja fuera del `PAQUETE_<Ind>_*.zip` las carpetas `graficas/` y los `.DS_Store` (constantes `CARPETAS_FUERA_DEL_PAQUETE` y `ARCHIVOS_FUERA_DEL_PAQUETE`). Los 20 PNG siguen en disco junto a cada Excel porque `reporte_mip.py` los inserta (contrato 5.3 y prompt 05 sin cambio). El ZIP general `resultados/ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip` (referencia del prompt 04) no se toca. Comprobado con las seis industrias: PAQUETE con 12 Excel CE + docx de validación + Excel MIP (+ CSV/ si existe), Word con sus 20 gráficas. Con 9.38 (Alejandro, mismo día) el PAQUETE tampoco lleva `CSV/`. |
| 2026-10-20 | EXCEL  | Rama `alejandro/9-22f-ya0`: cierra 9.22 (f). Comprobado con el lector del motor: YA0 = 0 en las 12 hojas de la MIP 2018; P.7 solo en las hojas Total (Demandas usa la Doméstica). Documentado en el prompt 01 y en el docstring de `componentes_df`. Sin cambios de lógica ni de cifras. |
| 2026-10-20 | EXCEL  | Rama `alejandro/cierre-9-25`: se cierra 9.25; todos sus incisos ya estaban atendidos (E4, PR #33, E11/W8). Comprobado con `ejecutar.py` opción 3 y `reporte_mip.py` con las 6 industrias: 12 PNG de Censos por industria y los 6 Word sin errores ni avisos. Solo documentación; sin cambios de código ni de cifras. |
| 2026-10-21 | EXCEL  | Rama `alejandro/9-22m-completo`: cierra 9.22 (l) y (m). (l): el traslape de 325411 en Química y Farmacéutica quedó documentado en `catalogo_industrias.py` con el PR #50 (`4b2a3a0`), según la indicación de la responsable que registra el README. (m): `7e1cd28` (también dentro del #50) solo dejó dos comentarios; se completa en `lector_mip.py` (identidades de las hojas Doméstica comprobadas el 20 oct, lectura por posición de UPPB y DI, salvaguarda del bloque B de Demandas) y en el prompt 01, Demandas. El AST de `lector_mip.py` sin docstrings es idéntico al de `main`. Comprobado con `ejecutar.py` opción 3: resumen idéntico al anterior (6 industrias, verificación OK; solo los avisos conocidos de 9.42, 9.28 y 9.29). Incluye el merge de `alejandro/plan-l649` (PR #51). Sin cambios de lógica ni de cifras. |
| 2026-10-22 | WORD   | Maqueta final de Calzado (97 págs) y enlaces de la tutora revisados; acuerdo Lázaro–Alejandro: tercer programa `series_inegi.py` (paso 1b) con IQY sin token, series repartidas por fuente (SCNM Alejandro, mensuales Lázaro), Word en el orden de la maqueta y por clase. Sección 6.3, pendientes 9.44 a 9.47, reparto en la sección 3 y cadena en 11.1. Detalle en `documentos/Maqueta_Calzado_y_plan_2026-10-22.md`. |
| 2026-10-22 | WORD   | Rama `word-modulos-prompt-07` (tarea W-A de 6.3): (1) `prompts/07_Series_INEGI.md` v0.1 BORRADOR, contrato propuesto de la etapa 1b para que el EQUIPO EXCEL lo corrija; (2) `reporte_mip.py` (2 988 líneas) partido en `word_lectores.py`, `word_formato.py` y `word_censos.py` moviendo bloques completos, sin editar funciones; `reporte_mip.py` los importa con `*` y sigue siendo el único programa que se corre; `exportar_csv.py` no cambia. Comprobado: los seis Word idénticos parte por parte (document.xml, medios, estilos) y los 226 CSV idénticos byte a byte frente a la corrida anterior. Archivos compartidos tocados avisando: `empaquetar.py` (los tres módulos entran al ZIP), README (tabla de archivos) y CLAUDE.md (dueño de los módulos). |
| 2026-10-22 | WORD   | Primer IQY real del Banco de Indicadores (tema 600917: PIB trimestral a precios de 2018, series 3162 y 31-33) en `datos/series/calzado/`, bajado por Lázaro; `pruebas/prueba_iqy.py` (solo librería estándar) lo lee sin token por POST, saca la tabla HTML por sus encabezados y guarda la copia CSV con fecha. Formato documentado en el prompt 07 (S-1 resuelto, 9.44 cerrado). Dato: último periodo 2025/04, variación anual de 3162 −6.2 %, participación 0.3 %. |
| 2026-10-22 | WORD   | Segundo IQY (EMIM serie 2018: personal ocupado total y remuneraciones medias reales por persona, 31-33 y subsector 316, 2007/01 a 2025/12) leído con `pruebas/prueba_iqy.py`. Hallazgo: en el Banco la EMIM llega solo a subsector para estos índices, no a la rama 3162 ni a clases que grafica la maqueta; las remuneraciones son índices, no pesos. Pendiente S-8 del prompt 07 para la tutora. |
| 2026-10-22 | WORD   | Tercer IQY (EMIM, rama "Manufacturas" del Banco, 17 series) leído: los índices de volumen físico, personal y remuneraciones llegan solo a subsector 316; "Personal ocupado total" en personas llega a 3162 y a las clases 316211 y 316213, las mismas que grafica la maqueta. Las variaciones de noviembre de 2025 calculadas con esas personas no coinciden con el texto de la maqueta (p. 76). Pendientes S-8 ampliado y S-9 nuevo en el prompt 07 para la tutora; 9.45 los incluye. |
| 2026-10-22 | WORD   | Cuarto IQY (INPC general e INPP general y 31-33, 1969/01 a 2026/02): el INPC general reproduce EXACTO la maqueta (144.3 y 4.0 % en febrero de 2026); el INPP "con petróleo y con servicios" da 133.8 y 1.3 % contra 133.6 y 1.1 % de la maqueta (probablemente usó "sin petróleo"). Genérico del INPC e INPP por rama y clase no están en el Banco: pendiente S-10 del prompt 07 para la tutora. Inventario de lo que sí da el Banco para la familia mensual: cerrado. |
| 2026-10-22 | WORD   | Quinto IQY (INPP sin petróleo y con servicios, 2003/12 a 2026/02): da 134.5 y 1.7 % en febrero de 2026, más lejos de la maqueta (133.6 y 1.1 %) que el INPP con petróleo (133.8 y 1.3 %). La variante exacta queda para la tutora (S-10); mientras, el programa usa el INPP con petróleo y con servicios, el de los boletines. |
| 2026-10-22 | WORD   | Se borran de `datos/series/calzado/` los dos IQY que no se usan (EMIM de la rama "coyuntura", contenido en el tercero; INPP sin petróleo, descartado). Quedan tres: `S1_S2_pib_trimestral_constantes`, `S4_S5_S6_emim_indices_316_y_personal_total_3162` y `S9_S10_inpc_general_inpp_general_3133`, cada uno con su copia CSV del día. Los hallazgos de los borrados siguen en el prompt 07. |
| 2026-10-22 | WORD   | Rama `word-clases-cadenas` (tarea W-D, parte de cadenas de valor): módulo `word_clases.py` con los lectores de los bloques por unidad de InsTot, Origen, Demandas y Clientes y las páginas/oraciones por clase (patrones A y B de la maqueta de Calzado). Sin cálculos: la "actividad principal" es la primera fila del bloque. Tablas por clase como tablas del Word con la paleta de la maqueta (P-14). Comprobado con las seis industrias: Cerveza idéntica; en las otras cinco los párrafos anteriores se conservan en orden y las cifras de Calzado coinciden con la maqueta. Pendientes nuevos P-12 a P-15 en el prompt 03; E19 sigue en manos del EQUIPO EXCEL (VAB con clases y oración comparativa). `empaquetar.py`, README y CLAUDE.md registran el módulo. |
| 2026-10-22 | WORD   | `documentos/Preguntas_tutora_2026-10-22.md` (+ .docx): once preguntas en una sola hoja para la reunión con la tutora (series EMIM por clase, índices desde absolutos, precios, corrientes o constantes, tramo; redacción y cierres de la maqueta; bases de Censos, catálogo, comercio exterior; pendientes viejos). 9.45 apunta a ella. |
| 2026-10-22 | WORD   | Rama `word-inicio-clasificadores` (tarea W-F): módulo `word_inicio.py` con las páginas Delimitación (p. 2), Importancia de las clases (p. 3, tabla desde la hoja `Importancia_clases` de E13) y Clasificadores (p. 97), en el orden de la maqueta (D-10). Solo lectura de Validacion, InsTot y el Excel 01. Comprobado con las seis industrias: párrafos anteriores conservados en orden. Pendientes P-16 a P-18 en el prompt 03 y pedidos a la etapa 1 (PNG ce13 y fila "Clase que destaca" en C-A; organismo y descripciones SCIAN en el catálogo). `empaquetar.py`, README y CLAUDE.md registran el módulo. |
| 2026-10-22 | EXCEL  | DELEGACIÓN DE LA TUTORA (comunicada verbalmente por la tutora a Alejandro el 21 oct; se presenta para su confirmación en la videollamada del 23 oct): las decisiones pendientes las toma el equipo con este orden: (1) si la maqueta VF de Calzado (19 oct 2026, `prompts/referencias/MaquetaCalzado26_VF.pdf`) lo resuelve, se siguen sus cifras y su metodología; la estructura del Word sigue la sección 6.3, acordada por Lázaro y Alejandro el 22 oct; lo demás del diseño del programa se conserva (lista en 6.3); (2) si no, una publicación del INEGI o las referencias de `prompts/referencias/`; (3) si nada lo resuelve, decisión del equipo con su criterio económico escrito en este plan. Solo se escala a la tutora lo que no se pueda justificar con evidencia. No cambia la propiedad de los archivos (sección 3). Cierres de este día con esta regla: fila siguiente. |
| 2026-10-22 | EXCEL  | Rama `alejandro/plan-cierres` (paso 1 de la matriz de cierre del EQUIPO EXCEL, con la delegación de la fila anterior). Cerrados: 9.4 (Top 10 + Resto, VF p. 38), 9.15 (la (a) ya estaba en el prompt 04), 9.16 (no en esta ronda), 9.28 (base tal cual, con su aviso de datos), 9.29 (C1, PR #54), 9.40 (la VF no trae Impactos) y 9.22 (h) e (i) con su razón económica; la (i) se comprobó en las seis industrias. En parte: 9.42 (código, C2, PR #55; sigue la decisión documental) y 9.43 (ventas por internet con el promedio simple de los estratos, C7a, PR #64, 37bc326; `FACTOR_VENTAS` se retira de 5.6 y 9.43). También: C9, la hoja Validacion dice que los PNG de `graficas/` son temporales (PR #63, 9b67eb4, prompt 02 v2.5); 9.13 escalado a la tutora; Tequila y Mezcal siguen con la MIP pendiente, como el README (aclaración en 5.5 y E8); lo que se conserva del diseño en 6.3 (del Excel, decisión del EQUIPO EXCEL; del Word, propuesta para el EQUIPO WORD, P-12); propuesta del EQUIPO EXCEL para el bloque A en 9.47, por confirmar con Lázaro; texto de 9.22 (i) llevado al prompt 02. Los PR #63 y #64 esperan revisión. Solo documentación. |
| 2026-10-22 | EXCEL  | C7a / 9.43: `motores/generar_indicadores_SELECTOR.py` sustituye la comparación de ventas por internet con el Total y `FACTOR_VENTAS` por la comparación estricta de cada porcentaje de estrato contra el promedio simple de los porcentajes con dato; se conserva el orden de estratos y el rótulo/origen de `Oraciones`. Validación real con `VariablesCE Requeridas_02NOV25.xlsx`: `ejecutar.py` opción 3 terminó con código 0 y verificación CE con 0 errores; los valores de `Oraciones` coincidieron con el cálculo directo desde la base; `reporte_mip.py` terminó con código 0 para las seis industrias. En 316219, "micro y pequeñas" resume los estratos seleccionados De 6 a 10 y De 11 a 50; no agrega todos los estratos micro. Pendiente la revisión manual de paginación de las secciones 1 a 4, 6, 7, 10 y 11 del capítulo de Censos y la actualización de `prompts/05_Reporte_Word_Censos.md` por el EQUIPO WORD. |
| 2026-10-22 | EXCEL  | Incidencia MIP separada de C7a: en TextilConfecc, Automotriz y Chocolate, la salida muestra "1 errores" seguido de "verificación OK". Se registra como pendiente independiente; no investigada ni corregida en esta rama. |
| 2026-10-23 | WORD   | Rama `word-revision-23oct`, respuesta a la revisión de Alejandro del 22 oct: (2) demanda intermedia y final del bloque A de Demandas en la industria, el mapa, la sección 8 y las clases (antes bloque B; Calzado 16.4 / 83.6 y clases 89.2 / 82.5 / 60.4 / 74.4 / 80.8 como la maqueta VF); (4) nota de inversión en la sección 7 cuando FBKF del bloque C no es 0.0 (solo Automotriz hoy: 12.8 % y 0.7 %), P-20; (6a) el Word acepta cualquier rótulo "Resto de las …" y lo escribe tal como venga, P-13 resuelto; (6b) `word_inicio.py` lee los cinco campos de "Clase que destaca" de la rama `alejandro/ca1-clase-destaca`, probado con una copia simulada; (7) graficas/ del MIP se borra también sin carpeta Indicadores_CE; (3) preguntas para la tutora depuradas (sin cierres de la VF ni 9.28 / 9.29); (5) el comparativo del VBP a tres filas se hace en Comparativos y su PNG, el Word escribe lo que venga (P-19). Pedido al EQUIPO EXCEL: pastel `demanda_ab` al bloque A. Revisión del PR C9 (`alejandro/c9-png-validacion`): aprobado, no toca filas que lea el Word. |
| 2026-10-23 | WORD   | Rama `word-censos-clases-lectura` (W-D Censos, parte de lectura): oraciones por clase en las secciones 5, 8 y 12 del capítulo de Censos (prompt 05 v0.7, "Oraciones por clase de lectura directa"), con lectores nuevos en `word_censos.py` que recorren todos los bloques de los Excel 08, 05 y 12. Sin cálculos. Comprobado con las seis industrias: Calzado reproduce las cifras de la maqueta VF (p. 62, 74 y 89); Cerveza solo con la industria. Pendientes de la etapa 1: campos comparativos por clase en Oraciones y PNG por clase (E20). |
| 2026-10-25 | EXCEL  | S-A, rama `alejandro/s-a-iqy-catalogo`: IQY `S3_vab_anual_ramas_corrientes` (108 claves; página 7 FIJA: `aamax=2024` editado a mano porque el Banco escribe siempre 9999) y `S7_S8_puestos_y_remuneracion_media_3162` (3 claves, sin tope); catálogo `datos/series/claves_series.xlsx` (134 claves, una fila por clave) con `pruebas/nombres_por_clave.py`, excepción en `.gitignore` y línea en `pruebas/LEEME.md`; copia CSV de S7-S8. Comprobado contra la maqueta VF: S3 da 0.3 % y lugar 59 de 86 (p. 7); S7 = remunerados + no dependientes reproduce la p. 75 de 2003 a 2023; S8 = media publicada / 12 / INPC promedio anual (base original) reproduce la p. 90 en 20 de 22 años; 2024 revisado por el INEGI en S7 y S8. D-6 resuelta para las series anuales; S-11 nuevo (páginas 75 y 90 sin FIJO). Hallazgo para S-B: el lector quita columnas por valores iguales y descarta 3231 y 3241 en S3 (y 316110 en S4_S5_S6); la copia CSV de S3 no se guarda hasta corregirlo. Prompt 07 v0.3, sobre la 0.2 del PR #69. |
| 2026-10-26 | EXCEL  | Rama `alejandro/ca-clase-que-destaca` (C-A1): trae el commit c0f91c1 de `alejandro/ca1-clase-destaca` (cinco rótulos "Clase que destaca" en la hoja Oraciones, los que ya lee `word_inicio.py` desde el #68) y la sección 5.6 los describe con su regla y su origen. La regla de respaldo por producción bruta (cuando ninguna unidad gana en las tres medidas) queda provisional hasta la decisión de la tutora; con ella, Calzado y Chocolate salen con "los tres porcentajes" y Automotriz, Cemento y TextilConfecc con "producción bruta". `alejandro/ca1-clase-destaca` se cierra cuando se abra este PR. |
| 2026-10-27 | WORD   | Rama `word-censos-clases-lectura`: el prompt 05 (v0.7) describe ya la regla vigente de ventas por internet (promedio simple de los estratos, C7a, PR #64) y deja de citar `FACTOR_VENTAS`; era lo que la bitácora del 22 oct pedía al EQUIPO WORD en 9.43. Solo documentación. La incidencia "1 errores" que anota la rama `alejandro/9-43-ventas` (base del 21 oct) no se reproduce en `main` el 27 oct: TextilConfecc, Automotriz y Chocolate dan 0 errores y 1 aviso. |
| 2026-10-28 | WORD   | Exploración de fuentes (acuerdo del 27 oct: cada equipo explora una vía y propone; nada se integra hasta decidir). `documentos/Exploracion_fuentes_series_2026-10-28.md`: el BIE ya no existe como sitio, es el Banco de Indicadores; la EMIM por clase (3162, 316211, 316213; no 316219) está en los tabulados interactivos de la EMIM, índices desde 2007 y absolutos desde 2018, solo XLSX; el INPC tiene la agrupación "38 Calzado" y cinco genéricos y el INPP la rama 3162 y las clases 316211 y 316219 (no 316213) en la herramienta de índices de precios, con IQY, INPP ya en base julio 2025; el SAIC trae los cinco censos por entidad hasta clase (XLS/CSV) y el DENUE filtra por clase. Resuelve S-8, S-9, S-10 y la pregunta 8 a la tutora; quedan la fórmula de remuneraciones en pesos (p. 91), la base del INPP y qué genérico del INPC. Propuesta: IQY donde exista (Banco e índices de precios), XLSX del tabulado EMIM con el lector de Alejandro, SAIC para Censos por entidad. Revisada la rama `alejandro/emim-xlsx-fuente` (28 oct): 11 pruebas OK, tabulado = IQY mes a mes en personal ocupado y volumen físico; choca solo en esta bitácora. Sin cambios de código. |
| 2026-10-28 | WORD   | IQY de índices de precios leído sin token (`pruebas/prueba_iqy_precios.py`): dirección `indicesdepreciosv2/Exportacion.aspx`, los corchetes del IQY son preguntas de Excel y se sustituyen por años; tabla con ocho filas de metadatos y meses "Ene 1969". INPP 3162 base julio 2025 en `datos/series/calzado/S10_inpp_3162_base2025.iqy` con copia CSV (549 meses, 1981/01 a 2026/09). El IQY del INPC salió de la base 2010 y se repite. Sección 6 del documento de exploración. |
| 2026-10-28 | WORD   | Avances que no dependen de la decisión de la vía: (1) `pruebas/lector_precios_iqy.py`, borrador del lector de IQY de índices de precios con la MISMA salida que `obtener_serie` del núcleo de Alejandro (probado con el INPP 3162: 6 series, 549 meses, en línea y con copia anterior; `describir_encabezado` del núcleo lee sus encabezados), para que al decidir solo se mueva a `motores/`; (2) prompt 03 v2.11: propuesta de las páginas 4 a 7, 75, 76 y 90 a 95 con las plantillas de la maqueta VF, los rótulos de `Oraciones` que el Word leerá y los PNG del prompt 07, insumo para el contrato 5.7 (9.46); pendientes P-21 a P-24 (genérico del INPC, base del INPP, clases no publicadas, "por cada persona ocupada"). Sin cambios en el programa. |
| 2026-10-29 | AMBOS  | DECISIÓN: vía híbrida de importación de series (IQY automático en Banco de Indicadores e índices de precios; XLSX manual mensual de la EMIM; SAIC por censo; sin API ni token), con archivos comunes por fuente y recorte por catálogo; abierta a probar aparte la descarga automática del XLSX de la EMIM. Texto completo en 6.3, "Decisiones tomadas". Se procede con el plan: Alejandro fusiona núcleo y EMIM y escribe 5.7; Lázaro familia mensual y precios sobre el núcleo y las páginas del Word (prompt 03 v2.11). |
| 2026-10-29 | WORD   | Archivos comunes de la decisión híbrida ya en `datos/series/comunes/` (IQY del PIB con 31-33 y 86 ramas, 1993 a 2026/02; IQY del INPC base 2018 con general, "38 Calzado" y cinco genéricos, 1970 a 2026/09; XLSX de la EMIM índices 2007 a 2026/08 y absolutos 2018 a 2026/08), con copias CSV; excepción en `.gitignore` para esos XLSX. Comprobado: el lector de Alejandro lee los XLSX nuevos sin cambios; "38 Calzado" reproduce la maqueta (1.7 % feb 2026; P-21 con evidencia); `pruebas/recorte_por_catalogo.py` recorta las 18 industrias del catálogo. Ajustes pedidos al IQY común del PIB: incluir totales de subsector y los sectores de servicios del catálogo. La descarga XLSX de la EMIM pide un correo al que el INEGI envía el archivo (paso manual mensual; anotar en LEEME). Sección 7 del documento de exploración. |
| 2026-10-29 | WORD   | Propuesta de genérico del INPC por industria para las 18 del catálogo (S-5 del prompt 07, P-21): regla agrupación / genérico / ninguno con aviso, tabla en la sección 8 del documento de exploración; sin genérico: cemento, construcción, autotransporte, mensajería y mezcal (quizá 106 Otros licores). IQY comunes preparados para descarga: INPP base 2025 con todo 31-33 (455 series) y PIB trimestral ampliado (117 series: total nacional, 23 y subsectores, 31-33 completo, subsectores 484, 492, 722 y 812; el PIB trimestral no publica ramas de servicios). |
| 2026-10-29 | WORD   | IQY comunes definitivos en `datos/series/comunes/`: PIB trimestral ampliado (117 series: nacional, 23 y subsectores, 31-33 con 21 subsectores y 86 ramas, subsectores 484, 492, 722 y 812; 1980 a 2026/02) e INPP completo base julio 2025 (453 series, 1981 a 2026/09). El INPP reproduce exacto las páginas 94 y 95 de la maqueta (3162: 126.0 y 3.0 %): la maqueta ya usa la base 2025, P-22 con evidencia. Hallazgo para el núcleo: un IQY de índices de precios que mezcla series de dos estructuras del árbol devuelve vacías las que siguen a la primera ajena (120 de 455); se quitaron a mano las dos claves de "Insumos de obras públicas" y el lector avisa por serie vacía. `recorte_por_catalogo.py` recorta PIB (con nivel superior cuando el Banco no baja), EMIM e INPP para las 18 industrias. Sección 9 del documento de exploración. |
| 2026-10-29 | WORD   | Página 91 (remuneraciones medias EMIM): con los absolutos del tabulado y el INPC se probaron tres construcciones (INPC del mes, nominal, INPC promedio anual) y ninguna reproduce 3.8 / 3.5 / 5.1 de la maqueta; tampoco el índice publicado (5.3 / 5.8 / 3.9). Sección 10 del documento de exploración y pregunta 2 a la tutora ampliada. S-9 sigue abierto; la página 91 no se programa hasta tener la fórmula. PR #75 fusionado (exploración de fuentes, archivos comunes, lector de precios, prompt 03 v2.11). |
| 2026-10-30 | EXCEL  | Rama `alejandro/nucleo-fila-vacia` (sobre `borrador/s-b-nucleo`, con `main` hasta el PR #76). El aviso "(fila vacía)" de cada descarga del Banco no venía del INEGI: `_Tablas` del núcleo no seguía los `</table>` y sumaba a la tabla de datos la fila espaciadora de la tabla de maquetación. Se corrigió `_Tablas` sin silenciar nada; prueba nueva `pruebas/test_series_inegi.py`. No se regeneró ninguna copia CSV: nunca tuvieron esa fila, S3 espera a `borrador/s-b-scnm` y la EMIM pasa al tabulado común (decisión del 29 oct). Pendientes: (1) la copia S4_S5_S6 del 23 oct da el aviso conocido "Quedan 17 series y el IQY pide 18"; el IQY se retira cuando `series_mensuales.py` lea lo común; (2) las remuneraciones del Banco no están en el tabulado común (S-9); (3) un periodo sin valores: el núcleo conserva la fila y el lector XLSX quita, con aviso, los meses sin dato de los extremos; se igualan al integrar `alejandro/emim-xlsx-fuente`; (4) `pruebas/prueba_iqy.py` y `pruebas/nombres_por_clave.py` conservan el lector anterior; (5) falta fijar el lugar de `borrador/s-b-scnm` en el orden de fusión; esta rama sustituye a `borrador/s-b-nucleo` como paso 1; (6) `CLAUDE.md`, línea 71, sobre `datos/`, choca con agregar copias de series: aclarar la redacción con Lázaro. Detalle en el prompt 07 (hallazgo del 30 oct). |
| 2026-10-30 | EXCEL  | Rama `alejandro/pastel-demanda-bloque-a` (9.47, parte del EQUIPO EXCEL): el pastel `demanda_ab` de `motores/graficas_png.py` lee el bloque A de Demandas (sin FBKF ni VarExist), las mismas celdas que el texto del Word; si un Excel viejo no lo trae, usa el B con aviso. En las seis industrias el pastel coincide con el texto y suma 100.0 (cambian Automotriz a 12.5 / 87.5, Calzado a 16.4 / 83.6 y TextilConfecc a 33.3 / 66.7; las otras tres no cambian). En los 93 Excel solo cambió la línea de Validacion que describe `demanda_intermedia_final.png` (además de la fecha de generación). Pendiente del EQUIPO WORD antes de fusionar: el subtítulo "Porcentaje respecto a la producción total" (`reporte_mip.py:934`), los comentarios de las líneas 909–911 y 927–928 y el aviso de la línea 938, que siguen diciendo "bloque B". |
| 2026-10-30 | WORD   | W-H, tarjeta de insumos (rama `word-tarjeta-insumos`): `datos/series/comunes/INSTRUCCIONES.md` con las instrucciones de descarga de las cinco bases comunes y de las copias CSV; `consola.py` (COMPARTIDO) gana `instrucciones_insumo` y `tarjeta_insumo`, que leen ese texto y lo muestran en recuadro cuando falta un archivo (solo presentación: localizan una sección por el renglón `Archivo:` y la reparten al ancho); `pruebas/recorte_por_catalogo.py` la usa en vez de seguir sin archivos. Probado con carpeta vacía (una tarjeta por base) y con las bases presentes (salida idéntica). Pedido a Alejandro: llamarla desde `series_inegi.py`. |
| 2026-10-30 | AMBOS  | Reunión: en `main` quedaron el núcleo de series (PR #77), el pastel del bloque A (PR #78, comprobado por el EQUIPO WORD en las seis industrias: mismas celdas que el Word) y la tarjeta de insumos (PR #79). Balance: MIP, Censos y Word estables; la decisión híbrida probada con archivos reales; cuello de botella: reescribir `series-emim-calzado` sobre el núcleo y escribir el 5.7. Lo que sigue por equipo y el orden de fusión quedan en 9.48. Decidido además que el genérico del INPC por industria va en el catálogo de industrias, campo `inpc` (6.3, DECISIÓN DEL 30 OCT). |
| 2026-10-30 | WORD   | W-B, familia mensual (rama `word-series-mensuales`, sobre `main` + `alejandro/emim-xlsx-fuente`, que necesita para la EMIM): `motores/series_mensuales.py` (S4, S5, S9, S10, `deflactar`; S6 vacía con motivo), `motores/lector_precios_iqy.py` (movido desde `pruebas/`), `pruebas/test_series_mensuales.py` (22 casos) y `pruebas/prueba_series_mensuales.py`. Reproduce la maqueta en feb 2026 (INPC 4.0/144.3; 38 Calzado 1.7; INPP 3162 3.0/126.0) y la variación EMIM publicada por el tabulado. Contrato de la parte mensual propuesto en 5.7 (lo confirma el EQUIPO EXCEL, 9.46). El tabulado EMIM común del 29 oct se bajó solo con renglones Dato; la próxima descarga mensual debe incluir también "Variación anual" como control (INSTRUCCIONES.md). Pedido al EQUIPO EXCEL: registrar en el prompt 07 el lector de precios en `motores/` y el estado de S6. |
| 2026-11-01 | WORD   | IQY común del INPC rebajado con los genéricos del campo `inpc` (PR #82 de Alejandro): `datos/series/comunes/S9_inpc_general_y_genericos_industrias.iqy` (15 series: general, 38 Calzado y 133 a 137, 206, 108, 24, 55, 210, 240, 74, 105; 1970/01 a 2026/09) con copia del 1 nov; sustituye a `S9_inpc_general_y_calzado`. Los 14 nombres coinciden exactos con el catálogo; `series_mensuales.py` ya da el genérico de 9 industrias (automotriz −0.4 %, cerveza 2.5 %, chocolate 8.9 %, farmacéutica 4.6 %, hule 0.4 %, juguetes 2.2 %, restaurantes 7.0 %, tequila −1.5 %, calzado 1.9 % en sep 2026). Falta "39 Limpieza de vestido y mantenimiento" (lavanderías): la selección preparada en el navegador no la encontró con ese nombre; comprobar el nombre exacto en el árbol del INPC y volver a bajar. Química y textil esperan a la tutora (P-21). Rama `word-series-mensuales`, que ya trae `main` con #81 y #82. |
| 2026-11-01 | WORD   | W-C y W-E, parte mensual (rama `word-series-paginas`): `word_series.py` (páginas 5, 76, 91 a 95) enganchado en `reporte_mip.py` después de "Importancia de las clases" (p. 5) y después de Censos (76, 91 a 95); lee `resultados/<Industria>/Series/Series_*_Resultados.xlsx` o la carpeta de `--series`; sin Excel omite y avisa. `pruebas/escribir_excel_series_provisional.py` vuelca `series_mensuales.py` a `resultados/<Industria>/Series/` (la ruta del definitivo; Validacion dice que es provisional) con la forma de 5.7, así `python3 reporte_mip.py` incluye las páginas antes del escritor del EQUIPO EXCEL. Prompt 03 v2.12. Las seis gráficas de series quedan [PENDIENTE] hasta `graficas_series.py` (EQUIPO EXCEL). |
| 2026-11-01 | WORD   | Raíz limpia (rama `word-carpeta-word`, pedido de Lázaro): los seis `word_*.py` pasan a la carpeta `word/` (`lectores`, `formato`, `censos`, `clases`, `inicio`, `series`) como espejo de `motores/`; solo cambian las importaciones y dos rutas relativas (consola y motores, un nivel arriba). `empaquetar.py` (COMPARTIDO) lleva `word` en CARPETAS y ya no lista los módulos sueltos. El Excel de la tutora `Todos los indices EMIM.xlsx` pasa de la raíz a `prompts/referencias/` (conserva las variaciones anuales publicadas, que el tabulado común no trae). Regla de la raíz en la sección 3. Los seis Word salen idénticos. |
| 2026-11-02 | EXCEL  | PR #85 (`alejandro/tarjeta-insumo`, 9.48 e) fusionado en `main` (27490ca): el núcleo `motores/series_inegi.py` devuelve `archivos_faltantes` (el IQY que no existe, o `<nombre del IQY>_AAAA-MM-DD.csv` si el INEGI no responde y no hay copia) y `pruebas/prueba_series_inegi.py` muestra para cada uno la tarjeta `consola.tarjeta_insumo`; `lector_emim_xlsx.tabla_indice` devuelve la lista vacía; prompt 07 v0.5 y `pruebas/test_series_inegi.py` ampliado. Fila anotada por el EQUIPO WORD (faltaba en ese PR). |
| 2026-11-02 | WORD   | Correcciones para el ZIP de la tutora (rama `word-correcciones-zip`; hallazgos de Alejandro del 1 y 2 nov): (1) el pastel de demanda final e intermedia lleva la línea de unidades "Porcentaje", como la maqueta VF p. 36 (con el bloque A la base ya no es la producción total; cierra la parte del EQUIPO WORD de 9.47); (2) `word/censos.py` cierra con salto de página la última sección del capítulo de Censos: sin él, "Clasificadores" (sin Excel de series, como en el ZIP) o la página 76 de series quedaban pegadas a la página de personal informal; (3) `reporte_mip.py` redibuja las gráficas temporales de Censos antes de armar la página 3: al correr el paso 2 por segunda vez, "Importancia de las clases" salía sin `ce13`. Prompt 03 v2.13. Comprobado con las seis industrias, dos corridas seguidas del paso 2 con y sin Excel de series: las dos corridas dan el mismo texto y, contra `main`, solo cambian la línea de unidades, el salto de página y la gráfica de la página 3 (cinco industrias; Cerveza no la lleva). |
| 2026-11-03 | AMBOS  | Acuerdos de la reunión del 3 nov (rama `acuerdos-2026-11-03`): (1) el programa del paso 1b se llama `ejecutar_series.py` (no `series_inegi.py`, que al importar chocaría con `motores/series_inegi.py`); (2) el EQUIPO WORD escribe, con revisión del EQUIPO EXCEL en el PR, las gráficas s01 y s02 en `motores/graficas_series.py` (barras del PIB trimestral a precios de 2018, VF p. 4; línea de la participación a precios corrientes, VF p. 6) y las oraciones por unidad de Censos (E20) en `motores/generar_indicadores_SELECTOR.py`, primero con las mismas reglas de la industria y después, como hipótesis para la tutora, las variantes que usa la maqueta por clase ("sobresale el estrato…", "excepto en el de…"); mientras esos PR estén abiertos, el EQUIPO EXCEL no edita esos dos archivos sin avisar; (3) cada PR lo aprueba el otro equipo antes de fusionarse, y en los PR apilados se borra la rama del fusionado antes del siguiente. Sección 3 y `CLAUDE.md` (COMPARTIDO) actualizados. |
| 2026-11-03 | AMBOS  | Reunión con la tutora: decisiones en 9.51 (reglas por rasgo y datos faltantes aprobados; manda la maqueta final salvo la sección de la matriz, que tiene maqueta propia por localizar; confidencial no aplica; participación a precios corrientes con valor agregado; falta el documento completo). `CLAUDE.md` (COMPARTIDO): dos reglas nuevas en "Reglas de desarrollo" (rasgos, nunca nombres de industria; participaciones con valor agregado a precios corrientes). |
| 2026-11-03 | AMBOS  | REGLA DE FUSIÓN, acordada por Lázaro y Alejandro por la tarde (sustituye la aprobación cruzada para todo de la mañana): un PR que solo toca archivos del equipo que lo abre, más archivos compartidos, lo fusiona su dueño y avisa al otro; uno que toca archivos del otro equipo necesita su aprobación. Así, el EQUIPO WORD fusiona el #98 (acuerdos) y el #102 (Censos por clase, solo `word/`, prompt 05 y plan); esperan la aprobación de Alejandro el #99 (S1 y S2: `motores/`, `datos/series/`), el #100 (B1 a B3: `series_mensuales.py`), el #103 (E20: `generar_indicadores_SELECTOR.py`) y el #104 (su commit de la p. 59); el #101 va encima del #100. `CLAUDE.md` (COMPARTIDO), "Trabajo en equipo". |
| 2026-11-02 | WORD   | Sección 1 de Censos por clase (rama `word-censos-tamano-clases`, sobre `main` con los PR #89 a #91): `word/censos.py` escribe, después de la oración de la industria, una oración por unidad con la propuesta por unidad de la hoja `Oraciones` (rótulos "<rótulo> (<código>)", formato adoptado por el EQUIPO WORD; contrato en 5.6) y, en página nueva después de la gráfica de la industria, una gráfica `ce01_tamano_<código>.png` por unidad con el título de la maqueta (VF pp. 47 a 49). Prompt 05 v0.8, sección "Sección 1 por clase". Comprobado con las seis industrias (paso 1 de nuevo, paso 2 sin Excel de series): Calzado da las oraciones de 316211 a 316214 idénticas a la maqueta y los cinco títulos de las pp. 48 y 49 (316219 nombra el personal y la maqueta no: es la regla de la etapa 1, 9.43); Automotriz con ramas, TextilConfecc con subsectores ("del subsector"), Cemento y Chocolate con clases; Cerveza sin cambio. Mismo día, galerías por unidad de las secciones 2 a 7, 10 y 11 (VF pp. 50 a 88): gráficas a 4.2" y tablas 06 y 07 una por página, título de la industria con la unidad; en Calzado entran las 40 imágenes por unidad; un [PENDIENTE] por sección para sus oraciones comparativas por unidad (E20). Pedidos al EQUIPO EXCEL: quitar de la nota de la hoja `Oraciones` "el Word todavía no la lee" y escribir las oraciones por unidad de esas secciones con el mismo formato. |
| 2026-11-03 | AMBOS  | DECISIÓN: el programa del paso 1b se llama `ejecutar_series.py` (propuesta de Alejandro, aceptada por Lázaro). No `series_inegi.py`: `ejecutar.py` y los módulos de `motores/` agregan esa carpeta a la ruta de búsqueda de Python y un archivo del mismo nombre en la raíz podría importarse en lugar del núcleo `motores/series_inegi.py`. Cambiados `CLAUDE.md` (COMPARTIDO), la regla de la raíz (sección 3) y 9.50 (g); el prompt 07 lo registra el EQUIPO EXCEL con su rama `alejandro/ejecutar-series`. |
| 2026-11-02 | WORD   | Reparto del 2 nov (6.3, aceptado por Alejandro) y W-I (rama `word-series-pib`): `motores/series_pib.py` (S1 PIB trimestral a precios de 2018, S2 PIB de las manufacturas y participación a precios corrientes), `pruebas/test_series_pib.py` (14 casos), IQY común nuevo `datos/series/comunes/S2_pib_trimestral_corrientes_nacional_23_31-33_y_servicios.iqy` con copia del 2 nov y su sección en `INSTRUCCIONES.md`; páginas 4 y 6 en `word/series.py`; el Excel provisional (`pruebas/escribir_excel_series_provisional.py`) lleva S1 y S2. Evidencia para cerrar D-5 en 9.45 (participación a precios corrientes, como la maqueta); pendiente nuevo 9.49 (industrias sin serie propia en el PIB trimestral); contrato de S1 y S2 en 5.7; prompt 03 v2.14; `CLAUDE.md` (COMPARTIDO) con el reparto nuevo. Con el Excel provisional, los seis Word salen idénticos a los de `main` salvo las páginas 4 y 6 (Calzado y Cemento con texto; las otras cuatro con [PENDIENTE] y su motivo). |
| 2026-11-03 | WORD   | Gráficas s01 y s02 en `motores/graficas_series.py` (archivo del EQUIPO EXCEL; acuerdo del 3 nov, revisión de Alejandro en el PR; rama `word-graficas-s01-s02`, sobre `word-series-pib` y `alejandro/ejecutar-series`): `s01_pib_trimestral.png`, columnas azules del PIB trimestral a precios de 2018 con miles separados por coma (VF p. 4), y `s02_participacion.png`, línea naranja de la columna derivada "Participación de <código> en 31-33 (%)" de S2, con el eje desde cero (VF p. 6); eje "1993 1T" cada tres trimestres, sin leyenda (una sola serie). Las siete gráficas de la familia mensual no cambian. `pruebas/test_graficas_series.py` arma el libro con la familia mensual y el PIB juntos (`ejecutar_series.juntar`) y compara las dos con la VF al 4T 2025: la participación da 0.3 como la maqueta; la variación del PIB da -6.2 contra -6.0 (el INEGI revisó el 4T 2025 después de la maqueta; diferencia conocida). 84 pruebas de series sin fallas. PEDIDO al EQUIPO EXCEL: agregar `series_pib.series_pib` a `FAMILIAS` de `ejecutar_series.py` (y sus patrones a `PATRONES_COMUNES`); sin eso la corrida real no escribe S1 y S2 y las pp. 4 y 6 quedan en [PENDIENTE]. |
| 2026-11-02 | WORD   | Hallazgos B1 a B3 de Alejandro sobre `motores/series_mensuales.py` (rama `word-series-b1-b3`, sobre `word-series-pib`): B1, la etapa 1 escribe el valor "No se publica" en los rótulos de un código que la EMIM o el INPP no publican (contrato 5.7) y `word/series.py` solo escribe la nota "no se publica(n)" ante ese valor; un vacío por otra causa (sin dato en el último periodo) lleva [PENDIENTE] con el motivo, y la oración del INPP ya no dice "no se publica" si la industria solo está sin valor. B2, si el recorte deja S4, S5, S9 o S10 sin tabla, todos sus rótulos van vacíos con el motivo real y la hoja lleva ese motivo, no "sin datos". B3, `ultimo_archivo` toma el más reciente por la fecha AAAA-MM-DD del nombre (o por la de modificación si el nombre no la trae) y avisa cuando hay varios; lo usan también S1 y S2 (`series_pib.py`). Pruebas: 8 casos nuevos en `pruebas/test_series_mensuales.py` y 2 en `pruebas/test_word_series.py` (nuevo); 73 de series en total. Prompt 03 v2.15. Con el Excel provisional los seis Word salen idénticos (hoy ningún caso se presenta). PEDIDO al EQUIPO EXCEL: que su escritor (`alejandro/excel-series`) deje "No se publica" tal cual en `Valor` y que el prompt 07 lo registre. |
| 2026-11-02 | AMBOS  | EXCEPCIÓN a la regla de PR (autorizada por Lázaro): los PR #90 (`alejandro/ce-graficas-por-clase`) y #91 (`alejandro/ce-tablas-por-clase`) se aprobaron y fusionaron, pero sobre su rama base y no en `main` (no se borró la rama del #89 antes de fusionar el #90, así que GitHub no cambió la base). Sus 9 commits entraron a `main` con la unión e5d087a, empujada directo. Antes se comprobó en una copia limpia: paso 1 con las 6 industrias sin errores, `prueba_ce_tamano_vf.py` (102 cifras) y `prueba_ce_por_clase_vf.py` (231 cifras) con 0 diferencias, y el texto de los 6 Word igual al de `main`; `prueba_ce_tablas_por_clase_vf.py` no se corrió (falta `pdftotext` en la Mac). Se borraron en GitHub `alejandro/ce-estratos-por-clase` y `alejandro/ce-graficas-por-clase`; `alejandro/ce-tablas-por-clase` sigue porque es la base del #92. Para los PR apilados: borrar la rama del PR fusionado (o cambiar la base a `main`) ANTES de fusionar el siguiente. Ese mismo día el PR #94 (correcciones del ZIP, EQUIPO WORD) se fusionó sin la revisión del EQUIPO EXCEL; se revirtió en `main` (5d5fe4e) y las mismas correcciones volvieron por un PR nuevo desde `word-correcciones-zip-revision`, para que Alejandro lo revise y lo fusione. Regla que se reafirma: los PR de un equipo los aprueba el otro antes de fusionar. |
| 2026-11-03 | WORD   | Páginas 7, 75 y 90 de series en el Word (rama `word-series-scnm-paginas`, sobre `word-series-b1-b3`): `word/series.py` escribe el ranking de las ramas (p. 7, con la nota fija de la maqueta sobre el valor agregado a precios básicos), los puestos de trabajo (p. 75, entre el encabezado "Personal ocupado" y la p. 76) y la remuneración media mensual por año a pesos de 2018 (p. 90, entre "Remuneraciones" y la p. 91), con los rótulos de `Oraciones` del prompt 03 ("Año del ranking", "Participación en manufacturas, año del ranking", "Lugar en el ranking", "Número de ramas", "Año puestos", "Puestos de trabajo, último año", "Variación anual puestos", "Año remuneraciones", "Remuneración media mensual, último año", "Variación anual remuneración media") y los PNG `s03_ranking.png`, `s07_puestos.png` y `s08_remuneraciones_anuales.png`. Sin las hojas S3, S7 y S8 cada página lleva [PENDIENTE] con el motivo (hoy en los seis Word con Excel de series). `pruebas/test_word_series.py`: dos casos nuevos con un libro sintético (redacción de la maqueta con cifras inventadas y [PENDIENTE] sin hojas). Prompt 03 v2.16. PEDIDO al EQUIPO EXCEL: S3, S7 y S8 con esos rótulos y esos PNG (prompt 07). |
| 2026-11-04 | WORD   | Archivos COMPARTIDOS (avisando a Alejandro; rama `compartidos-zip-series-csv`), 9.39: `empaquetar.py` mete en el ZIP de entrega `ejecutar_series.py` (paso 1b; `datos/series/` ya viajaba con `datos/`) y `exportar_csv.py`. `LEEME.txt`: paso 1b con `--actualizar` y la carpeta `Series/`, sección de `exportar_csv.py`, `datos/series/` en requisitos, `series_descargas/` y `CSV/` en el árbol de resultados, qué programas lleva el ZIP; se quitó una línea de prueba suelta al inicio ("Hola mundo", commit del 7 sep 2026). `README.md`: los cuatro programas en "Cómo se usa" y en la tabla de la carpeta. Falta el manual `documentos/Manual_de_Uso_y_Replicacion.docx` (queda en 9.39). Ningún programa cambia de comportamiento. |
| 2026-11-02 | AMBOS  | Barra Total en `ce03_ventas_internet.png` (rama `ce-total-p59-solo`: el commit de Alejandro de `alejandro/ce-total-p59`, aplicado solo sobre `main`, y la fila 4 del prompt 05, v0.8, del EQUIPO WORD): `motores/graficas_ce.py` dibuja el Total de la industria, como la maqueta VF p. 59 (Calzado 3.9 y los seis estratos; el prompt 05 decía "sin Total", que era la maqueta anterior). `pruebas/prueba_ce_industria_vf.py` compara las 7 barras con la VF (transcritas en `pruebas/vf_calzado_industria_ce03.csv`): 0 diferencias. En las seis industrias solo cambia ese PNG; los demás salen idénticos byte a byte. El Word no cambia de código: inserta el PNG tal cual. |
| 2026-11-05 | WORD   | Páginas 20 y 96 de la maqueta VF (rama `word-paginas-20-96`): la maqueta las deja sin datos (p. 20: título "Unidades económicas en los estados" y "DENUE" resaltado; p. 96: "Comercio exterior" con la lista de gráficas que llevaría) y el EQUIPO WORD decidió copiarlas tal como vienen, en su lugar y cada una en su página, y dejar su contenido para después (`word/inicio.py`, `pagina_sin_resolver_vf`; prompt 03 v2.18). Sale de las preguntas a la tutora la de la fuente de comercio exterior. Además, `word/series.py`: una página de series sin su hoja (S1 a S8) cierra su página después del [PENDIENTE] (`pagina_pendiente`); antes el capítulo de cadenas de valor quedaba pegado bajo el [PENDIENTE] de la p. 7 y la p. 76 bajo el de la p. 75. Seis industrias sin errores, con y sin Excel de series; solo cambian esas dos páginas y los saltos; pruebas de series sin fallas. |
| 2026-11-05 | AMBOS  | Reunión con la tutora y acuerdo Lázaro–Alejandro: la maqueta final queda en pausa y se integra la industria gráfica (rama 3231) al programa; sección 6.4 y pendiente 9.52. Alejandro explora y elige los tabulados de los Censos 2024 de la carpeta de la tutora y agrega 3231 a Parametros y al catálogo; Lázaro arma el Excel con formato de variables requeridas (`armar_variables_ce.py`, por escribir). Riesgo: el archivo grande no trae los estratos por tamaño. `CLAUDE.md` (COMPARTIDO): prioridad actual. |
| 2026-11-10 | WORD   | `armar_variables_ce.py` (rama `word-armar-variables-ce`; sección 6.4 y 9.52): arma la base de variables requeridas de una industria nueva con el libro del EQUIPO EXCEL (`Valores_Absolutos`), copiando los encabezados de una base vigente y cada cifra tal cual, con libro de origen (celda y fórmula del insumo) y relectura de las 150 cifras. "No disponible" no es cero: el renglón de un estrato sin ninguna cifra no se escribe (clase 323120, tres estratos agrupados por confidencialidad). Probado con `ejecutar.py` en una copia aparte: 12 Excel, 0 errores; válidos 01, 09 y 10 (01 idéntico a la hoja `Porcentajes` de Alejandro); el resto espera las variables que faltan y el pedido (f) de 9.52 (celda vacía leída como 0). Sección 3: archivo nuevo del EQUIPO WORD. |
| 2026-11-10 | AMBOS  | Informe del EQUIPO EXCEL sobre las bases de la industria gráfica (`documentos/industria_grafica/`: PDF versionado; inventario y avance en Excel, locales): sección 6.4 con lo que cambia el alcance (temas solo a nivel rama y con 4 estratos; informalidad por clase con 4 estratos; nunca repartir ni separar estratos), los hallazgos en las fuentes (96 dañado, 58 y 59, el 36, Cemento) y dos preguntas para la tutora en 9.52 (i) y (j). |
| 2026-11-10 | AMBOS  | Fin del stand-by de la base de 6 industrias (9.13 y 9.12 cerrados): la tutora entregó `VariablesCE_Requeridas_6_Industrias_VALORES_10nov26.xlsx`, ya en `datos/` (la de `en_espera/` se borró); solo cambia la columna U de tecnología digital y Sí + No = total de UE en todas las filas. Corrida de las 13 industrias y 10 Word sin errores. Pedido nuevo al EQUIPO EXCEL: alias de Juguete en el catálogo (9.53). Cada integrante copia la base nueva a su `datos/` (no está en git) y borra su copia vieja. |
| 2026-11-10 | AMBOS  | Base de 6 industrias: la tutora indicó que la versión buena es `VariablesCE_Requeridas_6_Industrias_VALORES_10nov26.xlsx` (la misma que la LIMPIO, con valores en lugar de fórmulas; cifras idénticas). Ya está en `datos/` y la LIMPIO se borró; 13 industrias y 10 Word sin errores. Cada integrante deja en su `datos/` solo la de VALORES: con las dos, el paso 1 se detiene por hojas repetidas. 9.13 y la fila anterior corregidas con el nombre nuevo. |
| 2026-11-12 | WORD   | Versión final de la industria gráfica del EQUIPO EXCEL (`IndustriaGrafica_3231_etapa2_final.xlsx` y `Hallazgos_Industria_Grafica_3231.docx`, en `documentos/industria_grafica/`). `armar_variables_ce.py` lee su hoja `Plantilla_3231` (formato de la hoja de Calzado) además del formato de valores: 354 cifras, las 48 columnas que lee el motor reconocidas por encabezado y sección. Con `ejecutar.py` (prueba de marcador): sin ceros falsos 01, 06, 07, 08, 09, 10 y 11; con ceros falsos 02, 03, 04, 05 y 12, donde el motor lee vacío como 0. Detalle en 6.4; depende de 9.52 (f), (i) y (j). |
| 2026-11-12 | AMBOS  | Industria gráfica, sección 6.4: (a) acuerdo sobre el insumo: los datos que no existen van con texto en el libro del EQUIPO EXCEL (el programa lo reconoce y anota el motivo; una celda vacía no lo dice), los ceros reales como 0 numérico y nunca texto en la base que entra al motor (la prueba de Alejandro con textos lo detuvo; la de celdas vacías dio lo mismo que `armar_variables_ce.py` salvo 323120); (b) dónde se corrigen los ceros falsos en `generar_indicadores_SELECTOR.py`: `read_blocks_ws` (`valor or 0`) y, si la tutora lo aprueba, "Hasta 5" de informalidad desde el total de informales (44.5 % en la rama), como cifra derivada y regla por rasgo. |
| 2026-11-12 | AMBOS  | Decisión: se repara el cero falso del motor de Censos y se consulta a la tutora el hallazgo y si hay que distinguir el tipo de blanco en los Excel (9.52 k). Tabla de los cinco casos —cero real, confidencial, vacío sin explicación, dato que el INEGI no genera, estrato sin unidades— y cómo quedaría cada uno, en 6.4. |
| 2026-11-12 | AMBOS  | ACUERDO: el EQUIPO EXCEL arma la base limpia de variables requeridas con un programa suyo (reglas en 6.4) y el EQUIPO WORD la revisa: `armar_variables_ce.py` pasa a ser `revisar_variables_ce.py`, clasifica cada celda contra el libro con texto (cifra correcta, cero real, confidencial, no se genera, vacío sin explicación, sin unidades, error) y da un veredicto sin modificar nada. Mientras no exista el generador, `armar_variables_ce.py` sigue armando como respaldo. Pendientes 9.52 (l), (m) y (n). `CLAUDE.md` (COMPARTIDO) actualizado. |
| 2026-11-12 | WORD   | 9.52 (m): `armar_variables_ce.py` → `revisar_variables_ce.py` (rama `word-revisor-variables-ce`). Revisa la base limpia del EQUIPO EXCEL contra su libro, celda por celda, por unidad, estrato y columna; clasifica cada celda (cifra, cero real, no aplicable, confidencial, solo agregado, faltante, error) y da veredicto APROBADA / REVISAR / NO USAR con reporte en Excel. Base del #116: APROBADA (1 344 celdas). 11 pruebas sintéticas. `CLAUDE.md` (COMPARTIDO) y `pruebas/LEEME.md` actualizados. Se fusiona después del #116, que es el que arma la base. |
| 2026-11-12 | EXCEL  | Generador de la base limpia LISTO Y EN REVISIÓN (9.52 l; rama `generador-base-limpia`; (l) no se cierra ni se borra `TAREA_Alejandro_base_limpia_3231.md` hasta que el revisor del EQUIPO WORD apruebe la base). `generar_base_limpia.py` (raíz, archivo nuevo del EQUIPO EXCEL) lee la hoja `Plantilla_<código>` del libro del EQUIPO EXCEL y escribe `resultados/base_limpia/VariablesCE_<Industria>_<AAAA-MM-DD>.xlsx` con las reglas (a) a (g) de 6.4; la clave va en `--industria` (p. ej. `Grafica`) y se comprueba contra el catálogo solo si ya está dada de alta (el alta de 3231 y el alias de Juguete, 9.53, van en otra rama). Del motor solo usa `validar_estructura`; no lee `armar_variables_ce.py`. El título de la fila 1 sale de la plantilla, porque `ejecutar.py` junta como una sola industria las pestañas con el mismo título. Imprime el SHA-256 del libro leído para que el revisor confirme que es el mismo (el libro no se versiona; `.gitignore` sin cambios, se acuerda aparte). Con `IndustriaGrafica_3231_etapa2_final.xlsx`: 354 cifras (48 ceros reales) y 0 diferencias de valor contra la base de `armar_variables_ce.py` del 12 nov, emparejando por unidad, estrato y columna (1 200 celdas: 354 con número y 846 vacías en las dos). Solo difiere la forma: el título ("Industria gráfica (SCIAN 3231)"), la etiqueta "De 11 a   50" con los espacios de la hoja de Calzado y un renglón en blanco entre unidades, como en Calzado. PARA EL REVISOR (9.52 m): emparejar por unidad y estrato, no por número de fila; y openpyxl escribe 16 cifras significativas, así que 4 celdas cuyo valor guardado por Excel trae 17 (p. ej. 38274.626000000004, ruido de una suma) quedan como 38274.626 (la consola las lista); la base de `armar_variables_ce.py` trae los mismos valores. Pruebas: `pruebas/test_generar_base_limpia.py`, 17 de 17 con un libro sintético. Nombre del archivo (9.52 n): se usa el propuesto en 6.4 mientras se acuerda. |
| 2026-11-12 | EXCEL  | Catálogo (rama `catalogo-grafica`, por revisar; 9.52 g y 9.53 siguen abiertos): alta de la industria gráfica con la clave `grafica` (nombre editorial "la industria gráfica"; rector 3231; clases 323111, 323119 y 323120; sin `inpc`, por decidir con la tutora) y alias `"juguete": "juguetes"`. El nombre editorial no repite el título de la base ("Industria gráfica (SCIAN 3231)"): el título identifica la pestaña en `ejecutar.py` y el nombre editorial va dentro de la prosa del Word; lo que liga la base con el catálogo es la pestaña `Grafica`. Pruebas: `test_series_mensuales`, `test_series_pib` y `test_excel_series` (54 de 54); el MIP de la industria gráfica, armado en una carpeta temporal, sale con 3 clases, rector 3231 y `verificar_excel` sin fallas. Juguete no se probó de punta a punta: su base no está en el `datos/` de Alejandro. |
| 2026-11-10 | AMBOS  | Fin del stand-by de la base de 6 industrias (9.13 y 9.12 cerrados): la tutora entregó `VariablesCE_Requeridas_6_Industrias_LIMPIO_10nov26.xlsx`, ya en `datos/` (la de `en_espera/` se borró); solo cambia la columna U de tecnología digital y Sí + No = total de UE en todas las filas. Corrida de las 13 industrias y 10 Word sin errores. Pedido nuevo al EQUIPO EXCEL: alias de Juguete en el catálogo (9.53). Cada integrante copia la base nueva a su `datos/` (no está en git) y borra su copia vieja. |
| 2026-11-03 | WORD   | E20, fase 1 (rama `word-e20-oraciones-unidad`, sobre `word-censos-tamano-clases`; acuerdo del 3 nov, revisión de Alejandro en el PR): `motores/generar_indicadores_SELECTOR.py` (archivo del EQUIPO EXCEL) escribe en la hoja `Oraciones`, por unidad, los ocho rótulos comparativos de la industria con su código (5.6), con las mismas reglas sobre el bloque de la unidad y sin sus estratos sin unidades económicas (`_tendencia` y `_menor_mujeres` reciben los estratos que se comparan; los de la industria no cambian); `word/censos.py` los redacta con la plantilla de la industria ("En la clase …, …") y quita los 7 [PENDIENTE] por sección. Prueba nueva `pruebas/prueba_ce_oraciones_unidad_vf.py` con `pruebas/vf_calzado_oraciones_unidad.csv` (40 oraciones de la VF, pp. 50 a 86): 29 de 31 comparables iguales, 2 diferencias conocidas y 9 variantes para la tutora; `prueba_ce_tamano_vf.py` (102) y `prueba_ce_por_clase_vf.py` (231) siguen en 0 diferencias. Seis industrias sin errores y sin ningún [PENDIENTE] en Censos; Cerveza sin cambio. Prompt 05 v0.9. |
| 2026-11-04 | WORD   | Repaso "la VF manda" fuera de la sección de la matriz (9.51 d; rama `word-vf-textos`, sobre `word-e20-oraciones-unidad`): comparadas oración por oración las del Word de Calzado con el texto de `MaquetaCalzado26_VF.pdf`. `word/censos.py`: la oración de la industria empieza con "En <industria>," (pp. 47 a 89); pequeñas, medianas y grandes sin el rango y en orden de tamaño ("medianas y grandes"); la excepción de la tendencia en una segunda oración ("Sin embargo, las grandes presentaron menor porcentaje que las del estrato anterior", p. 65); financiamiento con el sujeto primero (p. 65); "en todos los estratos" (p. 82); última cifra con "por ciento" en las pp. 74 y 89, y en la p. 89 "En la clase … esta proporción fue de …"; además "el subsector" (antes "la subsector") y "el estrato" cuando es uno. `word/inicio.py`: "los términos Industria del calzado y Rama 3162" (p. 2). Prompt 05 v0.10 y prompt 03 v2.17. Se conservan, por lo que mide el indicador: ingresos por internet (advertencia 1 del prompt 05) y "establecimientos que contrataron personal con discapacidad" (la VF dice "personal con discapacidad contratado"). Sin cambiar porque piden un dato que el Word no tiene: el organismo de la delimitación (CANAICAL, P-16), "de dos clases" en los títulos de las pp. 94 y 95, el nombre del genérico del INPC (la VF dice "Calzado y otros tipos de calzado"; el INEGI publica "38 Calzado") y la mayúscula de "la Industria del calzado" (nombre editorial del catálogo, EQUIPO EXCEL). Seis industrias sin errores; solo cambia el texto de esas oraciones; pruebas de series y de Censos contra la VF sin fallas. |
| 2026-11-15 | AMBOS  | Decisión de la tutora (reunión del viernes 13 nov 2026, en persona; sin confirmación por escrito) sobre la nota del PR #118 (`documentos/industria_grafica/Preguntas_tutora_Industria_Grafica_3231.docx`). (3) Marcas por estatus (9.52 k), aprobada explícitamente: cero real `0`; confidencial `n.d.`; dato solo agregado `n.p.`; no aplicable (estrato sin unidades) `—`; faltante sin explicación: no se publica y bloquea el indicador que depende de él. (1) y (2): la tutora indicó usar toda la información disponible para completar el entregable; se toma como aprobación de la opción A en ambas, sujeta a ajuste si ella indica otra cosa. (1) Temas que solo existen para la rama (9.52 i): se publican para la rama 3231 con las micro en «0 a 10» y una nota; el motor tendrá que aceptar ese estrato, con prueba de regresión en todas las industrias, en una rama propia, no en `cero-falso`. (2) Informalidad «Hasta 5» (9.52 j): se registra como método del módulo de Censos, calculada una sola vez e identificada como cifra derivada. Las preguntas quedan respondidas; su implementación sigue abierta. |
| 2026-11-16 | EXCEL  | Gráficas de columnas por estrato de la INDUSTRIA (`ce02_tecnologia`, `ce03_ventas_internet`, `ce04_financiamiento`, `ce08_ingresos_internet`, `ce10_sexo_estrato`, `ce11_discapacidad`): llevan bajo el eje la fila de tamaños (Micros, Pequeñas, Medianas, Grandes), como `ce01_tamano` y las gráficas por unidad, según la C-4 del prompt 05 ("los dos a la vez") y la maqueta VF (p. 50 y 59). La barra Total no lleva tamaño. Rama `ce-grupos-industria`, apilada sobre `cero-falso`. Mismos nombres y ancho; el alto pasa de 3.0 a 3.4 pulgadas, el mismo de `ce01_tamano` y de las gráficas por unidad. AVISO AL EQUIPO WORD: comprobar que cada sección siga cabiendo en su página. Los Excel no cambian (0 diferencias celda por celda); las 4 pruebas contra la VF, 0 diferencias. |
| 2026-11-16 | EXCEL  | Industria gráfica: el título de la fila 1 (B1) de `Plantilla_3231` y de `Plantilla_3231_Porcentajes` pasa a "Industria gráfica", sin "(SCIAN 3231)", como las otras 13 pestañas; Alejandro lo cambió a mano en Excel (únicas 2 diferencias celda por celda contra la copia congelada del 11 nov). Base regenerada con `generar_base_limpia.py`: `VariablesCE_Grafica_2026-11-16.xlsx` (SHA-256 a4349c3428ac…), que solo cambia `Grafica!B1` contra `VariablesCE_Grafica_2026-11-13.xlsx` (ec117696da6a…). Regresión de `main` en una copia aparte (sin tocar `datos/`): con la base nueva renombrada al nombre viejo, 0 cambios y 11 INFORMATIVO (fecha de la corrida); con su nombre nuevo, además las 11 `Validacion!B15` de los MIP, que anotan el nombre de archivo de las bases (registro del insumo, no cifras). El libro `IndustriaGrafica_3231_etapa2_final.xlsx` se versiona (excepción en `.gitignore`, por aprobar Lázaro en la revisión del PR) para que el revisor use el mismo archivo; SHA-256 c512e0db35c83019b0b43d715557ff27c33cfecd89749e5be518239d115799f9. Al copiar la base nueva a `datos/` (lo hace una persona) se SACA la vieja: no dejar las dos. Pendiente tras fusionar `cero-falso`: actualizar la huella de la base de Gráfica en `herramientas/verificar_bases.py`; Lázaro, su `LEEME_huellas.txt`. |
| 2026-11-17 | AMBOS  | ACUERDO Lázaro–Alejandro (reunión del 17 nov 2026) e implementación de la 9.52 (i), aprobada de palabra por la tutora el 13 nov (opción A, sujeta a ajuste; bitácora del 15 nov): rasgo «micro solo en 0 a 10». Por tiempo, la programa Lázaro en archivos de los dos equipos (`motores/generar_indicadores_SELECTOR.py`, `motores/graficas_ce.py`, `generar_base_limpia.py` y su prueba, del EQUIPO EXCEL; `revisar_variables_ce.py`, su prueba y `word/censos.py`, del EQUIPO WORD); el PR necesita el Approve de Alejandro. Rama `ce-cero-a-diez`, encima de `ce-grupos-industria` (que trae `cero-falso`) y de `grafica-titulo-gitignore`: se fusiona después de esas tres. QUÉ HACE: (1) `generar_base_limpia.py` escribe el renglón "0 a 10" solo con las columnas cuyas tres micro dicen "Solo en 0 a 10" más D (regla c de 6.4, cambiada); (2) el motor lo lee aparte (`b["cero_a_diez"]`, fuera de `b["rows"]`) y `filas_tema` lo usa en 02, 03, 04, 06, 07, 08 y 11 cuando el numerador del tema no tiene cifra en ninguna micro y sí en "0 a 10": la tabla trae Total, "0 a 10" (Micros), De 11 a 50, De 51 a 250 y De 251 y más; 01, 05, 09, 10 y 12 no cambian; las oraciones de tendencia y de ventas por internet usan esos mismos renglones; `verificar_ce` comprueba "0 a 10" + estratos de 11 o más = Total y D de "0 a 10" = suma de las micro; la hoja Fuente lleva una nota solo si la industria trae ese renglón; `sumar_bloques` suma "0 a 10" solo si todas las partes lo traen; (3) `graficas_ce.py` dibuja ese estrato con la fila de tamaños de un estrato por tamaño (columnas y tablas 06/07, de la industria y por unidad); (4) el revisor acepta el renglón y clasifica sus celdas (publicada solo en "0 a 10", cifra derivada D comprobada contra la suma de las micro, suma de las micro que no va en la base); (5) el Word nombra el estrato "micro (de hasta 10 personas)". RESULTADO: base DE PRUEBA `VariablesCE_Grafica_2026-11-17.xlsx`, solo en el `resultados/` de Lázaro (la definitiva la genera el EQUIPO EXCEL con el libro versionado del #123 y anota sus huellas antes de copiarla a `datos/`; 9.54) (407 cifras, 3 renglones "0 a 10": rama con 43 columnas y 323111 y 323119 con D, H, K, L, M; 323120 sin renglón porque sus micro son "No disponible" o "Solo a nivel rama"), revisor APROBADA (1 536 celdas, 0 errores). Regresión de las 14 industrias contra `ce-grupos-industria`, celda por celda: 0 diferencias en las 13 que no son la gráfica; en la gráfica solo cambian las tablas de la rama en esos temas (por ejemplo, tecnología 0 a 10 = 64.2 %, bancos 54.1 %) y vuelven 4 oraciones con cifras reales; identidades de "0 a 10" sin ninguna diferencia. Pruebas: generador 17/17 y revisor 14/14 (3 nuevas); `prueba_ce_industria_vf`, `prueba_ce_por_clase_vf` y `prueba_ce_tamano_vf` 0 diferencias contra la VF (340 cifras); `prueba_ce_tablas_por_clase_vf` no se pudo correr (falta `pdftotext` en la Mac). 11 Word sin errores. Al copiar la base nueva a `datos/` (una persona) se saca la del 13 nov. Sigue abierto: (j) «Hasta 5»; las páginas por clase de los temas que solo existen para la rama ponen [PENDIENTE] por PNG en lugar de la nota del rasgo "clase que una fuente no publica" (EQUIPO WORD). |
| 2026-11-17 | AMBOS  | Hoja `Tablas` del 09 (personal ocupado por sexo) y su gráfica `ce09_sexo.png`: el agregado de la industria va siempre en el PRIMER renglón y las unidades siguen en el orden de la base (convención acordada en la reunión del 17 nov; antes se ordenaban de mayor a menor participación de los hombres y el agregado caía en cualquier renglón: segundo en la industria gráfica, tercero en Automotriz). Mismo PR que la fila anterior (`ce-cero-a-diez`, archivo del EQUIPO EXCEL: necesita el Approve de Alejandro); contrato del prompt 05 (tabla de estructura y pedido 2) al día. Regresión de las 14 industrias: solo cambia el 09, con las mismas cifras en otro orden (la hoja `Base` cambia además las referencias de sus fórmulas); verificación 0 errores; 11 Word sin errores. El Word ya ubicaba el agregado por la columna Nivel. |
| 2026-11-17 | AMBOS  | 9.52 (j) IMPLEMENTADO (plan acordado con Alejandro; mismo PR `ce-cero-a-diez`, necesita su Approve): rasgo «informalidad solo en el total» en el motor (`informalidad_solo_en_total`). Si Hasta 2 y 3 a 5 no traen ninguna cifra de informalidad, el Total sí y ningún estrato de 6 o más trae una distinta de 0, los informales de «Hasta 5» del 05 y del renglón «Hasta 5 (suma)» del 12 son los del Total (cifra derivada por definición censal: todo informal tiene hasta 5 personas; la celda de cálculo apunta al Total con `=E3`, que `_valor_celda` ya evalúa); el denominador sigue siendo Hasta 2 + 3 a 5 del tabulado 37. Aviso metodológico por bloque en la verificación y nota en la hoja Fuente de 05 y 12. Industria gráfica: 05 = 44.5 (rama), 40.0, 44.4 y 48.9; 12, tasa de informalidad «Hasta 5» de la rama 36.3. Regresión de las 14 industrias: solo cambian 05 y 12 de la gráfica; verificación 0 errores; `ce05_informales.png` ya se dibuja; 11 Word sin errores. Prompt 05 al día. |
| 2026-11-18 | AMBOS  | ACUERDO Lázaro–Alejandro (reunión del 18 nov) sobre el encargo de la tutora: sección 6.5 nueva y pendientes 9.54 a 9.57 (estabilizar `main` con el orden de fusión de los PR abiertos y por abrir; auditoría cruzada; documentos de arquitectura propios en paralelo, cada quien con su IA, y luego uno del equipo; preguntar a la tutora qué es "el CMD"). Guía común con índice, tabla de revisión crítica, dictámenes, reglas de evidencia e instrucciones de arranque para la IA: `documentos/arquitectura/GUIA_documento_arquitectura.md` (sin conclusiones, para no sesgar los dos documentos). `CLAUDE.md` (COMPARTIDO): párrafo de prioridad al día. |
| 2026-11-18 | AMBOS  | Calendario (sección 6.5) y 9.58: Lázaro termina su servicio social el 18 dic 2026 y Alejandro continúa un poco más. Prioridad antes del 18 dic: `main` estable (9.54), auditoría cruzada (9.55), documentos de arquitectura (9.56), pendientes del Word que solo conoce Lázaro y TRASPASO del EQUIPO WORD a Alejandro (11 a 18 dic). Lo que falte de la maqueta completa sigue con Alejandro. 9.57 resuelto: "el CMD" es la consola de Windows (revisiones del programa desde ahí; va en la sección 6 de los documentos de arquitectura). |
| 2026-11-19 | EXCEL  | 9.54, paso 1: #121 (`cero-falso`) fusionado en `main` con merge commit (3fc99f8) y rama borrada. Lázaro lo revisó el 19 nov: sin objeción para fusionar; regresión con las 14 industrias, solo cambian las celdas que venían vacías. Corrida previa de `ejecutar.py` (opción 3, 14 industrias) sobre ed9080f, que ya traía `main` (4a924c8): 0 errores y verificación OK en todas. Gráfica, con la base del 13 nov que sigue en `datos/`: 958 avisos de datos (699 celdas vacías, 420 de ellas en las micro separadas, «Hasta 2», «3 a 5» y «De 6 a 10», que esa base no trae) y 16 de 40 PNG (24 sin dibujar: sin ninguna cifra publicada o, en 323120, sin los estratos de 11 en adelante); se espera que cambie con `ce-cero-a-diez` y la base del 17 nov. Observaciones no bloqueantes de Lázaro: (1) la resta de "ue" y "personal" en `agregado_de_pestana` → pendiente 9.59; (2) la huella de la base de Gráfica en `herramientas/verificar_bases.py` se actualiza al copiar la base del 17 nov (9.54); (3) Hule, clase 326212, "De 251 y más" viene vacío en la base: 85 avisos de datos, no se publica ni se rellena. |
| 2026-11-19 | EXCEL  | 9.54, paso 2: #122 (`ce-grupos-industria`) fusionado en `main` con merge commit (a4ac13d) y rama borrada. Corrida previa de `ejecutar.py` (opción 3, 14 industrias) sobre b67312a: 0 errores y verificación OK en todas; resumen, avisos y PNG idénticos a la corrida del #121. `ce02_tecnologia` y `ce10_sexo_estrato` de Calzado miden ahora 1500 × 680 px, como `ce01_tamano`. Aviso al EQUIPO WORD: comprobar que cada sección siga cabiendo en su página con el alto de 3.4. |
| 2026-11-19 | EXCEL  | 9.54: #92 (`alejandro/ce-total-p59`) cerrado sin fusionar: su cambio (barra Total en ventas por internet de la industria, VF p. 59) ya está en `main` por el #104, con la fila 4 del prompt 05 corregida; comprobado archivo por archivo. La rama se conserva por ahora. |
| 2026-11-19 | AMBOS  | `ce-cero-a-diez` al día con `main` (a21aef3, ya con #121, #122 y #123; solo chocó la bitácora, se conservaron las filas de los dos lados) y ajustes pedidos por Alejandro en su revisión previa al PR: (1) prompt 05 y comentarios del motor: la aprobación de 9.52 (i) y (j) fue verbal, en la reunión del 13 nov, tomada como opción A y sujeta a ajuste; (2) 9.52 (i) y (j) marcadas como resueltas con esa nota; (3) prompt 05, «Supuestos del motor»: se quita «una celda vacía de la base se toma como 0», que no aplica desde el #121; (4) `word/censos.py`, `personal_por_sexo_ce`: la hoja 09 ya no va ordenada por participación (el agregado va primero; el renglón se sigue buscando por nombre); (5) la base del 17 nov queda como DE PRUEBA: la definitiva la genera el EQUIPO EXCEL con el libro versionado del #123 después de fusionar esta rama y anota sus huellas antes de copiarla a `datos/` (9.54, 6.5); (6) corrida sobre esta rama ya al día, con la base de prueba del 17 nov: `ejecutar.py` (opción 3, 14 industrias) y `reporte_mip.py` (11 Word) sin errores; contra la corrida anterior de la rama, 0 diferencias en los 12 Excel de Censos de las 14 industrias, en los 11 Excel MIP (sin contar Validacion, que trae la fecha) y en el texto de los Word; pruebas del generador y del revisor OK. Paginación con las gráficas del #122 (EQUIPO WORD): contra `main` de antes del #122 (4a924c8), mismas páginas en los 11 Word, 6 a 10 páginas por Word con una gráfica a lo más 0.32" más alta (2.40"→2.72" o 3.74"→3.96"), ninguna imagen deformada; las galerías por unidad no cambian. Falta abrir un Word para confirmarlo a ojo. Acuerdo con Alejandro (19 nov): el commit común de los documentos de arquitectura es el de `main` después de copiar esa base a `datos/` y correr todo (9.54; guía, regla 6). `herramientas/verificar_bases.py` (creado por Alejandro): propuesta de que sea del EQUIPO EXCEL, por confirmar en la sección 3. |
| 2026-11-19 | WORD   | Rasgo «clase que una fuente no publica» en el Word (rama `word-clase-sin-tema`, apilada sobre #108; solo archivos del EQUIPO WORD): en las galerías por unidad de las secciones 2, 3, 4, 5 (ingresos), 6, 7, 10 y 11, si el bloque de la unidad en la hoja final del indicador no trae ninguna cifra y el del agregado sí, va la nota "Los Censos Económicos no publican este tema para <unidad>: el INEGI lo publica solo para <agregado>" en lugar del [PENDIENTE] por PNG, y se saltan sus oraciones por unidad; si ninguna unidad trae el tema, una sola nota por sección. Solo se lee si hay cifra (`unidades_sin_cifra_ce`); no se calcula. Prueba con los resultados de `ce-cero-a-diez`: en la industria gráfica, de 23 PNG faltantes quedan 2 y de 7 [PENDIENTE] queda 1; los Word de las otras 10 industrias, idénticos. Quedan en la gráfica `ce01_tamano_323120` y `ce10_sexo_estrato_323120` (la clase 323120 no trae los estratos de 11 o más, confidenciales: la gráfica por unidad se detiene, 9.52 h, EQUIPO EXCEL) y su oración de tamaño. Prompt 05 al día. |
| 2026-11-23 | WORD   | #108 (`word-e20-oraciones-unidad`) al día con `main` (a4b82ee, ya con el #124). Choques resueltos: (1) `motores/generar_indicadores_SELECTOR.py`, `_tendencia`: se juntan los dos cambios, el de `main` (compara los estratos en el orden de `_por_estrato_dict`, que trae "0 a 10" cuando el tema solo publica las micro juntas) y el del #108 (por unidad, solo los estratos con unidades económicas); por unidad, cada tema usa ahora las filas de `filas_tema`, como la industria, y `_estratos_con_unidades` sigue el orden de `orden_estratos` (rasgo «micro solo en 0 a 10» también por unidad; hoy no cambia ninguna cifra porque las clases de la industria gráfica no traen esos temas); (2) `word/censos.py`, `ESTRATO_PROSA`: se conservan los nombres sin rango del #108 («pequeñas», «medianas», «grandes»; repaso «la VF manda») y se agrega "0 a 10" = «micro (de hasta 10 personas)» de `main`; (3) bitácora: filas de los dos lados. Corrida con la base definitiva de la industria gráfica (`VariablesCE_Grafica_2026-11-21.xlsx`, huella 42b39648d106, ya en `datos/`) en `main` y en la rama: 14 industrias y 11 Word sin errores; contra `main`, solo cambian la hoja Oraciones del 01 (filas por unidad, E20) y el texto de los Word; las demás hojas de Censos y los Excel MIP, 0 diferencias. [PENDIENTE] del capítulo de Censos: de 7 a 0 en 8 Word, Hule de 8 a 2 y la industria gráfica de 31 a 42 (las oraciones por clase de temas que solo existen para la rama; las resuelve `word-clase-sin-tema`, que va después). Pruebas contra la VF: 340 cifras, 0 diferencias; generador y revisor OK. Necesita el Approve del EQUIPO EXCEL (toca `motores/`). |
| 2026-11-24 | WORD   | #108, «Request changes» de Alejandro (23 nov): en 323120 la oración de sexo decía «en todos los estratos» comparando solo las micro, porque la base trae solo el Total y las micro (376 de 400 unidades; el INEGI agrupa por confidencialidad los estratos de 11 o más). Corrección en `_estratos_con_unidades` (`motores/generar_indicadores_SELECTOR.py`): un estrato sin renglón solo se toma como «sin unidades» si los renglones presentes suman las unidades del Total; si no suman, o si el Total o un estrato presente no trae sus unidades, devuelve None y la oración por unidad no se escribe (tendencias de tecnología, financiamiento y discapacidad por `_tendencia_unidad`, y sexo). Regresión contra la corrida anterior del #108: solo cambian 323120 (sexo) y Hule 326212 (tecnología, financiamiento, sexo y discapacidad), cuyo «De 251 y más» viene con las unidades en blanco en la base aunque los demás suman el Total (53): antes se descartaba en silencio, ahora bloquea (regla del 13 nov: el faltante bloquea su indicador). POR DECIDIR (EXCEL y WORD): si ese caso se trata como estrato sin unidades porque la identidad lo garantiza, o se corrige la base. Pruebas contra la VF: 340 cifras, 0 diferencias; oraciones por unidad 29 de 31, como antes. |
| 2026-11-24 | AMBOS  | Reunión con la tutora y acuerdo Lázaro–Alejandro (24 nov): sección 6.6 nueva y pendiente 9.60. Prioridad: cerrar el motor con las 17 industrias (Excel para auditar, Excel de resultados, CSV y Word completo, con revisión humana de cada maqueta); PowerPoint y dashboard después. Faltan cinco industrias; Alejandro programa el armado de sus libros desde los tabulados; reparto por dueño de industria con revisión cruzada y muestra contra el tabulado; piloto Química; calendario al 18 dic. Commit directo a `main`, sin rama ni PR, a pedido de Lázaro (excepción; solo documentación). |
| 2026-11-24 | WORD   | Limpieza de `documentos/` (rama `docs-limpieza-preguntas`; integrada a `main` a pedido de Lázaro junto con la 6.6): se borran las notas de series para Alejandro del 29 y 30 oct (la rama `series-emim-calzado` se cerró, #74, y lo decidido está en 6.3) y las dos listas de preguntas (responsable, 3 oct; tutora, 22 oct, con sus .docx); las que siguen abiertas pasan a `documentos/Preguntas_tutora_2026-11-24.md`, ordenadas con la prioridad de la reunión del 24 nov (6.6, 9.60). Los archivos borrados siguen en el historial de git. `TAREA_Alejandro_base_limpia_3231.md` se queda para que la borre Alejandro al cerrar 9.52 (l): su condición (base aprobada por el revisor) ya se cumplió con la base del 21 nov. |
| 2026-11-24 | WORD   | Maqueta de la matriz de la tutora (24 nov; «hay que seguir los textos», «no dejen que la IA invente los textos», «revisen bien los resultados»): rama `word-textos-maqueta-mip`, 9.61. Frente a la maqueta de septiembre cambian tres cosas (sin la frase de compra-venta entre actividades de la industria, mapa nuevo de tres columnas además de la infografía, sin «SUGIERO REPENSAR ESTO»); el resto del texto y las gráficas son idénticos. `reporte_mip.py` copia sus oraciones palabra por palabra; «Destacan por ser 100% insumos nacionales» lee las actividades de Origen con Nacional % = 100.0 (en la cerveza son exactamente las tres de la maqueta; la columna Destacado elegía otras); comparaciones con su orden y redacción (`comparacion_maqueta`); una sola oración en el valor agregado; sin la línea de clave SCIAN. Frases que solo valen para una industria: `word/textos_industria.py` (las de la cerveza, copiadas de la maqueta); en las demás se omiten. Se quitan `destacados_origen`, `oracion_comparativa` y `es_bien`, que quedaron sin uso. Prueba nueva `pruebas/prueba_word_maqueta_mip.py`: el Word de la cerveza COINCIDE con la maqueta (77 de 80 oraciones iguales; 3 diferencias conocidas: consumo privado de los hogares, D-3, y subtítulo de la demanda, D-5) y no tiene oraciones de más. 11 Word sin errores; Excel idénticos; Automotriz, Chocolate, Juguete y Textil quedan con un [PENDIENTE] porque ninguna actividad es 100% nacional (D-2). Regla nueva en `CLAUDE.md` (TEXTOS DEL WORD). Preguntas D-1 a D-8 en `documentos/Preguntas_tutora_2026-11-24.md`. |
| 2026-11-24 | WORD   | Maqueta de la sección de la matriz de la tutora (24 nov) versionada en `prompts/referencias/ModeloMaqueta_MIP_2026-11-24.docx` (SHA-256 bb8d56839853…; la movió Claude a pedido de Lázaro desde la raíz). Es la referencia de los textos del capítulo de cadenas de valor y de `pruebas/maqueta_mip_cerveza.csv`; el `ModeloMaqueta_2.docx` de septiembre se conserva sin cambios. #128 (`word-clase-sin-tema`) y #129 (`word-textos-maqueta-mip`) fusionados (f7468dc). |
| 2026-11-24 | EXCEL  | #126 (`alejandro/series-pib-familias`) fusionado en `main` con merge commit (924b5e2): `ejecutar_series.py` conecta S1 y S2 (`series_pib`, PIB trimestral) después de la familia mensual. Antes se había cerrado por error en lugar de fusionarlo; se reabrió y se actualizó con `main` por merge (f4de4a0, sin conflictos). Pruebas de series: 85 de 85 (7 suites). `ejecutar_series.py` sin descargar (copias de `datos/series/comunes/`): 12 industrias, 0 errores; los 12 Excel de series traen las hojas S1 y S2, con datos en Calzado, Cemento, Gráfica y Hule (Restaurantes solo S1; las demás sin datos, con su aviso, 9.42 y 9.49). Calzado: −1.8 % (variación anual del PIB, 2T 2026) y 0.3 % (participación en las manufacturas a precios corrientes), como en la revisión de Lázaro. Base `VariablesCE_Grafica_2026-11-21.xlsx` en `datos/` con huella 42b39648d106 en `herramientas/verificar_bases.py` (OK con las seis bases); sustituye a la del 13 nov (ec117696da6a). Reemplaza al #125, cerrado sin fusionar. Pendientes que salen: (1) Lavanderías y la industria integrada Tequila y Mezcal no corren en series: el catálogo no reconoce su carpeta de `resultados/`; (2) decimales de la participación (observación de Lázaro en el #126, 24 nov: «A un decimal, la participación de industrias chicas pierde precisión (0.274 → 0.3). ¿Lo dejamos como la VF o usamos dos decimales cuando es menor a 1?»; RESUELTO el 24 nov: queda a un decimal, como la VF, fila siguiente); (3) en series corrieron 12 industrias, no 17. |
| 2026-11-24 | EXCEL  | Seguimiento del #131, con lo que Lázaro aceptó por WhatsApp el 24 nov: (a) `herramientas/verificar_bases.py` pasa al EQUIPO EXCEL por acuerdo con Lázaro del 24 nov (fila nueva en la sección 3; lo creó Alejandro el 15 nov en el #121 y el 19 nov quedó como propuesta por confirmar); (b) 9.54 se cierra: `alejandro/c3-origen` se guarda sin fusionar hasta retomar la maqueta (acuerdo Lázaro–Alejandro del 19 nov); los PR del orden de fusión, la base definitiva de la industria gráfica en `datos/` y su huella ya estaban hechos; (c) la participación de S2 (página 6) queda a un decimal, como la VF, por acuerdo con Lázaro del 24 nov (su pregunta del #126: Calzado 0.274 % se publica 0.3 %); no cambia el código, la oración ya va a un decimal. Pendiente (2) de la fila anterior marcado como resuelto. |
| 2026-11-24 | EXCEL | C7a (9.43): en `alejandro/c7a-pruebas-evidencia`, prueba focalizada de `_destacan_ventas` para promedio estricto, empate, falta de dato, universo cero y exclusión del Total; sin cambios de lógica. Evidencia reproducida leyendo `datos/VariablesCE Requeridas_02NOV25.xlsx`: antes/después para las seis industrias y para 3162, 316213 y 316219, con hoja, filas, columnas D/AG y fórmula en el documento de evidencia. Prueba: `python -m unittest pruebas.test_c7a_ventas_internet`. Evidencia (antes y después por industria y por unidad): `documentos/Evidencia_C7a_ventas_internet_2026-11-24.md`. |
| 2026-11-24 | EXCEL  | Rama `alejandro/catalogo-clave-normalizada`: `ejecutar_series.py` no reconocía la carpeta `Lavanderías` por su acento (`carpeta.name.lower()` dejaba «lavanderías» y la clave del catálogo es `lavanderias`), así que la industria se quedaba sin series y su Word sin esas páginas. Corrección por rasgo, para cualquier nombre con acento: `motores/catalogo_industrias.py` agrega `clave(nombre)`, con la misma regla de `mip_por_industria.safe_name` (descompone en NFD y quita las marcas, así una «í» compuesta o descompuesta da lo mismo; minúsculas; «_» en lugar de lo que no es letra o número), y `obtener()` la aplica antes de buscar; `ejecutar_series.industrias()` usa `catalogo.clave(carpeta.name)`. Prueba nueva `pruebas/test_catalogo_clave.py` (4 pruebas). Verificación sin tocar `datos/`, en dos copias de `main` (antes y después): 137 de 137 pruebas unitarias de `pruebas/`; `ejecutar_series.py` sin descargar pasa de 12 a 13 industrias y Lavanderías escribe su Excel de series (S9 y S10 con datos; PIB, participación y EMIM sin datos, con su aviso, 9.49); los Excel de series de las otras 12, iguales celda por celda; el Word de Lavanderías ahora trae las páginas de series, con 8 [PENDIENTE] que dicen su motivo (antes no las traía); `ejecutar.py` (14 industrias, 180 libros, 126 420 celdas) y `revisar_variables_ce.py` (base de la industria gráfica del 21 nov, APROBADA), 0 diferencias contra antes. Sigue fuera la industria integrada Tequila y Mezcal, que es otro problema (no tiene clave en el catálogo). Pendientes nuevos: 9.62 (WORD) y 9.63 (AMBOS). |
| 2026-11-25 | EXCEL  | 9.61 (c), lado EXCEL (rama `alejandro/destacado-regla-maqueta`): la columna F «Destacado» de Origen pasa a la regla de la maqueta de la matriz de la tutora (24 nov): «Sí» en cada actividad del cuadro con código cuya Nacional % vale 100.0 tal como está escrita, en el orden de la tabla, sin máximo y en todos los bloques; nunca el Total ajustado ni el Resto. Sustituye a la regla de la tarea E1 (tres proveedores, bienes antes que servicios, nunca 5613). No se excluye el suministro de personal (5613) mientras la tutora no responda D-7. `motores/mip_por_industria.py`: `destacados_origen` nueva, se quitan `SECTORES_BIENES`, `RE_SERVICIOS_EMPLEO` y `_es_suministro_personal` (nadie más los usaba) y se actualiza la línea de Validacion; prompt 01 y fila de la 5.4 al día. Prueba nueva `pruebas/test_destacado_origen.py` (5). Verificación sin tocar `datos/`, en dos copias de `main` (antes y después): 142 de 142 pruebas unitarias; `ejecutar.py` con las 14 industrias, 0 errores y el mismo resumen; 192 libros y 279 821 celdas comparadas: solo cambian la columna F de Origen (151 celdas) y esa línea de Validacion (11, una por Excel MIP); en los 41 bloques Destacado = la regla, y en el último bloque, exactamente las filas que hoy elige el Word (en Cerveza, 111193, 561330 y 484111, las de la maqueta); los 11 Word, mismo texto que con `main` (el Word todavía no lee la columna). Cambia la marca en las 11 industrias con MIP; el suministro de personal queda marcado en el último bloque de 5 de las 7 industrias con marca (5613 en Calzado, Cemento, Gráfica y Hule; 561330 en Cerveza), y Automotriz, Chocolate, Juguete y Textil no marcan ninguna (D-2). Orden de fusión: esta rama primero; después la del EQUIPO WORD, que vuelve a leer Destacado (9.61 c), con `ejecutar.py` vuelto a correr en medio. |
| 2026-11-26 | WORD   | Rama `word-destacado-series-pendiente` (9.61 c lado WORD y 9.62), después del #135 y del #136: (1) el Word vuelve a leer la columna «Destacado» de Origen para «Destacan por ser 100% insumos nacionales» (`destacados_origen(ws)` de nuevo en `word/lectores.py`; sección 3 de `reporte_mip.py`); ya no elige él las filas con 100.0. Si la hoja no trae la columna, [PENDIENTE] que pide volver a correr `ejecutar.py`; si ninguna fila está marcada, el [PENDIENTE] de D-2. (2) 9.62: sin Excel de series, cada tramo (pp. 4 a 7; pp. 75, 76 y 90 a 95) lleva el encabezado de la maqueta, un [PENDIENTE] con el motivo y salto de página; la consola pasa de nota a aviso y el resumen lo marca ⚠ «sin Excel de series». Ninguna oración nueva: los [PENDIENTE] solo dicen el motivo. Verificación con `ejecutar.py` (opción 3) y `reporte_mip.py` (11 Word) contra los Word de `main` (54bdfcc): mismas actividades citadas en las 11 industrias; cambia solo la redacción del [PENDIENTE] D-2 en Automotriz, Chocolate, Juguete y Textil; en esta copia, Gráfica, Hule, Juguete, Lavanderías y Restaurantes no tienen Excel de series y ahora lo dicen (antes Lavanderías y Restaurantes salían ✔). `pruebas/prueba_word_maqueta_mip.py` coincide (3 diferencias conocidas); 146 pruebas unitarias de `pruebas/` más 4 nuevas (`test_word_destacado.py`, 3; `SinExcelDeSeries` en `test_word_series.py`, 1); `exportar_csv.py` sin errores. Espera la revisión de Alejandro. |
| 2026-11-27 | WORD   | Pedido de Alejandro en sus revisiones del #108 (23 nov) y del #132 (25 nov): prompt 05 v0.11 documenta la regla de los estratos que faltan en las oraciones por unidad de las secciones 2, 6, 10 y 11 (tendencias de tecnología, financiamiento y discapacidad, por `_tendencia_unidad`, y sexo, por `_menor_mujeres`): si los renglones presentes no suman las unidades del Total, o falta alguna, la oración no se escribe (323120 y Hule 326212); las de las secciones 3 y 7 usan solo el Total y se siguen escribiendo. Pregunta A-7 a la tutora con la propuesta de Alejandro: que la base de Hule traiga 0 en todo el renglón «De 251 y más» de 326212 (hoy vacío en 50 de sus 51 celdas; los otros estratos suman las 53 unidades); el blanco bloquea 6 oraciones por unidad (tamaños, tecnología, ventas por internet, financiamiento, sexo y discapacidad). Acuerdo: los PR del EQUIPO WORD esperan la revisión de Alejandro (aunque sea un día) antes de fusionarse, porque él hereda el Word (6.5); queda también en la regla de fusión de `CLAUDE.md`. |
| 2026-11-27 | WORD   | Rama `word-seccion4-textos-aviso`, lo que Alejandro dejó para otro PR al aprobar el #137: (1) secciones 4 y 5 de cadenas de valor: si `comparacion_maqueta` no encuentra en Comparativos ninguno de los agregados que nombra la maqueta, la oración no se escribe y va [PENDIENTE] con el motivo (antes la 4 decía «fue None» y la 5 se omitía sin aviso); (2) la consola lista, en el resumen de cada Word, las frases propias de `word/textos_industria.py` que la industria no trae (hoy producto, destino_intermedia y clientes_intermedia en las 10 industrias que no son la cerveza; pregunta D-1); el Word no cambia. Verificación: los 11 Word idénticos a los de `main` (84c17e6); con `comparacion_maqueta` forzada a None en Cerveza salen los dos [PENDIENTE] y ningún «None»; `prueba_word_maqueta_mip.py` COINCIDE; 150 pruebas OK. Espera la revisión de Alejandro. |
| 2026-11-29 | AMBOS  | Sección 6.6: se agregan, bajo el calendario, las condiciones para pasar de semana y una PROPUESTA de Lázaro de en qué semana revisa cada uno las industrias del otro (Alejandro: Química del 8 al 12 dic y Farmacéutica del 15 al 18; Lázaro: Construcción del 8 al 12, y Mensajería y Autotransporte del 15 al 18). La propuesta queda POR CONFIRMAR con Alejandro en la revisión de este PR; las condiciones solo hacen explícito lo que el calendario ya suponía. Para que la IA de cada uno lea el calendario completo en el plan. 1 dic 2026: se incorporan los ajustes de Alejandro del 30 nov en el #139: 9.63 deja de ser condición del piloto (solo antes de armar la base de Tequila y Mezcal); dos revisiones separadas (base la misma semana y antes de `datos/`; Word la semana siguiente), con Química revisada por Alejandro del 1 al 5 dic; Farmacéutica armada al 12 dic y completa al 18; traspaso del 11 al 18 dic (no del 14); catálogo de Autotransporte (484, 4841 y 4842, este último solo en el catálogo según el #140) y Parametros con 3231 al cierre del 5 dic; orden de recorte que protege el mínimo; bases de Mensajería y Autotransporte antes del 15 dic; tabulados de las cinco ya en la carpeta de Alejandro (A-1 resuelta); Alejandro sin exámenes. Queda por repartir la semana del 8 al 12 dic. |
| 2026-11-30 | EXCEL  | Regularización de `0c73b2c` (27 nov), que entró directo a `main` sin PR: agrega la guía `documentos/Cómo trabajamos los Censos Económicos 2024 industria gráfica (rama 3231).md` (263 líneas), la receta para armar con el método de la gráfica las industrias que faltan (9.60 a). No cambia código ni datos. Se anota en el PR de `alejandro/catalogo-planeacion`; nada va directo a `main` (regla de fusión). |
| 2026-11-30 | EXCEL  | Inventario de los tabulados de los Censos 2024 para las cinco industrias (9.60 b). A-1 de `documentos/Preguntas_tutora_2026-11-24.md` RESUELTA: los tabulados ya los tenemos. Ruta local, fuera del repo: `C:\INEGI\Industria_Grafica\resultados\inventarios_5_industrias_2026-11-25\`, una subcarpeta por industria con `inventario_excels.xlsx`, `bitacora_revision.txt` y json (25 nov; Química el 27 nov en `quimica_15\`; `quimica_9clases_INCORRECTO\` no se usa). Los 96 tabulados están en `C:\INEGI\Industria_Grafica\archivos_censos\`; cada inventario procesó los 96 sin errores. Útil / parcialmente útil / no útil / revisión manual: Autotransporte (4841, 4842) 30/26/40/0; Mensajería (4921, 4922) 30/26/40/0; Construcción (236, 237, 238) 30/26/24/16, con 92 687 casos ambiguos (fila de Construcción); Farmacéutica (325411, 325412) 4/55/37/0; Química (15 clases) 4/55/37/0. En Farmacéutica y Química, financiamiento, discapacidad, ventas por internet y tecnología digital solo se publican por rama. |
| 2026-11-30 | EXCEL  | Insumo para 9.63: tabla comparativa SCIAN México 2023–SCIAN México 2018 del INEGI (https://inegi.org.mx/contenidos/app/scian/tablaxv.pdf; copia local fuera del repo, 5.2 MB, SHA-256 `b63b0983bdddfcde2e3ca55b1e1e8b7ad996b5a21a85d8356c0ed1b76dde7ccc`). Tabla comparativa I (2023→2018), p. 2 (p. 8 del PDF): «312144 Elaboración de tequila», p 1/2, → «312142 Elaboración de bebidas destiladas de agave (elaboración de tequila)»; «312145 Elaboración de mezcal», p 2/2, → 312142 (elaboración de mezcal). Tabla comparativa II (2018→2023), p. 20 (p. 26 del PDF): 312142 → 312144 y 312145, sin marca «p» (clases completas). Ningún otro renglón cita esos códigos: 312142 = 312144 + 312145 exactamente. No decide 9.63 (se ve con Lázaro el 1 dic); el catálogo de Tequila y Mezcal no cambia. |
| 2026-11-30 | EXCEL  | Química, decisión PROVISIONAL (se confirma con Lázaro el 1 dic; relacionada con A-5 y 9.42): la industria son las 15 clases de la Planeación (hoja `CatalogoPython`: tipo «suma», rol «componente», sin rector), incluida 325411, que también es de Farmacéutica a propósito (9.22 l). Tecnología, ventas por internet, financiamiento y discapacidad no se presentan para el total de la industria: solo se publican por rama, y las ramas completas de Química (3251, 3252 y 3253) cubren el 43.4 % de sus unidades económicas y el 86.9 % de su producción bruta total. Origen: cuadro GENNCE24_12 de los Censos 2024 (`47_gennce24_12 Clase3Var.xlsx`), renglones nacionales (00 EUM) de las 15 clases, columnas A (total de unidades económicas) y B (producción bruta total, millones de pesos): 1 376 de 3 167 unidades y 563 616.232 de 648 277.154 millones; las filas de rama 3251 a 3253 dan las mismas sumas. Esos temas llevan la nota «la fuente no publica este tema para la clase» (#128). Mismo criterio que la 9.49: no se reemplaza la industria por un nivel que no es ella. |
| 2026-11-30 | EXCEL  | Construcción (9.60 a): en los tabulados por entidad, el código del sector 23 choca con la clave 23 de Quintana Roo («23 Q. Roo»). Por eso el inventario del 25 nov marcó 92 687 casos ambiguos y 70 archivos para revisión (16 quedaron en «Revisión manual»). El programa de bases debe identificar el sector por la columna del código SCIAN o por el rótulo «Sector 23», nunca por el número suelto. |
| 2026-11-30 | EXCEL  | Rama `alejandro/catalogo-planeacion`: catálogo alineado con la Planeación de las 17 (hoja `CatalogoPython`). Autotransporte de Carga: 484 rector, y 4841 y 4842 desglose (antes solo 4841); nombre editorial «el autotransporte de carga» (antes «… general», que solo es 4841); con 484 gana serie del PIB trimestral (los CSV S1/S2 publican el subsector). Química: mismos 15 códigos, comentario con su origen. Tequila y Mezcal sin tocar (9.63). Cerveza y Lavanderías siguen sin rol `rector`: agregarlo cambia el texto y el agregado de Validacion. Planeación versionada en `prompts/referencias/Planeacion_17_Industrias_2026-10-05.xlsx` (copia sin modificar, SHA-256 `a56b7c3343e0404c542a9a193003995e2c8398cd9da2650c3cedfacc9c4d5a7a`). Verificación (30 nov): 150 pruebas de `pruebas/` OK; `ejecutar.py` (opción 3, todas) en la rama contra la misma corrida en `main` (0c73b2c), sin tocar `datos/`: mismo resumen de 14 entradas (10 con avisos, 0 errores), 884 archivos en los dos lados, 194 Excel iguales celda por celda salvo la hora de la corrida (Validacion!B5 de los 11 MIP), los PNG idénticos byte por byte, y los .docx y .zip iguales salvo los metadatos de fecha de Office y esa misma hora; solo cambia `registro.txt` (Química y Autotransporte no tienen base todavía). Series: `series_pib("autotransporte_de_carga")` con las copias CSV de `datos/series/comunes/` da S1 con 484 (segundo trimestre de 2026, variación anual 3.4 %); con solo 4841 la hoja quedaba vacía («el PIB trimestral del INEGI no publica el código 4841»); S2 sigue sin aplicar (no es manufactura, 9.49). Pendiente manual (Alejandro): `datos/Parametros_Industrias.xlsx` con las tres clases de Gráfica; 4842 no va en Parametros porque la MIP 2018 no lo publica por separado (su información ya está en la columna 4841) y el catálogo ya lo declara (fila siguiente). |
| 2026-11-30 | EXCEL  | 9.52 (b) CERRADO: Alejandro editó a mano `datos/Parametros_Industrias.xlsx` (filas 54 a 56) con las clases de Gráfica `323111` «Impresión de libros, periódicos y revistas», `323119` «Impresión de formas continuas y otros impresos» y `323120` «Industrias conexas a la impresión» (código como texto, nombres idénticos a los de la MIP 2018, hoja `TotalClase`), con nombre corto `grafica`; el rector 3231 sale del catálogo, como en las demás industrias. 4842 NO se agrega: la MIP 2018 no publica esa rama por separado (en `TotalRama` solo está 4841, la misma columna que el subsector 484, que ya incluye a 4842; `codigo_absorbido` de `motores/mip_por_industria.py`), y el catálogo ya la declara como desglose de 484. Respaldo previo, sin modificar: `C:\INEGI\respaldos\Parametros_Industrias_2026-11-30.xlsx`. Frente al respaldo, las filas 1 a 53 tienen los mismos valores (Excel solo volvió explícita la fuente Calibri 11 del encabezado; las filas nuevas quedaron en Arial Unicode MS 10, sin efecto en el programa). Huella (`herramientas/verificar_bases.py`, ESPERADAS): `a3785951e097` → `95ddcf4eaf32` (SHA-256 `95ddcf4eaf321fe167c8c554a8c0bff7e11325dad346c9b6fc8d8322bd7d9fc3`); `verificar_bases.py datos/` da las 6 bases OK. Comparación, con el código de esta rama (6215654) en una copia fuera del repo: opción 2 de `ejecutar.py` con el Parametros viejo contra el nuevo, las 15 industrias iguales celda por celda salvo la hora de la corrida (Validacion!B5), PNG idénticos, mismo resumen (5 con el aviso 9.42, 0 errores); aparece `grafica` con 3 unidades, 0 errores, sin aviso, rector 3231 (Rama) en Validacion. Sus cifras son idénticas a las de `MIP_grafica_Resultados.xlsx` de la opción 3; solo cambian el rótulo de la industria, la hora y la fuente de las unidades (Parametros en lugar de la base de Censos). |
| 2026-11-30 | EXCEL  | Diseño 9.60 (a), punto 9 b (#141), en la rama `alejandro/catalogo-planeacion` (#140): (1) campo nuevo `"planeacion": {"id", "tipo"}` en las 18 entradas de `motores/catalogo_industrias.py`, según la hoja `CatalogoPython` de la Planeación (los nombres no coinciden con las claves); Tequila y Mezcal llevan las dos el id 14, con la nota de que la Planeación las trata como una sola industria (9.63 pendiente); ningún programa lo usa para calcular. (2) `pruebas/test_catalogo_planeacion.py` (en `pruebas/LEEME.md`): comprueba el SHA-256 de `prompts/referencias/Planeacion_17_Industrias_2026-10-05.xlsx` y, por industria, códigos y su orden, roles («componente» = sin rol) y tipo («suma» = sin rector; «individual» = un rector o un solo código); lista cada diferencia. `DIFERENCIAS_APROBADAS`, con motivo y referencia: Cerveza (312120) y Lavanderías (8122) sin rol rector, porque cambiaría Validacion; Tequila y Mezcal, 312142 frente a 312144 y 312145 (9.63). Hoy salen exactamente esas tres; falla con cualquier otra y con una aprobada que ya no exista (comprobado poniendo rector a Cerveza en memoria). Comprueba que 325411 está en Química y en Farmacéutica y 325412 solo en Farmacéutica, en el catálogo y en la Planeación, y, con copias alteradas en memoria, que detecta orden, código faltante, rol, suma con rector, tipo y falta de liga. Verificación: 161 pruebas de `pruebas/` OK (150 + 11 nuevas); `ejecutar.py` (opción 3, todas) en la rama contra la corrida de `main` (0c73b2c) del mismo día: mismo resumen, 884 archivos, Excel iguales celda por celda salvo la hora de la corrida (Validacion!B5), PNG idénticos; solo cambian `registro.txt` y `registro_anterior.txt` (la opción 3 no lee Parametros). |
| 2026-12-01 | WORD   | Rama `revisor-sector-np`, lado WORD de las decisiones 2 y 3 del #141 (reunión Lázaro–Alejandro del 1 dic) para el piloto de Química: `revisar_variables_ce.py` (1) acepta la hoja `Plantilla_<clave del catálogo>` (p. ej. `Plantilla_quimica`) en una industria sin código rector, además de `Plantilla_<código>`; `Plantilla_<…>_Porcentajes` no cuenta porque no es una clave del catálogo (`es_plantilla`); los códigos de 2 y 3 dígitos (Construcción 23, Mensajería 492) ya se aceptaban; (2) lee la marca «n.p.» como solo agregado, para los temas que solo existen a nivel subsector o sector. Falta confirmar con Alejandro el renglón del bloque «Suma de las N clases» (el revisor toma como unidad las dos primeras palabras de la denominación). Verificación: la base de la industria gráfica del 21 nov sigue APROBADA con los mismos conteos que con `main` (1 536 celdas); `test_revisar_variables_ce` 19 pruebas (6 nuevas). El lado EXCEL (`generar_base_limpia.py`) es de Alejandro. |
| 2026-12-01 | AMBOS  | 9.58: Lázaro tiene un solo examen, el viernes 4 dic; Alejandro no tiene. Se aclara en la 6.6 que el último día hábil de cada semana del calendario es el viernes 4, 11 y 18 dic (el 5 y el 12 caen en sábado). |
| 2026-12-02 | EXCEL | PR #140, rama `alejandro/catalogo-planeacion`: se atiende la observación del EQUIPO WORD y se actualiza la huella de Parametros_Industrias.xlsx en `herramientas/verificar_bases.py`, de `95ddcf4eaf32` a `3cefdad64295`. Lázaro comprobó el contenido y la ejecución de la opción 3. Prueba de reconocimiento en la computadora institucional: `3cefdad64295 Parametros`. Cambio de una línea, sin modificar bases ni cálculos. |
| 2026-12-02 | EXCEL y WORD | Reunión de coordinación: Alejandro incorpora la propuesta de calendario de cierre al #139 (6.6), pendiente de consultar a la tutora el 3 dic; Lázaro unifica las dudas metodológicas de ambos equipos. Se acuerda fusionar los PR en orden y mantener comunicación constante. Meta propuesta: concluir las 17 industrias y el traspaso antes del cierre conjunto del 18 dic. |

## 11. Origen de los datos (acuerdo con la tutora, 28 sep 2026)

Toda cifra que entrega el programa tiene que poder rastrearse hasta la base del INEGI, y
cada decisión tiene que justificarse por lo que significa económicamente. Esta sección es
el mapa; el detalle vive en el prompt de cada etapa y en los comentarios del código.

### 11.1 Cadenas

    MIP      datos/MIP18Completa.xlsx + datos/Parametros_Industrias.xlsx
               → ejecutar.py, motores/lector_mip.py, mip_por_industria.py, comparativos.py
               → MIP_<industria>_Resultados.xlsx (+ graficas/*.png, motores/graficas_png.py)
               → reporte_mip.py → Word                      (detalle: prompts 01, 02 y 03)
    Censos   datos/VariablesCE Requeridas_02NOV25.xlsx
               → ejecutar.py, motores/generar_indicadores_SELECTOR.py
               → Indicadores_CE/01_ … 12_*.xlsx (+ graficas/ce*.png, EQUIPO EXCEL, 9.25)
               → reporte_mip.py, capítulo de Censos → Word    (prompt 05)

    Series   datos/series/<industria>/*.iqy (dirección de la consulta al Banco de Indicadores)
               → series_inegi.py, motores/series_inegi.py (núcleo), series_pib.py (S1, S2), series_scnm.py,
                 series_mensuales.py (desde el 29 oct, IQY y XLSX comunes en datos/series/comunes/)
               → datos/series/<industria>/*.csv (copia con fecha) → Series_<Industria>_Resultados.xlsx
                 (+ Series/graficas/*.png, motores/graficas_series.py)
               → reporte_mip.py, capítulos Producción, Personal ocupado, Remuneraciones y
                 Precios → Word                                 (prompt 07, por escribir; 6.3)

### 11.2 Bases de entrada

| Archivo | Qué es | Cómo se lee |
|---|---|---|
| `MIP18Completa.xlsx` | INEGI, Sistema de Cuentas Nacionales. Matriz de Insumo-Producto 2018, simétrica producto por producto, origen doméstico e importado. Millones de pesos a precios básicos (exportaciones FOB, importaciones CIF) | 12 hojas: Total, Doméstica e Importada por Sector, Subsector, Rama y Clase. Cierres: UETONI (insumos totales), UON (nacionales), UOIET (importados); filas B.1bV (valor agregado bruto) y P.1 (producción); demanda final CP, CG, P.51b, P.52, P.6, P.7 |
| `Parametros_Industrias.xlsx` | Lista del equipo: qué códigos SCIAN forman cada industria | Hoja Parametros: codigo_scian, nombre_completo_ref, nombre_corto (opción 2). En la opción 3 los códigos salen de las denominaciones del Excel CE |
| `VariablesCE Requeridas_02NOV25.xlsx` | Censos Económicos 2024 (C-5 del prompt 05, decidido el 29 sep 2026); una hoja por industria | Fila 3 de encabezados, bloques "Total de la actividad" + seis estratos por personal ocupado; columnas D a AY (tabla en el prompt 05) |

### 11.3 Hojas del Excel MIP: de dónde salen y por qué

| Hoja | Matriz y celdas | Decisión | Razón económica (propuesta del EQUIPO WORD; el EQUIPO EXCEL la confirma en el prompt 01, 9.22) |
|---|---|---|---|
| InsTot | Total, columna de la industria; base UETONI | Se resta el comercio (43/46) del denominador y del ranking | En la MIP el comercio registra márgenes de distribución, no un insumo que la industria transforme; dejarlo taparía a los proveedores reales |
| Origen | Doméstica (UON) e Importada (UOIET) sobre el total de Total, sin comercio | Nacional e importada se ajustan por separado | Mide la integración nacional de la cadena de proveedores |
| Demandas | Doméstica, fila de la industria; bloque B sobre UPPB | Doméstica y no Total; sin ajuste de comercio | La fila de la matriz Doméstica es el destino de lo que la industria produce en el país; la de Total mezcla importaciones del mismo producto y da demandas intermedias mayores a 100 |
| Clientes | Doméstica, fila de la industria, columnas de demanda intermedia, sin comercio | Doméstica | Mismo motivo: quién compra la producción nacional de la industria |
| VAB | Total: Insumos = UETONI, VAB = B.1bV | VBP = Insumos + VAB, no P.1 | P.1 incluye los impuestos netos sobre los productos que la industria paga por sus insumos; con Insumos + VAB las dos partes cierran en 100 y se lee cuánto de cada peso producido es valor nuevo |
| Comparativos | Industria: sus propios cálculos; agregados: hojas de nivel Sector | Servicios = 48-49, 51 a 81 y 93 (sin 22) | Reproduce la maqueta; la auditoría (9.15) lo confirmó |
| Todas | Código rector documentado o varias unidades SCIAN | Si existe rector documentado, el agregado usa directamente ese código; si no existe, se suman valores absolutos y luego se calcula el porcentaje; nunca se promedian porcentajes | El rector es la representación publicada de la industria en la MIP y los códigos subordinados quedan como desglose; sin rector documentado, sumar absolutos pondera por tamaño y evita dar el mismo peso a una unidad chica que a una grande |
| InsTot y Clientes | Top N + Resto | Resto = 100 − suma de los porcentajes ya redondeados | Presentación: esas tablas cierran en 100.0; no altera los cálculos |
| Origen | Top 10 + Resto | Resto = suma de los valores absolutos de proveedores fuera del Top 10; Nacional % e Importada % se calculan después de sumar sus absolutos domésticos e importados | Mantiene la interpretación económica de cada fila: primero se agregan montos y después se calcula la composición por origen; los porcentajes de proveedores distintos no se suman |

### 11.4 Dónde está el detalle

- Etapa 1 MIP: prompt 01 (especificación de hojas) y hoja Validacion de cada Excel.
- Etapa 1 Censos: prompt 05, "Origen de cada indicador" (numerador, denominador, columna de la base y pregunta económica de los 12 indicadores).
- Etapa 3 Word, capítulo de Censos: prompt 05, "Estructura según la maqueta" y "Cómo lo hace el programa", y los comentarios de `capitulo_censos` en `reporte_mip.py`.
- Etapa 3 Word: prompt 03, "Origen de cada cifra del Word" (sección por sección, con las cifras que el Word deriva) y los comentarios de `reporte_mip.py`; la consola imprime el Excel y las hojas leídas.
- Auditoría: prompt 04, 7.2 punto 10.
- Lo que falta documentar o decidir: de 9.22 queda (d) en parte, en un PR aparte del EQUIPO EXCEL; (h) e (i) se cerraron el 22 oct 2026 y Censos (n) a (s) el 2 oct 2026. 9.28 y 9.29 se cerraron el 22 oct 2026; sigue la decisión de 9.23.

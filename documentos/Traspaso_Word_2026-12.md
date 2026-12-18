# Traspaso del Word: de Lázaro a Alejandro (diciembre de 2026)

Escrito el 10 dic 2026 y actualizado el 18 dic 2026 para Alejandro, que desde el 18 dic queda como dueño del EQUIPO WORD
(PLAN_EQUIPO.md, sección 6.5 y 9.58). Dice qué recibes, cómo está armado, qué hacer en los casos
que se repiten y qué queda abierto. Lo que ya está en los prompts no se repite aquí: se señala
dónde está. Si algo de este documento contradice al código o a un prompt, mandan ellos; corrige
este documento.

## 1. Qué recibes

| Archivo | Qué hace | Contrato |
|---|---|---|
| `reporte_mip.py` | Paso 2: arma el Word de cada industria. Contiene el capítulo de cadenas de valor (secciones 1 a 8) y llama a los módulos de `word/` en el orden de la maqueta | prompt 03 |
| `word/lectores.py` | Lee las hojas del Excel MIP (InsTot, Origen, Demandas, Clientes, VAB, Comparativos, Validacion) | prompt 03, «Origen de cada cifra» |
| `word/formato.py` | Estilo: párrafos, encabezados, título y unidades de gráfica, fuente, [PENDIENTE], el mapa de encadenamientos, PNG temporales | prompt 03 |
| `word/inicio.py` | Páginas 2 (Delimitación), 3 (Importancia de las clases), 97 (Clasificadores) y las que la maqueta deja sin resolver (20 y 96) | prompt 03, tabla de apertura y cierre |
| `word/clases.py` | Páginas y oraciones por clase del capítulo de cadenas de valor (maqueta pp. 22 a 43) | prompt 03, W-D |
| `word/censos.py` | Capítulo de Censos Económicos (12 Excel CE y su hoja Oraciones) | prompt 05 |
| `word/series.py` | Páginas de series del INEGI (pp. 4 a 7, 75, 76, 90 a 95) desde el Excel de series del paso 1b | prompt 07, PLAN 5.7 |
| `word/textos_industria.py` | Frases que la tutora escribió para UNA industria (producto, destino, clientes, organismo de la delimitación) | regla del 24 nov (CLAUDE.md) |
| `word/estados.py` | Páginas de estados e históricos (pp. 8 a 20, 44 a 46, 78 a 81), desde `motores/estados_ce.py` (#157; regla del 1 % y «Resto» en el #176) | diseño de estados 4.2, sección J punto 6 |
| `exportar_csv.py` | CSV de las tablas del Word y volcado de las hojas del Excel; reutiliza los lectores de `word/` | prompt 06 |
| `revisar_variables_ce.py` | Revisa tu base limpia de Censos contra tu libro de trabajo; no modifica nada | 6.4, 9.52 |
| `menu.py`, `Programa_MIP.bat` y `Programa_MIP.command` | Menú de doble clic: abre los programas de siempre sin escribir comandos; no calcula ni borra nada. En `main` desde el 18 dic (#181). Pendientes tuyos: agregarlo a `empaquetar.py` y probar el `.bat` en Windows | `LEEME.txt`, `pruebas/test_menu.py` |
| `pruebas/test_word_*.py`, `pruebas/prueba_word_maqueta_mip.py` | Pruebas del Word | `pruebas/LEEME.md` |

## 2. Cómo se corre y qué lee

    python3 reporte_mip.py                 menú con los Excel MIP de resultados/ (Enter = todas)
    python3 reporte_mip.py <Excel MIP>     solo esa industria
        --outdir <carpeta>                 otra carpeta de salida (por omisión resultados/Reportes_Word/; #161)
        --series <carpeta>                 un Excel de series que no está en su lugar (pruebas)
        --industria <nombre>               nombre del archivo de salida

Insumos, todos en `resultados/<Industria>/` y todos los escribe el EQUIPO EXCEL:

| Carpeta | Qué toma el Word | Si falta |
|---|---|---|
| `MIP/MIP_<ind>_Resultados.xlsx` | todo el capítulo de cadenas de valor, el nombre editorial y el rector (Validacion) | no hay Word de esa industria |
| `Indicadores_CE/` | los 12 Excel CE, la hoja Oraciones del Excel 01 y `graficas/` | el capítulo de Censos va con [PENDIENTE] |
| `Series/Series_<ind>_Resultados.xlsx` | hojas S1 a S10 y su hoja Oraciones | cada página de series lleva su encabezado y [PENDIENTE] |
| `CE_Estados/CE_Estados_<ind>_Resultados.xlsx` (#157) | hojas Estados_*, Hist_*, Mujeres_Sectores y Oraciones | cada tramo pide correr `motores/estados_ce.py` |

Los PNG de Censos y del MIP se redibujan con `motores/` si faltan y se borran al terminar (PNG
temporales, 20 oct). Los Word no guardan nada en `resultados/` fuera de `Reportes_Word/`.

## 3. Orden del documento y de dónde sale cada tramo

El orden es el de `generar_reporte` en `reporte_mip.py` (búscalo por los comentarios `# 0.` a
`# 8.`). Encabezados del Word de Calzado, en orden: Delimitación, Importancia de las clases,
Producción (series), estados (#157), Encadenamientos productivos y generación de valor,
Proveedores estratégicos, Integración nacional e importada, Generación de valor agregado,
Encadenamientos hacia adelante, Componentes de la demanda final, Clientes estratégicos,
Características de las unidades económicas (Censos), Personal ocupado, Remuneraciones,
Inflación, Comercio exterior y Clasificadores.

La regla para encontrar el origen de una cifra: busca en el código el texto fijo de la oración.
Junto a cada párrafo hay un comentario «Origen:» con la hoja, el bloque y la columna. En los
capítulos de Censos, series y estados, la cifra sale de la hoja Oraciones por su RÓTULO exacto;
`grep` del rótulo en `motores/` te lleva a quien lo escribe.

## 4. Reglas que no se rompen

1. El Word no calcula: ni sumas, ni restas, ni orden, ni comparaciones. Si una oración necesita
   una cifra que no está en el Excel, se pide a la etapa 1 (tú) con un rótulo nuevo en Oraciones.
2. Textos palabra por palabra de la maqueta de la tutora. Lo que solo vale para una industria va
   en `word/textos_industria.py`, copiado de su maqueta. Ni una persona ni una IA redactan
   oraciones. Si los datos no encajan, [PENDIENTE] y pregunta a la tutora.
3. Un caso nuevo se resuelve como rasgo (dato del Excel o del catálogo), nunca con
   `if industria == ...`.
4. Un dato que falta se omite o va [PENDIENTE] con el motivo, y la consola lo lista en el resumen.
   Nunca se rellena.

## 5. Casos que se repiten

**Agregar una industria.** No hay que tocar el Word. Basta con que exista su Excel MIP (y, si se
quiere completa, CE, series y estados). Revisa en la consola el resumen de esa industria. Si la
maqueta de la tutora trae frases propias u organismo, cópialos a `word/textos_industria.py` con
el nombre editorial del catálogo como llave (en minúsculas, con artículo: «la industria del
calzado»).

**La tutora corrige un texto de la maqueta.** Busca la oración vieja en `reporte_mip.py` o en
`word/` y cámbiala por la nueva, carácter por carácter. Corre `pruebas/prueba_word_maqueta_mip.py`
si es del capítulo de cadenas de valor y actualiza el prompt 03.

**Cambias un rótulo o una hoja en la etapa 1.** El Word lee por rótulo exacto. Cambia la
constante en `word/` el mismo PR (o avisa) y anótalo en la bitácora y en el prompt 03; si no, la
página sale [PENDIENTE] con «la hoja Oraciones no trae …».

**Una página sale [PENDIENTE].** El texto amarillo dice el motivo y la consola lo repite en el
resumen. Casi siempre es una hoja o un rótulo que no llegó del paso 1 o 1b: corre de nuevo
`ejecutar.py`, `ejecutar_series.py` o el motor de estados antes de tocar el Word.

**Formato.** Título y unidades de gráfica: `titulo_grafica` (las unidades salen entre paréntesis
desde el #162). Fuente bajo la gráfica: `fuente` o la constante `FUENTE_*` del módulo. Que algo
no se separe de su gráfica: `keep_with_next`, ya puesto en `titulo_grafica`.

## 6. Estado al 18 dic 2026

En `main` (78142b1) ya están el motor de estados (#157), la herramienta de Datos Abiertos (#150),
el generador del libro de Censos (#151), la regla del 1 % y el «Resto» (#176), la variación publicada
de la EMIM (#183), la Delimitación sin organismo (#182), el menú de doble clic (#181),
las notas de alcance de las series S1 a S8 (#175), «Cadenas de valor» sin subtítulo (#174), los
servicios del 48-49 al 81 en la p. 78 (#171) y las frases de las maquetas del 9 dic. Con eso,
Calzado sale sin ningún [PENDIENTE]. Lo que todavía sale en amarillo en las demás industrias es
de uno de estos tipos; ninguno se arregla en el Word:

| [PENDIENTE] | Industrias | Quién | Cómo se cierra |
|---|---|---|---|
| Organismo de la Delimitación | las que no lo traen en `textos_industria.py` | la tutora, a mano | sección J, punto 9. Con el #182 (rama `word-organismo-omitir-2026-12-17`), la oración se omite y la consola avisa que va en la p. 2 (ya no es [PENDIENTE]) |
| INPC sin genérico (campo `inpc` del catálogo) | Gráfica, Textil, Lavanderías | enero | CCIF a 3 dígitos (sección J, punto 13). La p. 92 sale con el INPC general |
| Oración de estados con una sola entidad de 1 % o más | Hule, Juguete | tutora | la maqueta solo trae la oración en plural («las N entidades…»); preguntarle cómo va con una |
| Oraciones de Censos sin valor y 2 PNG | Gráfica (323120), Hule | EQUIPO EXCEL | celdas que la base no trae (E11, 9.25); P3 de la sección J (omitir sin nota) la tomaste tú |
| Ranking de las ramas | Automotriz, Chocolate, Juguete | tutora | su maqueta las compara de otra forma (Juguete, con dos ramas); decide ella cómo va |
| Series que la fuente no publica a ese nivel | industrias de varias unidades o de clase | ya con nota | el #175 cambió casi todos estos [PENDIENTE] por una nota de alcance; los que queden piden el código rector en el catálogo (9.42) |

**Ensayo de la corrida final (17 dic 2026).** `main` (873e9b0) más #151, #176, #177, #179, #180,
#181, #182 y #183, juntos en una copia aparte: sin conflictos salvo la bitácora; 633 pruebas OK
(108 omitidas por datos que esa copia no tenía); pasos 1 (14 industrias), 1b, estados y 2 (11
Word) con salida 0 y ningún ✖. [PENDIENTE] por Word: Calzado, Cemento, Cerveza y Restaurantes 0;
Automotriz 1 y Chocolate 1 (ranking: la maqueta las compara de otra forma, decide la tutora);
Juguete 2 (ranking con dos ramas y estados con una sola entidad); Hule 2 (estados con una sola
entidad); Lavanderías 2 y Textil 2 (genérico del INPC); Gráfica 4 (INPC y oraciones de Censos de
323120): 14 en total. Con los Word del 16 dic (antes del #175 y de estos PR) eran 78.

Estos 14 son del ENSAYO, hecho en una copia aparte y con las 11 industrias que tenían Excel MIP ese
día. No son la cifra final: se confirman con la corrida final sobre `main`, ya con todos los PR
fusionados y las bases nuevas en `datos/`, y el resultado por industria se anota aquí.

**Dos situaciones que no hay que confundir.** (a) Situación vigente: con las bases que hay en
`datos/` al 18 dic, el programa genera 11 Word; es lo que existe hoy en el equipo de cada quien. (b)
Copia de prueba: con las cinco bases nuevas agregadas en una carpeta aparte, genera 16. Los 5 Word
nuevos solo existen en esa copia; pasan a ser parte de (a) cuando copies las bases a `datos/` y
corras los pasos. Todo lo que este documento dice de «16 Word» y de los [PENDIENTE] de las cinco
industrias nuevas es de (b).

**Sin [PENDIENTE] no quiere decir validado.** El [PENDIENTE] solo marca los huecos que el programa
sabe detectar (un dato, una hoja o un rótulo que no llegó). Un Word con 0 [PENDIENTE] (Calzado,
Cemento, Cerveza, Restaurantes y, en la copia, Construcción y Autotransporte de carga) todavía
necesita que una persona valide su contenido: los textos contra la maqueta de esa industria, las
cifras contra el Excel, que las gráficas correspondan y que cada sección quepa en su página (la
paginación no se puede comprobar desde el programa). Lo mismo vale para la base de Censos del 10 nov,
que corre sin errores y aun así trae las diferencias de la revisión a ciegas (ventas por internet y
unidades en miles; ver el reporte del 18 dic).

**Industrias del catálogo sin Word al 18 dic 2026 (6 de 17).** El catálogo trae 18 claves; Tequila
y Mezcal cuentan como una sola industria, «bebidas de agave» (P5). El Word arranca del Excel MIP,
así que una industria sin ese Excel no tiene Word:

| Industria | Qué tiene hoy | Qué le falta para el Word |
|---|---|---|
| Bebidas de agave (Tequila y Mezcal) | Censos, series y estados por separado (paso 1 «solo CE») | Excel MIP (la matriz 2018 trae la clase 312142, las dos juntas) y decidir cómo se arma el documento único con la nota inicial a mano (P5) |
| Construcción | catálogo y base de Censos APROBADA el 18 dic | que Alejandro copie la base a `datos/`; después pasos 1, 1b, estados y 2 |
| Autotransporte de carga | lo mismo | lo mismo |
| Mensajería | lo mismo | lo mismo |
| Farmacéutica | lo mismo; APROBADA con la corrección del revisor (#184) | lo mismo |
| Química | lo mismo, y temas por rama (#151) | lo mismo; es la que más [PENDIENTE] deja (ver abajo) |

**Revisión de las cinco bases nuevas (18 dic 2026).** Lázaro revisó las bases del 17 dic de Alejandro,
cada una contra su libro, con `revisar_variables_ce.py`: las cinco salen APROBADA. Farmacéutica y
Química salían NO USAR por un hueco del revisor, no de las bases: en la clase 325411 (y en la 325220
de Química) «3 a 5» y «De 6 a 10» son confidenciales, así que las unidades económicas de «0 a 10»
también lo son y la base las deja vacías; el revisor exigía ahí una cifra. Está corregido, con dos
pruebas, en el #184 (fusionado el 18 dic).

Prueba en una copia aparte con las cinco bases (sin tocar `datos/`): paso 1 con 19 industrias y
ningún error; paso 2 con 16 Word. [PENDIENTE] propios de las nuevas, sin contar estados (esa copia
no corrió el motor de estados) ni organismo (no tenía el #182): Construcción 0, Autotransporte de
carga 0, Farmacéutica 2 (oraciones de la clase 325411 sin valor), Mensajería 6 (oraciones de la
rama 4922 sin valor) y Química más de 40 (PNG de Censos que faltan por no tener código rector,
oraciones sin valor, campo `inpc` del catálogo y ranking con 6 ramas).

**Corrida completa del 18 dic 2026 (copia de prueba, situación b).** `main` (0ad3343, ya con #183,
#176, #182, #177, #179 y #181) en una copia aparte, con las bases de `datos/` más las cinco nuevas: pasos 1 (19 hojas de
industria), 1b, estados y 2 con salida 0 y ningún ✖; 16 Word. [PENDIENTE] por Word, contados con
la opción «p» de `menu.py` (textos distintos):

| Industria | [PENDIENTE] | De qué |
|---|---|---|
| Calzado, Cemento, Cerveza, Restaurantes | 0 | |
| Construcción, Autotransporte de carga (nuevas) | 0 | |
| Automotriz | 1 | ranking |
| Chocolate | 1 | ranking |
| Juguete | 2 | ranking con dos ramas; estados con una sola entidad |
| Hule | 2 | estados con una sola entidad |
| Lavanderías | 2 | genérico del INPC (tarjeta y p. 92) |
| Textil | 2 | genérico del INPC |
| Gráfica | 4 | genérico del INPC (2); oraciones de Censos de 323120 (2) |
| Farmacéutica (nueva) | 2 | oraciones de Censos de la clase 325411 sin valor |
| Mensajería (nueva) | 6 | oraciones de Censos de la rama 4922 sin valor |
| Química (nueva) | 48 | oraciones de Censos sin valor (31), PNG de Censos que faltan (10), estados con una sola entidad (4), genérico del INPC (2), ranking con 6 ramas (1) |

Total 70: 14 en las 11 industrias de antes, igual que en el ensayo del 17 dic, y 56 en las cinco
nuevas (48 de Química). En Química conviene revisar primero los 4 de estados («1 entidad llega a
1 %» en la industria y en la clase 325110): puede venir de cifras confidenciales en los Datos
Abiertos y no de la maqueta. Cuando copies las cinco bases a `datos/` y repitas la corrida en tu
equipo debe salir lo mismo; si no, corrige esta tabla.

## 7. Estado de los PR al 18 dic

| PR | Qué | Estado |
|---|---|---|
| #151 (tuyo) | generador del libro CE y temas por rama en Química | fusionado el 17 dic |
| #183 | P13: la EMIM (S4 y S5) usa la variación anual que publica el INEGI | fusionado el 18 dic |
| #176 | estados: entidades de 1 % o más y «Resto de las entidades federativas» (P7 y P10); con una sola confidencial el «Resto» va n.d. | fusionado el 18 dic |
| #182 | sin organismo, la oración de la Delimitación se omite con aviso en lugar de [PENDIENTE] | fusionado el 18 dic |
| #177 | sección J: respuestas de la tutora del 16 dic como instrucciones (J-1, J-7 y J-9 ajustadas) | fusionado el 18 dic |
| #179 | `documentos/Fuentes_de_datos.md`: fuente, enlace y si es automática o manual; DENUE pp. 44 a 46 «por confirmar» | fusionado el 18 dic |
| #181 | menú de doble clic (`menu.py`, `Programa_MIP.bat` y `.command`) | fusionado el 18 dic. Te quedan `empaquetar.py` y la prueba en Windows |
| #184 | el revisor acepta vacías las unidades de «0 a 10» cuando una micro es confidencial (Farmacéutica y Química) | fusionado el 18 dic (`main` 78142b1) |
| #180 | este documento, el acta para la tutora y la propuesta de interfaz | en revisión; ya trae `main` |
| rama `word-concordancia-2026-12-18` | concordancia con el nivel SCIAN («el subsector», «los subsectores»), «del» y «al», y notas de series sin nombres internos; repara `prueba_word_maqueta_mip.py` | PR por revisar; es el último del EQUIPO WORD |

Los seis del 18 dic se fusionaron en el orden acordado (#183, #176, #182, #177, #179, #181), con 633
pruebas en verde antes de subir; después el #184, con 635. Solo chocó la bitácora y se juntaron las filas.

## 8. Lo que queda para enero de 2027

Todo sale de la sección J de `documentos/Preguntas_tutora_2026-11-24.md`; ahí está con más
detalle. Lo marcado «dudoso» se confirma con la tutora antes de programarlo.

| Tema | Qué hay que hacer | Dónde se toca |
|---|---|---|
| EMIM por clase (P13) | HECHO en el #183 (rama `word-p13-emim-publicada`): S4 y S5 leen la variación anual que publica el tabulado en lugar de calcularla; «NC» queda sin valor. Al bajar cada mes el tabulado de índices, que traiga «Dato» y «Variación anual» (si no, se calcula y avisa). S6 (remuneraciones por persona en pesos de 2018) sigue calculada: esa variación no la publica el INEGI | `motores/series_mensuales.py` |
| INPC (P14) | genérico o agrupación por CCIF (INPC 2018a) para cada industria; llena el campo `inpc` del catálogo. Lavanderías: genéricos 131 y 132; Gráfica no tiene genérico de impresión (decide la tutora); Textil: 03.1.2 y 05.2.1 | `motores/catalogo_industrias.py`, `motores/series_mensuales.py` (S9) |
| Comercio exterior (P17 y P18), p. 96 | balanza comercial por fracción y NICO (cubo mensual desde enero de 2023) y la tabla de correlación TIGIE–SCIAN (XLSX, contra SCIAN 2023: revisar clases que cambiaron) | módulo nuevo; hoy la p. 96 no tiene datos |
| DENUE (P8 y P9) | directorio por estado de la p. 20 con el programa en Python de Felipe (pedírselo). Las pp. 44 a 46 con el dato de 2025: dudoso | `word/inicio.py` (p. 20); las pp. 44 a 46 siguen con los Censos 2003-2023 |
| Bebidas de agave (P5) | Tequila y Mezcal en un solo documento: separados donde la fuente los separa (Censos), juntos donde no (matriz 312142, EMIM). Nota al inicio, escrita a mano | `motores/catalogo_industrias.py` |
| Base de 12 industrias (P6) | la tutora ofreció mandar el archivo; revisar la diferencia de Hule | `datos/` |
| API del INEGI | la tutora pidió revisar la API para el INPC y el comercio exterior. Hoy el equipo no usa API, tokens ni registro: decidirlo antes de empezar | decisión del equipo |
| Año de corte de S7 y S8 | la P16 ya lo resolvió (último dato disponible), que es lo que hace el programa. Sobra la nota «fecha de corte pendiente con la tutora (S-11)» de `NOTA_CORTE` | `motores/series_scnm.py` |

**Interfaz para quien no programa.** El menú de doble clic ya está en `main` (#181, fusionado el
18 dic): `Programa_MIP`, en `.bat` para Windows y `.command` para Mac, que abre
`menu.py`: fecha de la última corrida de cada paso, paso sugerido, todo en orden, [PENDIENTE] de
los Word, abrir su carpeta y ayuda. Cada paso abre el programa de siempre, sin escribir comandos,
y no calcula nada. Quedan dos
pendientes tuyos (el empaquetado y la prueba en Windows): meter `menu.py` y los dos archivos de doble clic en `ARCHIVOS_RAIZ` de `empaquetar.py` (con el permiso de ejecución del
`.command`) y probar el `.bat` en Windows. Si la tutora quiere botones, estas son las opciones
para enero, de menos a más trabajo:

| Opción | A favor | En contra |
|---|---|---|
| Ventana de escritorio con tkinter (viene con Python) | sin dependencias nuevas; doble clic en Windows; solo llamaría a los programas de siempre | se ve algo anticuada; es código nuevo que hay que mantener; confirmar que el Python de la tutora trae tkinter |
| App web local (Streamlit o Dash) | lo más usual hoy en equipos de datos; se ve moderna y se abre en el navegador | dependencia nueva (va contra `requirements.txt`) e instalación en cada equipo |
| Programa instalable (.exe) | el usuario no necesita Python | mucho trabajo para empaquetar y actualizar; excesivo para este proyecto |

Lázaro dejó una maqueta navegable de la ventana (industrias, pasos con «Córrelo» y «Sáltalo»,
avance, error con «Reintentar solo este paso», confirmación antes de reemplazar Word y cancelar).
Las capturas están en `documentos/propuesta_interfaz/`; la decisión es de la tutora y tuya.

Ya se cumplen y no hay que tocarlas: P4 («Medianas» en servicios), P11 (servicios en la p. 78),
P15 (remuneraciones deflactadas con el INPC general, `series_scnm.py` → `deflactar`) y P16
(último dato disponible).

Las preguntas anteriores que siguen abiertas están en las secciones A a G del mismo documento y
en el diseño de estados; la sección J dice cuáles ya contestó la tutora.

## 9. Pruebas

    python3 -m unittest discover -s pruebas      todas (en verde al 16 dic; sin `datos/` ni los tabulados se saltan las que los necesitan)
    python3 pruebas/prueba_word_maqueta_mip.py   textos del capítulo de cadenas de valor contra la maqueta

Antes de fusionar un cambio del Word: las pruebas y `reporte_mip.py` con todas las industrias
(Enter). Abre al menos un Word y revisa que cada sección quepa en su página: la paginación no se
puede comprobar desde el programa.

## 10. Lo frágil

- Lectura por rótulo exacto: un acento o un espacio distinto en Oraciones deja la página en
  [PENDIENTE]. Es a propósito (no adivina), pero es el error más común.
- `reporte_mip.py` sigue siendo largo (unas 1,280 líneas): el capítulo de cadenas de valor vive
  ahí y no en `word/`. Si lo vas a tocar mucho, el siguiente paso natural es pasarlo a
  `word/cadenas.py`, como se hizo con los demás capítulos el 22 oct.
- Las maquetas de 2025 (Automotriz, Cerveza, Chocolate, Construcción) y las de 2026 no redactan
  igual. El Word sigue a la VF de Calzado de 2026, salvo la sección de la matriz, que sigue la
  maqueta del 24 nov (decisión de la tutora del 3 nov).
- Nombre del archivo de salida «…_estilo_Automotriz.docx»: se conserva por compatibilidad
  (pendiente P-9 del prompt 03).

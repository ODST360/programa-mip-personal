# Exploración de fuentes para las series del INEGI: propuesta del EQUIPO WORD

28 de octubre de 2026 · Lázaro (EQUIPO WORD). Acuerdo del 27 oct: cada equipo explora una
vía de importación y entrega una propuesta; nada se integra al programa hasta decidir el
camino juntos. Alejandro explora los enlaces de la tutora (Banco de Indicadores, IQY) y el
tabulado de la EMIM que ella envió; este documento es la exploración de nuestro lado.

Cómo se hizo: lectura de páginas públicas del INEGI, sin descargar archivos, sin registro,
sin correo, sin token y sin API (regla del equipo). La revisión de las herramientas se hizo
con el navegador el 28 oct; el Excel de la tutora (`Todos los indices EMIM.xlsx`, consulta
del 28 oct 09:37) se leyó con openpyxl en solo lectura.

## 1. Hallazgo principal: el BIE ya no existe como sitio aparte

La dirección histórica del Banco de Información Económica (`inegi.org.mx/sistemas/bie/`)
responde "Página no encontrada" y redirige. Su manual de ayuda (diciembre de 2024) vive en
`inegi.org.mx/app/indicadores/doc/AyudaBIEv2.pdf`: el BIE de hoy ES el Banco de Indicadores
de los enlaces de la tutora. Las dos exploraciones llegan al mismo sitio para las series de
Cuentas nacionales. Lo que el Banco no tiene está en otras tres herramientas del INEGI.

## 2. Qué hay en cada herramienta para Calzado (3162, 316211, 316213, 316219)

| Herramienta | Dirección | Series útiles | Niveles | Periodo | Descarga |
|---|---|---|---|---|---|
| Banco de Indicadores | `inegi.org.mx/app/indicadores/` | PIB trimestral 2018 (S1, S2), VAB anual por rama (S3), puestos y remuneración media SCNM (S7, S8), INPC e INPP generales (S9, S10 generales), EMIM solo a subsector 316 | Hasta rama en Cuentas nacionales; EMIM hasta 316 | PIB desde 1993; SCNM anual 2003 a 2025 p1 | XLS, IQY, CSV, TSV. **IQY ya probado y leído por el núcleo** |
| Tabulados interactivos de la EMIM | `inegi.org.mx/app/tabulados/interactivos/?px=EMIM_NACIONAL_50&bd=EMIM` (índices) y `…px=EMIM_NACIONAL_0&bd=EMIM` (absolutos) | 22 índices base 2018 (personal ocupado, volumen físico de producción y ventas, remuneraciones medias reales…); absolutos: personas, remuneraciones en miles de pesos corrientes, horas, valor de producción | Sector, subsector, rama y clase. Hay 3162, 316211 y 316213; **no hay 316219** | Índices desde 2007/01; absolutos desde 2018/01; último 2026/08 (definitivo a 2025/12, revisado 2026/01 a 07, preliminar desde 2026/08) | **Solo XLSX** (es lo que envió la tutora) |
| Índices de precios | `inegi.org.mx/app/indicesdeprecios/Estructura.aspx?idEstructura=1120` | INPC por objeto del gasto: agrupación "38 Calzado" y sus cinco genéricos (133 Sandalias y huaraches, 134 Zapatos para hombre, 135 Zapatos para mujer, 136 Zapatos para niños y niñas, 137 Zapatos tenis). INPP por actividad SCIAN 2018, **nueva base julio 2025 = 100**: 3162, 31621, 316211 y 316219 (con productos 213 a 216); **no hay 316213 ni 3169**; sigue disponible la base julio 2019 (SCIAN 2013) | Genérico (INPC); clase (INPP) | INPC desde 1980/01 a 2026/09; INPP 3162 desde 2010/06 a 2026/09 | HTML, XLS, **IQY**, CSV, XML (SDMX) |
| SAIC, Censos Económicos | `inegi.org.mx/app/saic/` | Unidades económicas, personal ocupado, producción bruta y las demás variables censales, por entidad federativa | Hasta clase (316211 a 316219) | Censos 2004, 2009, 2014, 2019 y 2024 (años censales 2003 a 2023) con las mismas variables | XLS, CSV y "Descarga masiva" |
| DENUE | `inegi.org.mx/app/mapa/denue/` | Establecimientos vigentes por clase (316211: 3,961 en el país, edición CE 2024) | Clase | Edición vigente | Tiene descarga (no se abrió) |

Comprobaciones con el Excel de la tutora (tabulado EMIM, 2022/01 a 2026/08, 4 índices,
314 códigos): las variaciones anuales publicadas coinciden con las calculadas desde los
índices; el índice de personal ocupado total y el de volumen físico coinciden mes a mes
con los IQY del Banco en 31-33 y 316 (comparador de Alejandro, 56 de 56 meses). La
página 5 de la maqueta (volumen físico, diciembre 2025: −5.8 / −10.3 / 12.6) y la 76
(personal ocupado, noviembre 2025: −1.5 / −2.5 / 2.0) hoy dan otras cifras en el tabulado
(0.1 / −3.0 / 12.6 y −4.4 / −5.9 / 1.2) porque el INEGI revisó 2025: misma fuente, otra
fecha de consulta. La página 91 (remuneraciones medias, enero 2026: 3.8 / 3.5 / 5.1) NO
coincide con el índice de remuneraciones medias reales del tabulado (5.3 / 5.8 / 3.9): la
maqueta construye pesos de 2018 desde los absolutos, no desde ese índice.

## 3. Qué resuelve y qué sigue abierto

Resuelto (ya no se pregunta a la tutora, delegación regla 2: publicación del INEGI):
- S-8 (EMIM por clase): sale de los tabulados interactivos de la EMIM, índices desde 2007.
- Tramo de la EMIM: desde 2007 como la maqueta, con el selector de años del tabulado.
- S-9 (genérico del INPC): la agrupación "38 Calzado" y sus cinco genéricos están en la
  herramienta de índices de precios, con IQY.
- S-10 (INPP por rama y clase): 3162, 316211 y 316219 existen con IQY. El INPP general
  tiene las variantes "con petróleo y con servicios" y "sin petróleo y con servicios".
- Bases de Censos por entidad e históricas (pregunta 8): el SAIC las tiene con XLS y CSV;
  el DENUE filtra por clase.

Sigue abierto para la tutora:
- Remuneraciones medias en pesos de 2018 por clase (página 91): fórmula exacta desde los
  absolutos del tabulado (remuneraciones totales / personal ocupado / INPC), que solo
  existen desde 2018.
- INPP: la maqueta cita base julio 2019 y la herramienta publica ya la base julio 2025 =
  100 (SCIAN 2018). ¿Se adopta la base nueva?
- Clases que no publica cada fuente: 316219 en la EMIM, 316213 en el INPP, 316212 y
  316214 en las dos. Propuesta: el programa lo avisa y omite, sin estimar.
- INPC: ¿la agrupación "38 Calzado" o un genérico (por ejemplo "134 Zapatos para hombre")?
  La maqueta dice "Calzado y otros tipos de calzado", que es el nombre de la base anterior.
- Confidencialidad en el SAIC: en 2023, 11 de 31 entidades traen personal y producción
  en blanco. Cómo se presenta en las páginas 8 a 19.

## 4. Propuesta de camino (para decidir con Alejandro)

Una regla por fuente, siempre archivos de datos en `datos/series/<industria>/`, fechados,
que el programa solo lee; el programa nunca lleva claves ni direcciones:

1. **IQY** para todo lo que lo ofrece: Banco de Indicadores (S1, S2, S3, S7, S8, INPC e
   INPP generales) e índices de precios (INPC genérico, INPP por rama y clase). El núcleo
   de Alejandro ya los lee; falta probar que el IQY de índices de precios tenga el mismo
   formato de respuesta que el del Banco (dirección distinta: `Estructura.aspx`).
2. **XLSX del tabulado de la EMIM** para S4, S5 y S6: descarga manual con el periodo
   desde 2007 (índices) y desde 2018 (absolutos), guardado con fecha; lo lee
   `motores/lector_emim_xlsx.py` de Alejandro, que ya entrega la misma estructura que el
   núcleo. Sin IQY no hay refresco automático: el LEEME dice cómo bajarlo de nuevo.
3. **XLS o CSV del SAIC** para Censos por entidad e históricos (C-B), cuando se programe
   ese capítulo.
4. Descartado: API con token y cualquier registro (regla del equipo). Descartado también
   buscar las series de la EMIM, del INPP o de los Censos en el Banco de Indicadores: el
   buscador devuelve 175 resultados para "calzado" y ninguno es de esos programas.

Siguiente paso concreto si se acepta: bajar un IQY de prueba de "38 Calzado" (INPC) y
otro de 3162 (INPP) desde la herramienta de índices de precios a `datos/series/calzado/`
y pasarlos por `pruebas/prueba_series_inegi.py` para fijar su formato en el prompt 07.

## 5. Cómo escalar a las 15 industrias sin trabajo manual por industria

Regla: **descargar por fuente, no por industria.** Cada fuente se baja una sola vez con
todas las ramas y clases manufactureras y el programa recorta por industria con los
códigos del catálogo (`motores/catalogo_industrias.py`). Agregar una industria es una fila
en el catálogo, no una descarga nueva.

| Fuente | Archivo común en `datos/series/comunes/` | Refresco | Series |
|---|---|---|---|
| Banco de Indicadores, PIB trimestral base 2018 | IQY con las 86 ramas y el total 31-33 (el Banco admite hasta 500 series por selección) | Automático: POST sin token, ya probado por el núcleo | S1, S2 |
| Banco, VAB anual y puestos / remuneraciones SCNM | IQY con las 86 ramas (como ya está S3) | Automático | S3, S7, S8 |
| Índices de precios, INPC | IQY con el INPC general y los genéricos de las 15 industrias | Automático; falta fijar el formato de respuesta de `Estructura.aspx` | S9 |
| Índices de precios, INPP | IQY con el INPP general y todas las ramas y clases de 31-33 | Automático; mismo pendiente | S10 |
| Tabulados interactivos de la EMIM | El XLSX general (el de la tutora ya trae los 314 códigos); índices desde 2007 y absolutos desde 2018 | Manual, un archivo al mes para todas las industrias; lo lee `motores/lector_emim_xlsx.py` | S4, S5, S6 |
| SAIC | XLS o CSV por censo con todo 31-33 por entidad | Manual, una vez por censo | Estados, históricos |

Flujo de `series_inegi.py`, sin preguntas: (1) por cada IQY común, intenta refrescar y
guarda la copia fechada; sin internet usa la última copia y lo avisa; (2) lee el XLSX de la
EMIM y avisa su fecha de consulta; (3) por cada industria del catálogo recorta sus códigos,
calcula lo del prompt 07 y escribe `Series_<Industria>_Resultados.xlsx` con la fecha de
cada dato en Validacion. El Word lo lee como hoy lee el MIP y los Censos.

Por qué el XLSX de la EMIM se queda manual: la herramienta no da IQY. Imitar la petición
del navegador para bajar el XLSX es posible, pero es una dirección no documentada que el
INEGI puede cambiar sin aviso; un archivo al mes, que ya se lee, no justifica ese riesgo.
Si el equipo lo quiere más adelante, se prueba aparte en `pruebas/`, nunca en el flujo.

Vincular los IQY dentro del Excel de resultados no hace falta: el programa hace la misma
petición que Excel al refrescar una consulta web, openpyxl no puede crear la conexión y
obligaría a abrir cada Excel a mano.

Cambios respecto a hoy: los IQY de `datos/series/calzado/` se rehacen como comunes con
todas las ramas; el catálogo `claves_series.xlsx` se indexa por código SCIAN y la industria
se resuelve con `catalogo_industrias.py`. El núcleo ya recorta por encabezado, así que el
cambio es en los datos y en el recorte, no en el lector.

## 6. Comprobado el 28 oct: el IQY de índices de precios también se lee sin token

Lázaro bajó dos IQY de la herramienta de índices de precios (INPC "38 Calzado" e INPP
3162). Su formato es distinto al del Banco y quedó fijado en `pruebas/prueba_iqy_precios.py`:

- Dirección `inegi.org.mx/app/indicesdepreciosv2/Exportacion.aspx`; parámetros
  `_series=e|<claves>,&_formato=IQY&_orient=vertical&_anioI=[…]&_anioF=[…]&_meta=1&_tipo=…&_info=…&st=&idEstructura=1120`.
  El archivo viene en Windows-1252. Los corchetes son preguntas que Excel hace al usuario al
  refrescar; mandados tal cual dan error 500. Desde Python: años en `_anioI` / `_anioF`
  (1900 y 9999 traen todo), se quitan `_tipo` e `_info`, y `_formato` acepta HTML, CSV, XLS,
  IQY o XML.
- Respuesta HTML: una tabla con ocho filas de metadatos por rótulo (Título con la ruta
  completa, Periodo disponible, Periodicidad, Tipo cifra, Unidad, Fuente, Aviso y Fecha, que
  trae la clave) y una fila por mes ("Ene 1969") con doce decimales. Sin Área geográfica ni
  marca p1/r1 por periodo. El núcleo necesita un lector propio para este formato (pequeño:
  mismas tablas HTML, otros rótulos).
- INPP (`datos/series/calzado/S10_inpp_3162_base2025.iqy`, con copia CSV): 31-33, 316, 3161,
  31611, 3162 y 31621, base julio 2025 = 100, 3162 desde 2010/06 hasta 2026/09. Leído
  completo: 549 observaciones.
- INPC: el IQY de prueba salió de la base anterior (2ª quincena de diciembre 2010 = 100,
  termina en 2018/07) con las series Índice general, 2.2 Calzado, 2.2.1 Calzado y 38
  Calzado. Hay que repetirlo desde la rama "INPC Base 2ª quincena de julio 2018,
  Actualización de Canasta y Ponderadores 2024 (mensual)". No se guarda.

Con esto la familia de precios completa (S9 y S10, general, genérico, rama y clase) queda en
la vía IQY automática para las 15 industrias.

## 7. Comprobado el 29 oct: los archivos comunes existen y el recorte por catálogo funciona

Lázaro bajó, con la selección preparada en el navegador, los cuatro archivos comunes de la
decisión del 29 oct; viven en `datos/series/comunes/` con copia CSV fechada:

| Archivo | Contenido | Periodo | Lectura |
|---|---|---|---|
| `S1_S2_pib_trimestral_31-33_y_86_ramas.iqy` | Banco, PIB trimestral a precios de 2018: total 31-33 y las 86 ramas (87 series; el Banco no mostró límite) | 1993/01 a 2026/02 r1 | `pruebas/prueba_iqy.py`, 87 series, 134 trimestres |
| `S9_inpc_general_y_calzado.iqy` | Índices de precios, INPC base 2ª quincena de julio 2018, canasta 2024, mensual: índice general, agrupación "38 Calzado" y sus cinco genéricos (133 a 137) | 1970/01 a 2026/09 | `pruebas/prueba_iqy_precios.py`, 7 series, 681 meses |
| `EMIM_indices_2007_2026-10-29.xlsx` | Tabulado interactivo de la EMIM: los cuatro índices base 2018 para los 314 códigos de 31-33 | 2007/01 a 2026/08 | El lector de Alejandro (`emim-xlsx-fuente`) lo lee tal cual aunque el encabezado está dos filas más abajo que en el archivo de la tutora; comparador: idéntico a los IQY en 236 de 236 meses |
| `EMIM_absolutos_2018_2026-10-29.xlsx` | Tabulado de la EMIM: personal ocupado total (personas) y remuneraciones pagadas (miles de pesos corrientes), 314 códigos | 2018/01 a 2026/08 | Mismo acomodo; lo lee el mismo lector |

Hallazgos:
- **El INPC "38 Calzado" reproduce la maqueta**: febrero 2026, variación anual 1.7 % (p. 92,
  1.7 %) e índice 125.7 (p. 93, 125.5: revisión menor del INEGI). El INPC general da 144.3 y
  4.0 %, exactos. Con esto P-21 del prompt 03 tiene evidencia: la agrupación "38 Calzado" es
  la serie de la maqueta; falta solo el nombre con que se escribe y el genérico de cada una de
  las otras industrias (regla 2 de la delegación).
- **El encabezado del catálogo de índices de precios dice "base 2010"**, pero es el de la
  primera rama del árbol; las series bajadas son base 2018 y mensuales (se comprueba en la
  fila Unidad de la respuesta). El lector lo verifica.
- **La descarga del XLSX de la EMIM pide un correo electrónico** al que el INEGI envía el
  archivo (no es registro ni token; es su mecanismo de entrega para exportaciones grandes).
  Hay que tenerlo en cuenta en el LEEME del paso manual mensual.
- **`pruebas/recorte_por_catalogo.py`** recorre las 18 industrias del catálogo sobre esos
  cuatro archivos: las manufactureras (automotriz, calzado, cemento, cerveza, chocolate,
  farmacéutica, hule, juguetes, química) encuentran PIB de su rama, índices EMIM y personas;
  las clases que la EMIM no publica salen como "no publicado" (316212, 316214, 316219 en
  calzado; 327391 y 327399 en cemento; 326212 en hule; 312144 y 312145 de tequila y mezcal).
  Dos ajustes al IQY común del PIB: debe incluir también los **totales de subsector** (Textil
  se define por 313, 314 y 315) y los **sectores y subsectores de servicios** del catálogo
  (construcción 23, autotransporte 4841, mensajería 492, lavanderías 8122, restaurantes 722),
  que no están en 31-33 y para los que la EMIM no aplica. El genérico del INPC por industria
  todavía no está en el catálogo (S-5 del prompt 07).

## 8. Propuesta de genérico del INPC por industria (insumo de S-5 del prompt 07, 29 oct)

Recorrido del árbol del INPC (base 2ª quincena de julio 2018, canasta 2024, mensual,
Nacional, por objeto del gasto): 292 genéricos y 76 agrupaciones. La maqueta de Calzado usa
la agrupación "38 Calzado" (comprobado, sección 7), así que la regla propuesta es: **una
agrupación cuando cubre a la industria; un genérico cuando la agrupación mezcla cosas
ajenas; nada, con aviso, cuando el INPC no mide ese producto** (industrias de insumos y
servicios a empresas). La tutora confirma o corrige; el catálogo guarda el número y el nombre.

| Industria del catálogo | Propuesta | Alternativas en el árbol |
|---|---|---|
| calzado | 38 Calzado (agrupación) | genéricos 133 a 137 |
| automotriz | 206 Automóviles | 63 Vehículos automotores (incluye 207 Motocicletas); autopartes: 65 Refacciones y accesorios automotrices (209, 210, 211) |
| cemento | ninguno: el INPC no tiene materiales de construcción | 140 Productos para reparación menor de la vivienda (no es cemento) |
| cerveza | 108 Cerveza | agrupación 26 Cerveza (un solo genérico) |
| chocolate_y_confiteria | 24 Chocolates y golosinas (agrupación) | 083 Chocolate líquido y para preparar bebida; 084 Chocolate y productos de confitería |
| textil_y_confeccion | agrupaciones 29 a 37 de ropa (genéricos 110 a 129); decidir una o el conjunto | telas: no hay; lo más cercano 53 Accesorios textiles de uso en el hogar (153 a 155) |
| farmaceutica | 55 Medicamentos (agrupación) | genéricos 184 a 196 por tipo de medicamento; 197 Material de curación |
| hule | 210 Neumáticos | dentro de 65 Refacciones y accesorios automotrices |
| juguetes | 240 Juguetes y juegos de mesa | agrupación 73 Otros artículos de esparcimiento (mezcla) |
| quimica | 54 Detergentes y productos similares (agrupación) para limpieza; 59 Artículos para el cuidado personal para cosméticos; decidir cuál o las dos | genéricos 173 a 181; 273 a 284 |
| construccion | ninguno | 140 Productos para reparación menor de la vivienda |
| autotransporte_de_carga | ninguno: solo hay transporte de pasajeros (61, 62) | |
| mensajeria | ninguno | |
| lavanderias | 39 Limpieza de vestido y mantenimiento (agrupación) | 131 Servicio de lavandería; 132 Servicio de tintorería |
| restaurantes | 74 Restaurantes, bares y similares (agrupación) | 265 Loncherías, fondas, torterías y taquerías; 268 Restaurantes y similares; 25 Alimentos cocinados fuera de casa (263 a 269) |
| tequila | 105 Tequila | agrupación 27 Vinos y licores |
| mezcal | ninguno propio: probablemente dentro de 106 Otros licores (no verificado) | |

Los nombres con "…" venían cortados en pantalla; el nombre completo lo da la fila Título del
IQY cuando se baje. Para las industrias sin genérico, las páginas 92 y 93 del Word llevan
solo el INPC general con una nota, o se omiten (decisión de la tutora, P-21 / P-23).

También se preparó el IQY común del INPP (base julio 2025): INPP con petróleo y con servicios,
total 31-33, 21 subsectores, 81 ramas, 155 subramas y 196 clases (455 series; el límite de 255
que trae la página aplica al XLS, no al IQY). Y el IQY común del PIB trimestral ampliado a 117
series: total nacional, sector 23 con sus subsectores, 31-33 con 21 subsectores y 86 ramas, y
los subsectores de servicios del catálogo (484, 492, 722, 812; el Banco no publica sus ramas
en el PIB trimestral, así que mensajería, restaurantes y lavanderías quedan a nivel subsector
y el Word deberá decirlo).

## 9. Comprobado el 29 oct (tarde): IQY comunes del PIB ampliado y del INPP completo

- **PIB trimestral ampliado** (`datos/series/comunes/S1_S2_pib_trimestral_nacional_23_31-33_y_servicios.iqy`,
  117 series, 1980/01 a 2026/02 r1): PIB total nacional; sector 23 con 236, 237 y 238; 31-33
  con sus 21 totales de subsector y 86 ramas; subsectores 484, 492, 722 y 812 (el PIB
  trimestral no publica ramas de servicios). Con la regla de repetidas del núcleo de Alejandro
  quedan las 117 (la semilla `prueba_iqy.py` quitaba 2 por valores iguales: subsectores de
  una sola rama). Con esto Textil (313, 314, 315), Construcción y los servicios del catálogo
  encuentran su PIB; el recorte avisa cuando usa el nivel superior ("el Banco no baja a 4841;
  se usa 484").
- **INPP completo** (`S10_inpp_general_y_31-33_completo.iqy`, 453 series, 1981/01 a 2026/09):
  INPP con petróleo y con servicios, total 31-33, 21 subsectores, 81 ramas, subramas y
  clases, base julio 2025 = 100. **Reproduce la maqueta exacto**: febrero 2026, 3162 índice
  126.0 y variación 3.0 % (p. 94 y 95: 126.0 y 3.0), 316211 126.3 y 3.3 % (p. 95: 126.3; la
  p. 94 escribe "- 3.3%", el guion es un error de captura), 316219 123.1 y 0.3 % (123.1 y
  0.3). Es decir, **la maqueta ya usa la base julio 2025** aunque su fuente diga "julio 2019":
  P-22 queda con evidencia; solo se corrige el texto de la fuente. El INPP general da 133.8 y
  1.3 % contra 133.6 y 1.1 % de la maqueta: sigue abierto qué variante del general usó.
  Ramas de 31-33 que el INPP no publica: 3159, 3169, 3333, 3335 y 3366; clases ausentes del
  catálogo: 316212, 316213, 316214, 327391, 326212, 312144 (tequila) y 312145 (mezcal).
- **Hallazgo del servidor de índices de precios, regla para el núcleo**: el IQY bajado traía
  455 claves, dos de ellas de otra estructura del árbol ("Insumos de obras públicas":
  1700861 y 1700933, con títulos "33 | 3334 …" y "33 | 3353 …", marcadas por error al
  desplegar todo). Con ellas en la consulta, el servidor devolvió VACÍAS las 120 series que
  seguían a la primera de esa estructura, aunque pedidas solas sí traen datos; sin esas dos
  claves vienen las 453 completas. Es determinista (se repitió). Regla: **un IQY de índices de
  precios solo debe mezclar series de una misma estructura**; el lector avisa por cada serie
  completamente vacía ("si sola sí trae datos, el IQY mezcla estructuras"). El IQY común se
  corrigió a mano quitando esas dos claves (el archivo es un dato, no código; queda anotado).
  No hay tope de número de series: 453 series y 549 meses llegaron en una sola respuesta de
  14 MB.
- `pruebas/recorte_por_catalogo.py` ya recorta también el INPP y acepta totales de subsector
  y el nivel superior disponible: las 18 industrias del catálogo quedan descritas fuente por
  fuente con lo que sí se publica y lo que no.

## 10. Remuneraciones medias de la página 91: ninguna construcción reproduce la maqueta (29 oct)

Con los absolutos de la EMIM (`EMIM_absolutos_2018_2026-10-29.xlsx`: remuneraciones pagadas al
personal ocupado en miles de pesos corrientes y personal ocupado total en personas) y el INPC
general (copia del 29 oct) se probaron tres construcciones de la remuneración media mensual
real por persona para enero de 2026 contra enero de 2025:

| Código | Media real ene 2026 (pesos de 2018) | Variación con INPC del mes | Nominal (sin deflactar) | Con INPC promedio anual | Índice publicado por la EMIM | Maqueta p. 91 |
|---|---|---|---|---|---|---|
| 3162 | 7,303 | 5.1 % | 9.1 % | 5.1 % | 5.3 % | 3.8 % |
| 316211 | 7,926 | 6.2 % | 10.2 % | 6.2 % | 5.8 % | 3.5 % |
| 316213 | 5,416 | 2.1 % | 6.0 % | 2.1 % | 3.9 % | 5.1 % |

Ninguna coincide. Dos explicaciones posibles, que solo la tutora puede despejar: (a) una
fórmula distinta (por ejemplo, remuneraciones entre personal remunerado, no entre personal
ocupado total, o un deflactor distinto del INPC general); (b) la revisión del INEGI: las
cifras de la EMIM de la maqueta (19 oct) ya no coinciden hoy en ninguna página (la p. 5 pasó
de −5.8 % a 0.1 % en 3162), así que una comparación con la fecha de corte de la maqueta no
es posible. Pregunta 2 de la lista del 22 oct (hoy pregunta 9 de `documentos/Preguntas_tutora_2026-11-24.md`), ampliada con esta
tabla. Mientras tanto la página 91 queda sin programar (S-9 del prompt 07).

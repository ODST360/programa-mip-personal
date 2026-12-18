| **Etapa**       | 1b: series del INEGI por industria (SCNM, EMIM, INPC, INPP)              |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 0.1 BORRADOR, 22 de octubre de 2026. Escrito por el EQUIPO WORD a partir de `documentos/Maqueta_Calzado_y_plan_2026-10-22.md` y del acuerdo Lázaro–Alejandro de ese día (PLAN_EQUIPO.md, 6.3). Lo corrige el EQUIPO EXCEL como dueño de la etapa; pasa a contrato cuando los dos lo acepten y exista el IQY de muestra (pendiente 9.44). 0.2, 23 de octubre de 2026 (EQUIPO EXCEL): periodos con marca p1/r1 y decisión de la tutora de usar siempre el último periodo; hallazgo del 4T 2025 de 3162 (−6.0 % en la maqueta, −6.2 % al 23 oct). 0.3, 25 de octubre de 2026 (EQUIPO EXCEL, tarea S-A): IQY de S3 y de S7-S8, catálogo `claves_series.xlsx`, reglas de S3, S7 y S8 comprobadas contra la maqueta (D-6 resuelta para las series anuales), páginas FIJAS y hallazgo del lector que quita columnas por valores iguales. 0.4, 30 oct 2026 (EQUIPO EXCEL): hallazgo de la fila vacía. 0.5, 1 nov 2026 (EQUIPO EXCEL): archivos faltantes y tarjeta de instrucciones (9.48 e). 9 dic 2026 (EQUIPO EXCEL): S7 y S8 implementados en `motores/series_scnm.py` con IQY comunes; regla nueva de columnas repetidas (ruta completa). Mismo día: S6 en `motores/series_s6.py` con el método de Cemento (decisión de la tutora). 15 dic 2026 (EQUIPO EXCEL): notas de alcance (reglas B, C y F) y participación de Construcción contra la economía total |
| **Programa**    | `series_inegi.py` + `motores/series_inegi.py` (núcleo) + `motores/series_scnm.py` + `motores/series_mensuales.py` + `motores/graficas_series.py`. Ninguno existe todavía |
| **Responsable** | EQUIPO EXCEL (PLAN_EQUIPO.md, sección 3). La familia mensual la escribe el EQUIPO WORD con acuerdo previo y revisión del EQUIPO EXCEL en el PR |

# Propósito

Traer del INEGI, por industria, las series de tiempo que pide la maqueta final
(`prompts/referencias/MaquetaCalzado26_VF.pdf`, capítulos Producción, Personal ocupado,
Remuneraciones y Precios), dejarlas en un Excel por industria con los cálculos que
necesita el texto automático y dibujar sus gráficas. Es una etapa de cálculo, como la 1:
la única que deriva cifras de series. El Word (etapa 3) las lee y solo presenta.

Dos principios que mandan sobre todo lo demás:

- Reproducible. Cualquiera, en otra máquina y en otra fecha, obtiene el mismo documento
  a partir de los mismos archivos de `datos/series/`, y lo actualiza al último periodo
  publicado con solo volver a correr.
- Sin inventar. Si una serie no existe para una clase, no responde o cambia de forma, se
  omite, se avisa en consola y en Validacion, y el Word deja fuera esa sección con aviso.

# Contrato de entrada y salida

| **Entrada** | **Especificación** |
|----|----|
| IQY | `datos/series/<industria>/<Sn>_<nombre>.iqy`, uno por consulta al Banco de Indicadores (Descargar › IQY), generados por la tutora o el EQUIPO EXCEL. Son archivos de texto con la dirección de la consulta. Son datos, no código: el programa nunca lleva claves de series ni direcciones escritas a mano |
| Copias | `datos/series/<industria>/<Sn>_<nombre>_<AAAA-MM-DD>.csv`: la tabla que devolvió el INEGI en cada descarga. Es la evidencia de la cifra y el respaldo sin internet |
| Catálogo | `datos/series/claves_series.xlsx`, hoja `Series`, una fila por clave distinta de cada IQY: industria, indicador (S1 a S10), nombre de la serie, clave del Banco, nivel SCIAN (sector, subsector, rama, clase), unidad, base y archivo IQY; además (25 oct 2026) página de la maqueta, código SCIAN, concepto, periodicidad, periodo que usa el reporte, veces en `cveser`, ruta en el Banco y nota. Los nombres, unidades y rutas los devuelve el propio Banco pidiendo cada clave sola (`pruebas/nombres_por_clave.py`); la hoja `Acerca` explica cómo se armó. Solo documenta; el programa lee los IQY |
| Industrias | Las mismas de `datos/VariablesCE*.xlsx` y del catálogo `motores/catalogo_industrias.py`; el genérico del INPC de cada industria se agrega al catálogo (pendiente S-5) |
| Salida | `resultados/<Industria>/Series/Series_<Industria>_Resultados.xlsx` y `resultados/<Industria>/Series/graficas/*.png`. Una carpeta por industria, como en MIP y Censos, porque los PNG llevan nombre fijo |

Sin internet: el programa usa la copia CSV más reciente de cada serie, lo dice en consola
("datos del <fecha>") y lo escribe en Validacion. Sin copia y sin internet: la serie se
omite con aviso.

# Series por indicador (de la maqueta de Calzado)

Las páginas son del PDF. Para otras industrias cambian la rama, las clases y el genérico
del INPC; la lista de series es la misma.

| # | Página | Serie | Fuente y base | Nivel | Periodicidad | Unidad | Familia |
|---|---|---|---|---|---|---|---|
| S1 | 4 | PIB de la industria | SCNM, PIB trimestral base 2018, valores a precios de 2018 (tema 600917 del Banco) | Rama | Trimestral desde 1993 | Millones de pesos de 2018 | SCNM |
| S2 | 6 | PIB de las industrias manufactureras (31-33) | Igual que S1; a precios corrientes si así lo decide D-5 | Sector | Trimestral | Millones de pesos | SCNM |
| S3 | 7 | PIB anual 2024 de las 86 ramas manufactureras y del total 31-33 | SCNM, Cuentas de bienes y servicios base 2018: valor agregado bruto en valores básicos por rama, a precios corrientes (claves 780967 a 781074: total 31-33, 21 subsectores y 86 ramas) | Rama (86 series) | Anual; página FIJA en 2024 (`aamax=2024`) | Millones de pesos corrientes | SCNM |
| S4 | 5 | Índice de volumen físico de la producción: 31-33, rama y clases publicadas | EMIM, 2018 = 100 | Sector, rama, clase | Mensual desde 2007 | Índice | Mensual |
| S5 | 76 | Índice de personal ocupado: 31-33, rama y clases | EMIM, 2018 = 100 | Sector, rama, clase | Mensual | Índice | Mensual |
| S6 | 91 | Remuneraciones medias mensuales: rama y clases | EMIM, serie 2018, valores absolutos corrientes del personal dependiente de la razón social (tabulado común `EMIM_dependiente_*.xlsx`, 9 dic 2026), deflactadas con el INPC general de S9 (`motores/series_s6.py`) | Rama, clase | Mensual desde 2018/01 | Pesos de 2018 por persona al mes | S6 (propia) |
| S7 | 75 | Puestos de trabajo | SCNM base 2018, Cuentas de bienes y servicios › Insumos de mano de obra: puestos remunerados dependientes de la razón social + puestos no dependientes. IQY común `datos/series/comunes/S7_puestos_*.iqy` (9 dic 2026): 50 unidades × 2 conceptos = 100 claves (en Calzado, 785434 + 785803) | Rama, subsector o sector (23) | Anual desde 2003 (último dato 2025 p1 al 9 dic 2026) | Número de puestos | SCNM |
| S8 | 90 | Remuneraciones medias anuales | SCNM: remuneración media anual por puesto dependiente de la razón social (pesos corrientes) entre doce, deflactada con el INPC general promedio de los 12 meses. IQY común `S8_remuneracion_media_*.iqy` (50 claves; en Calzado, 786172); el INPC, del IQY común de S9 | Rama, subsector o sector (23) | Anual desde 2003 (último dato 2025 p1 al 9 dic 2026) | Pesos de 2018 | SCNM |
| S9 | 92 y 93 | INPC general e índice del genérico de la industria | INPC, base 2a quincena de julio de 2018 | Genérico | Mensual | Índice | Mensual |
| S10 | 94 y 95 | INPP general, rama y clases | INPP, base julio 2019 | Rama, clase | Mensual | Índice | Mensual |

Fuera de esta etapa: S11 (unidades económicas 2003-2025) y S12 (personal por sexo
2003-2023) salen de Censos históricos y del DENUE, no del Banco (fase 4 del plan); S13
(comercio exterior, BCMM) espera la lista de fracciones (D-9).

Cobertura por clase: la EMIM y el INPP no publican todas las clases de cada industria
(en Calzado, la EMIM trae 316211 y 316213; el INPP, 316211 y 316219). El núcleo detecta
qué clases vienen en la tabla; las que faltan se listan en Validacion y el Word no las
nombra. Razón: no se estima lo que el INEGI no publica.

# Cálculos derivados (los hace esta etapa, con su regla escrita)

Toda cifra que el Word escribe en el "texto automático" se calcula aquí y se guarda en la
hoja `Oraciones` con su regla, igual que en Censos (5.6). El Word no compara, no resta ni
divide.

| Cálculo | Regla | Razón económica | Series |
|---|---|---|---|
| Variación anual del último periodo | (valor del último periodo / valor del mismo periodo del año anterior − 1) × 100, un decimal; el periodo se nombra en la oración ("cuarto trimestre de 2025", "diciembre de 2025") | Es la lectura estándar de coyuntura: compara contra el mismo periodo del año anterior para quitar la estacionalidad, como lo hace el INEGI en sus boletines. **EMIM (S4 y S5), desde el 17 dic 2026 (P13 de la tutora):** no se calcula; se lee la variación que publica el tabulado (renglón «Variación anual (Porcentaje)»), porque la encuesta corrige cifras hacia atrás; «NC» queda sin valor; con un tabulado sin esos renglones se calcula y se avisa | S1, S4, S5, S6, S7, S8, S9, S10 |
| Participación de la industria en las manufacturas | S1 / S2 × 100 por trimestre, un decimal; último trimestre en la oración | Mide el peso relativo de la industria; a precios corrientes refleja el valor efectivo de cada año, a constantes el volumen (decisión D-5) | S1, S2 |
| Ranking de ramas | Participación de cada rama en el PIB manufacturero del año (S3), ordenadas de mayor a menor, sin los totales de subsector; lugar de la industria y número de ramas (86). "Resto de las ramas" = suma de los montos de las ramas que siguen a la industria entre el total × 100, no 100 menos los porcentajes ya redondeados: así da 4.3 %, como la maqueta | Ubica a la industria entre sus pares con el valor agregado a precios básicos, que excluye impuestos y subsidios y por eso es comparable entre ramas (nota de la maqueta, página 7) | S3 |
| Deflactación a pesos de 2018 | Valor corriente / INPC del periodo × 100, con el INPC en su base original (2a quincena de julio de 2018 = 100), sin reajustarlo a 2018 = 100. Series anuales: INPC promedio de los 12 meses del año (D-6 resuelta para S8 el 25 oct 2026: reproduce la página 90; reajustar la base falla por unos 18 pesos en todos los años). Series mensuales: INPC del mes (S6, por confirmar) | Quita la inflación para que las remuneraciones sean comparables en el tiempo; el INPC es el deflactor del poder de compra de las personas ocupadas | S6, S8 |
| Remuneración media | Remuneración media anual por puesto que publica el INEGI (786172) / 12. Esa serie es la remuneración de asalariados entre los puestos remunerados dependientes de la razón social (comprobado en los 23 años) | Convierte el pago anual en un pago mensual por puesto, que es lo que lee la maqueta. Se divide entre puestos remunerados y no entre puestos totales porque a los no dependientes les paga otra razón social (con los totales, el deflactor que reproduciría la maqueta valdría 93.7 en 2018, imposible) | S8 |
| Puestos de trabajo | Puestos remunerados dependientes de la razón social (785434) + puestos no dependientes de la razón social (785803). Si en un año falta uno de los dos («ND» o celda sin número), el total de ese año queda vacío, nunca 0 | La maqueta cuenta a todos los que trabajan en la rama, también a los que contrata otra razón social; la suma reproduce la página 75 de 2003 a 2023 | S7 |
| Participación de los no dependientes | No dependientes / total de puestos × 100, un decimal, en la hoja S7 (no va al Word) | Muestra cuánto del empleo de la rama lo contrata otra razón social; en Calzado cae de 10.3 % (2003) a 1.8 % (2024), sobre todo después de la reforma de subcontratación de 2021, y explica parte de la caída del total en 2024 | S7 |
| Varias unidades | Para armar una industria con varias unidades se suman absolutos, nunca medias (regla del 9 dic 2026). S7: suma de los puestos dependientes y de los no dependientes de cada unidad, año por año. S8: Σ(remuneración media_i × puestos dependientes_i) / Σ puestos dependientes_i, con los puestos de la consulta de S7; vacío si falta una parte, nunca 0 (15 dic 2026, sección «Notas de alcance») | La remuneración media del SCNM es por puesto dependiente: media × puestos es la remuneración total de cada unidad, y el cociente es la media del conjunto. Una media de medias pesaría igual a una rama chica que a una grande | S7, S8 |
| Suma de unidades (regla B) | Industria sin rector con varias unidades publicadas: suma, periodo por periodo, de sus series a precios de 2018 (S1) o corrientes (S2), en la columna `Suma de <nivel> <códigos>`; vacía si falta una, nunca 0 | El PIB trimestral base 2018 es aditivo también a precios constantes (comprobado el 15 dic 2026, sección «Notas de alcance») | S1, S2 |
| Participación en la economía total | Rasgo del catálogo `"participacion_en": "economía total"` (Construcción) o industria fuera de 31-33 (rasgo detectado en sus códigos; 15 dic 2026): PIB de la industria / valor agregado bruto total × 100, los dos a precios corrientes, un decimal. La no manufacturera que el catálogo no declara lleva la nota «Nota de total participación» | Valor agregado contra valor agregado (tutora, 3 nov 2026): el PIB a precios de mercado incluye los impuestos a los productos netos de subsidios. Reproduce la gráfica de la maqueta de Construcción; es el método de esa maqueta, la única de una industria fuera de manufacturas que trae la página | S2 |

La deflactación se escribe una sola vez, en `motores/series_mensuales.py` (familia que
trae el INPC), y `series_scnm.py` la reutiliza para S8 (`deflactar(anual=True)`).

Año de corte de S7 y S8 (9 dic 2026): el último año publicado en la consulta, con su marca
(hoy 2025 p1). La constante `ANIO_CORTE_SCNM` de `motores/series_scnm.py` (None por omisión)
permite fijar otro año en una sola línea si la tutora decide otra fecha de corte (S-11); el
Origen de cada cifra de Oraciones dice que la fecha de corte está pendiente. Si el año de
corte no trae dato completo, se presenta el último año que sí lo trae, con su nota (regla F
de la sección siguiente, 15 dic 2026); si ningún año lo trae, la cifra queda vacía con su motivo.

# Notas de alcance (15 dic 2026)

Criterio de la tutora: «se pone hasta donde llegue; el programa debe entender el alcance» (3 dic
2026) y «se usa lo disponible, se pone una nota y el programa sigue y avisa» (3 nov 2026, 9.51 b).
Cuando el SCNM no publica la industria tal cual, la etapa 1b usa lo publicado con una regla escrita
y deja una nota «Nota: …» en Oraciones; el Word la copia tal cual bajo la gráfica, como las notas
de las clases que no se publican. Las reglas van por rasgo del catálogo y de la consulta, nunca por
el nombre de la industria (`motores/series_pib.py`, `alcance` y `nota_alcance`; `motores/series_scnm.py`,
`unidad_s7_s8` y `nota_ultimo_anio`).

| Regla | Cuándo | Qué hace | Series | Rótulo de la nota |
|---|---|---|---|---|
| B | Industria sin rector con varias unidades (9.42) | S1 y S2: suma sus unidades publicadas. S7: suma los puestos. S8: promedio de las remuneraciones medias ponderado por los puestos dependientes (nunca se suman medias). La nota dice cuáles unidades. S3: si las unidades son subsectores manufactureros, el ranking es entre los 21 subsectores con un renglón más para la industria (maqueta de Textil, p. 7); si la maqueta de la industria arma la página de otra forma que la etapa 1b no reproduce, el campo `ranking_pendiente` del catálogo da el motivo; si son ramas sin maqueta, «Sin datos» | S1, S2, S3, S7, S8 | «Nota de alcance PIB», «Nota de alcance participación», «Nota de alcance ranking», «Nota de alcance puestos», «Nota de alcance remuneraciones» |
| C | La consulta no publica el nivel de la unidad (una clase; la rama 8122 en el PIB trimestral, que en servicios llega a subsector) | Usa la rama o el subsector publicado más fino que la contiene; la nota dice que la cifra es de esa rama o subsector COMPLETO, que incluye otras actividades. Si las unidades caen en varias ramas, se juntan como en B (en S3, «Sin datos») | S1, S2, S3, S7, S8 | los mismos de B |
| F | El año de corte de S7 o S8 viene sin dato completo (ND, o el INPC sin sus 12 meses) | Presenta el último año con dato completo; la tabla sigue hasta el año de corte con la celda vacía | S7, S8 | «Nota de año puestos», «Nota de año remuneraciones» |

Si con esto no se puede (ningún nivel publicado la contiene, o un código contendría a otro y se
contaría dos veces), la hoja queda «Sin datos» con su motivo y el Word pone [PENDIENTE]. Una nota
solo se escribe cuando hace falta: las industrias que el SCNM publica tal cual no cambian.

Aditividad (comprobada el 15 dic 2026 con las copias de `datos/series/comunes/`): en el PIB
trimestral base 2018 a precios de 2018, en los 134 trimestres de 1993 a 2026, «Total sector 31-33»
es igual a la suma de sus 21 subsectores y a la de sus 86 ramas, y 311, 312, 313, 314, 315, 325,
336 y 339 a la de sus ramas; la mayor diferencia es de 0.0000000015 millones de pesos (el redondeo
a tres decimales con que publica el INEGI). Igual a precios corrientes. Por eso B suma las series
a precios de 2018 sin ajuste. La hoja Validacion de S1 repite
la comprobación con la consulta de cada corrida cuando la industria se suma.

# Especificación del Excel de series (propuesta de contrato, sección 5.7 del plan)

Un libro por industria. Mientras el EQUIPO EXCEL no lo confirme, el Word no lo lee.

- Una hoja por serie, con el nombre del indicador: `S1_PIB_trimestral`, `S2_PIB_manufacturas`,
  `S3_Ranking_ramas`, `S4_EMIM_volumen`, `S5_EMIM_personal`, `S6_EMIM_remuneraciones`,
  `S7_Puestos`, `S8_Remuneraciones_anuales`, `S9_INPC`, `S10_INPP`.
- Columnas fijas en todas: `Periodo` (texto tal como lo publica el INEGI: "2025/04",
  "2025/12"; no se reformatea), una columna por serie con el encabezado `<código> - <nombre>`
  (por ejemplo `3162 - Fabricación de calzado`, `31-33 - Industrias manufactureras`) y, al
  final, `Unidad`. Las series deflactadas llevan además la columna original en pesos
  corrientes para que el cálculo se pueda comprobar.
- `S3_Ranking_ramas`: columnas `Lugar`, `Código`, `Rama`, `PIB <año> (<unidad>)` (hoy
  `PIB 2024 (Millones de pesos a precios corrientes)`, la unidad tal como la publica el
  INEGI), `Participación %` (un decimal); la fila de la industria se marca en una columna
  `Industria` con "Sí". Las 86 ramas, de mayor a menor; después de un renglón vacío, el pie
  (8 dic 2026): el total («31-33», «Industrias manufactureras», nombre tomado de la ruta del
  Banco, su monto y 100.0) y «Resto de las ramas» (suma de los montos de las ramas que siguen
  a la industria / total × 100, un decimal; no va si la industria es la última); y la nota de
  origen dos renglones abajo del último. No es serie de tiempo: `motores/excel_series.py` la escribe tal cual ("tipo":
  "tabla"). Una clase o subrama, o varias clases de una misma rama, se ubican por la rama que
  las contiene, con su nota (regla C, «Notas de alcance»). Industria sin rector hecha de
  subsectores manufactureros (15 dic 2026, maqueta de Textil, p. 7): columnas `Lugar`, `Código`,
  `Subsector`, `PIB <año> (<unidad>)`, `Participación %`, `Industria`; los 21 subsectores y un
  renglón de la industria (código vacío, su nombre del catálogo, la suma de sus subsectores),
  que se quedan también en la lista, ordenados de mayor a menor; el pie solo con el total (la
  maqueta no trae «Resto»), y en Oraciones «Unidades del ranking» = «subsectores» y su nota.
  Si el ranking no aplica (no manufacturera; subsector; varias ramas, cuya suma no tiene lugar;
  `ranking_pendiente` del catálogo) o no se puede calcular, la hoja va "Sin datos: <motivo>".
  Implementado
  el 30 nov 2026 en `motores/series_scnm.py`; las cuatro cifras de la página 7 van en
  Oraciones: «Año del ranking», «Participación en manufacturas, año del ranking», «Lugar en
  el ranking» y «Número de ramas».
- `S7_Puestos` (9 dic 2026): `Periodo`, `Marca`, puestos dependientes y no dependientes de la
  razón social (tal como los publica el INEGI; un «ND» queda vacío), `Total de puestos de
  trabajo: <código> <nombre>`, participación de los no dependientes (%), variación anual del
  total (%) y `Unidad`, de 2003 al año de corte. `S8_Remuneraciones_anuales`: `Periodo`,
  `Marca`, remuneración media anual por puesto dependiente en pesos corrientes (publicada),
  INPC general promedio de los 12 meses (columna de control, seis decimales),
  `Remuneración media mensual a pesos de 2018: <código> <nombre>` (dos decimales), su
  variación anual (%) y `Unidad`. Las columnas calculadas llevan su regla en el encabezado
  completo («Cálculo de la etapa 1b: …»). Oraciones: «Año puestos», «Puestos de trabajo,
  último año», «Variación anual puestos» (p. 75) y «Año remuneraciones», «Remuneración media
  mensual, último año» (sin decimales), «Variación anual remuneración media» (p. 90). Sin datos
  de la industria, la hoja va «Sin datos: <motivo>» y los rótulos vacíos con su motivo.
- Notas de alcance (15 dic 2026): filas de Oraciones con el texto de la nota en Valor, solo
  cuando hacen falta; rótulos en la sección «Notas de alcance». Con la regla B, S1 y S2 traen las
  series sumadas y la columna `Suma de <nivel> <códigos>` (S2: `Participación de la suma de …`),
  y `graficas_series.py` dibuja solo la suma. Con el rasgo «economía total», S2 trae «Valor
  agregado bruto», la industria y `Participación de <código> en el valor agregado bruto total
  (%)`, y Oraciones el rótulo «Participación en la economía total, último trimestre» en lugar de
  «Participación en manufacturas, último trimestre» (y, si la industria no está declarada en el
  catálogo, «Nota de total participación»). Con varias unidades, S7 trae `Suma de …` en
  dependientes y no dependientes y S8 `Promedio ponderado de …` en la remuneración media, con
  su regla en el encabezado; las series de cada unidad van al final de la hoja como respaldo.
- Hoja `Oraciones`: columnas `Sección del Word`, `Rótulo`, `Valor`, `Regla`,
  `Origen (serie, periodo)`, como la hoja Oraciones de Censos (5.6). Rótulos exactos, uno por
  cifra del texto automático: "Variación anual PIB, último trimestre", "Periodo PIB",
  "Participación en manufacturas, último trimestre", "Lugar en el ranking", "Número de
  ramas", "Variación anual volumen EMIM, industria", "… clase <código>", "… manufacturas",
  "Periodo EMIM", y así para S5 a S10. Celda `Valor` vacía = no se pudo calcular; el Word
  deja [PENDIENTE] con el motivo.
- Hoja `Validacion`: por serie, archivo IQY, dirección consultada, fecha y hora de la
  descarga, archivo CSV guardado, número de observaciones, primer y último periodo,
  unidad y base, clases pedidas y clases recibidas; más la lista de series omitidas con
  su causa y la unidad de cada hoja. Es el origen de cada cifra (sección 11 del plan).

# Gráficas (PNG en `Series/graficas/`, `motores/graficas_series.py`)

Nombres fijos, aspecto de la maqueta (ver las páginas citadas), 300 ppp, fondo blanco,
sin título dentro de la imagen (el título y la línea de unidades los pone el Word):

| PNG | Tipo | Página |
|---|---|---|
| `s01_pib_trimestral.png` | Barras, una por trimestre, etiquetas de año y trimestre | 4 |
| `s02_participacion.png` | Línea, participación por trimestre | 6 |
| `s03_ranking.png` | Tabla como la de la VF (p. 7): el total 31-33 (100.0), los lugares 1 al de la industria (su renglón en amarillo) y «Resto de las ramas»; columnas Lugar, Concepto y %. Estilo del modelo estético de la tutora (Arial, encabezado #94DCF8 con borde negro, sin líneas entre renglones), en constantes al inicio de `graficas_series.py`. 6.5" de ancho, renglones de 0.15" y a lo más 6.8" de alto; pasado el lugar 59 se dibuja con aviso (8 dic 2026) | 7 |
| `s04_emim_volumen.png` | Líneas, una por serie (31-33, rama, clases) | 5 |
| `s05_emim_personal.png` | Líneas | 76 |
| `s06_emim_remuneraciones.png` | Líneas mensuales en pesos de 2018 de la rama y sus clases publicadas, desde 2018/01, sin 31-33; miles con coma, sin rejilla y el eje automático de Excel (`eje_excel`: Cemento de 0 a 70,000, como su maqueta); meses como la VF («2018 Ene»). Comparada el 9 dic 2026 con la VF de Calzado (p. 91) y la maqueta de Cemento | 91 |
| `s07_puestos.png` | Barras anuales azules con la cifra arriba (miles con coma), eje desde 0, años a 45 grados, sin rejilla; lee la columna «Total de puestos de trabajo» de S7 (comparada con la VF el 9 dic 2026) | 75 |
| `s08_remuneraciones_anuales.png` | Igual, con los años en vertical; lee «Remuneración media mensual a pesos de 2018». El eje es el automático de Excel (`eje_excel`): desde 0 salvo que el mínimo pase de 5/6 del máximo; así sale 6,000 a 8,200 de 200 en Calzado, como la VF | 90 |
| `s09_inpc_variacion.png`, `s09_inpc_indice.png` | Líneas (variación anual; índices) | 92, 93 |
| `s10_inpp_variacion.png`, `s10_inpp_indice.png` | Líneas | 94, 95 |

Las notas "ESTO NO ES COMBO" y "ESTE SI ES COMBO" de la maqueta se preguntan a la
responsable antes de fijar el aspecto (9.45).

# Cómo lee un IQY el programa (núcleo, `motores/series_inegi.py`)

1. Abre el archivo de texto y toma la dirección (la línea que empieza con `http`). Si el
   archivo tiene parámetros en líneas aparte, los conserva tal cual.
2. Pide la dirección con `urllib` (librería estándar; sin dependencias nuevas), con un
   tiempo de espera y un aviso claro si no responde.
3. Convierte la respuesta en una tabla leyendo los encabezados (nombre de serie, periodo,
   valor), nunca por posición. La respuesta puede venir como tabla HTML, CSV o TSV: se
   detecta por el contenido, no por la extensión.
4. Guarda la tabla como CSV con fecha y escribe en Validacion lo que recibió.
5. Si la dirección cambia de forma o la tabla no trae los encabezados esperados, no
   adivina: avisa, usa la copia anterior y marca la serie como "no actualizada".
6. Si falta el IQY, o el INEGI no responde y no hay copia, no se detiene ni inventa: la
   serie queda "sin datos" y el nombre va en `archivos_faltantes` (el del IQY, o
   `<nombre del IQY>_AAAA-MM-DD.csv` si lo que falta es la copia). El núcleo no imprime;
   la tarjeta la muestra quien llama (1 nov 2026, 9.48 e).

Formato FIJADO el 22 oct 2026 con el primer IQY real (`datos/series/calzado/
S1_S2_pib_trimestral_constantes.iqy`, bajado por Lázaro del tema 600917 con las series
3162 y 31-33) y comprobado con `pruebas/prueba_iqy.py`, que lo lee sin token:

- Línea 1 del IQY: `https://www.inegi.org.mx/app/indicadores/exportacion.aspx`. Línea 2:
  los parámetros, entre ellos `cveser=733692,733719` (claves de serie: 733692 = total
  sector 31-33, 733719 = rama 3162), `aamin=1993&aamax=9999` (9999 = sin tope, siempre
  trae lo último), `frecuencia=Todo`, `orientacion=v`, `FileFormat=iqy`, `tematica=3`.
- Se pide por POST con esa línea de parámetros (igual que Excel). La respuesta es HTML con
  varias tablas: la de datos es la que tiene el encabezado "Periodos" en la primera
  columna, "Área geográfica" en la segunda ("00 Estados Unidos Mexicanos") y una columna
  por serie cuyo encabezado es la ruta completa del Banco con la unidad entre paréntesis
  ("… > 3162 Fabricación de calzado (Millones de pesos a precios de 2018) Trimestral /f1
  /p1 /r1"). Los periodos vienen como "1993/01" (año/trimestre) y, en series mensuales,
  "2007/01" (año/mes). Otra tabla trae las notas ("/p1 Preliminar /r1 Revisada") y la
  fuente ("/f1 Producto Interno Bruto Trimestral (PIBT)").
- Periodos con marca (23 oct 2026): los periodos más recientes traen la marca DENTRO de la
  celda del periodo, separada por un espacio: "2026/02 r1" (revisado), "2026/08 p1"
  (preliminar). DECISIÓN DE LA TUTORA (23 oct 2026): el reporte siempre usa el último
  periodo disponible, aunque traiga marca p1 o r1. El lector separa el periodo ("2026/02")
  de su marca ("r1"), guarda la marca en su propia columna ("Marca" en la copia CSV) y no
  descarta ninguna fila sin avisar: lo que no es un periodo dentro de la tabla de datos se
  lista en consola con su posición y los periodos entre los que quedó. La tabla de datos del
  Banco no trae filas vacías: la "(fila vacía)" que se avisaba hasta el 30 oct 2026 era el
  espaciador de la tabla de maquetación (ver "Hallazgos", 30 oct). Validacion debe
  registrar la marca del último periodo de cada serie.
- Con `FileFormat=csv` la misma dirección devuelve CSV en UTF-16, pero sus encabezados
  llevan comas sin comillas y se desalinean: el lector usa el HTML y guarda su propia copia
  CSV en UTF-8.
- Primer periodo 1993/01, último 2026/02 r1 al 23 oct 2026 (134 observaciones). La copia
  del 22 oct se quedó en 2025/04 (132) porque el filtro de entonces descartaba los periodos
  con marca (2026/01 r1 y 2026/02 r1); ver "Hallazgos", 23 oct.
- HALLAZGO, 4T 2025 de 3162 (variación anual de 2025/04): la maqueta (19 oct) dice −6.0 %;
  el dato al 23 oct 2026 da −6.2 % (14,601.243 contra 15,573.541 millones de pesos de
  2018), por revisión del INEGI. La participación en 31-33 da 0.3 %, como la maqueta. El
  último dato disponible es 2026/02 r1: 14,340.394 millones de pesos de 2018, variación
  anual −1.8 % (2026/01 r1: −4.4 %). Comprobado por Alejandro en Excel (IQY con conexión
  que se actualiza al abrir) y en el tabulado del PIBT.
- Columnas repetidas (25 oct 2026): una serie que cuelga de dos carpetas del árbol llega
  dos veces, con rutas distintas y valores idénticos, y hay que dejar una. Pero dos series
  DISTINTAS también pueden valer lo mismo: el total de un subsector de una sola rama y esa
  rama (323 y 3231, 324 y 3241 en S3), o una rama de una sola clase y esa clase (3161 y
  316110). `pruebas/prueba_iqy.py` quita por valores iguales y descarta esas ramas y
  clases sin nombrarlas. Regla para el núcleo (S-B): es la misma serie solo si coinciden
  los valores Y el último tramo del encabezado (nombre SCIAN con su unidad, por ejemplo
  "Total Industrias manufactureras (Índice base 2018=100)"); el aviso nombra cada columna
  que quita. Comprobado con las rutas que devuelve el Banco para cada clave (catálogo):
  las cuatro claves con dos rutas comparten el último tramo, y las claves distintas que lo
  comparten tienen valores distintos.
  REGLA NUEVA (9 dic 2026, decisión de Alejandro): es la misma serie solo si coinciden el
  ENCABEZADO COMPLETO (la ruta entera, con unidad, frecuencia y llamadas) Y los valores; una
  columna sin ningún número nunca cuenta como repetida. Por qué: en la consulta común de S7, las
  series de dependientes y de no dependientes de 2381, 2382, 2383, 4842 y 4922 tienen el mismo
  último tramo y vienen todas en «ND»; con la regla anterior se perdían las cinco de no
  dependientes (quedaban 95 series de 100 claves). Comprobado: en las 18 industrias, las hojas
  S1 a S6, S9 y S10, sus PNG y las filas de Oraciones y Validacion que no son de S7 y S8 salen
  idénticas con la regla anterior y la nueva; ninguna copia de `datos/series/` quitaba columnas.

# Consola y verificación

- Portada "PASO 1b", barra por industria y resumen con `consola.py`, como los otros pasos.
- Por industria: series actualizadas, series con copia anterior, series omitidas y por
  qué, último periodo de cada una.
- Archivo que falta: por cada nombre de `archivos_faltantes`, la tarjeta
  `consola.tarjeta_insumo` con su sección de `datos/series/comunes/INSTRUCCIONES.md`; sin
  sección, la tarjeta pide agregarla y no inventa pasos. Hoy la muestra
  `pruebas/prueba_series_inegi.py`; el `series_inegi.py` de la raíz hará lo mismo.
- Verificación antes de escribir el Excel: cada serie tiene periodos consecutivos sin
  huecos; la variación anual recalculada desde la hoja coincide con Oraciones (tolerancia
  0.1); el ranking suma 100.0 ± 0.1; las clases recibidas son subconjunto de las pedidas.
- Nunca se escribe una hoja con una serie vacía: se omite y se anota.

# Reproducibilidad (acuerdo del 22 oct 2026)

- Los IQY y sus copias viajan en el paquete de entrega (`empaquetar.py` incluye
  `datos/series/`).
- Actualizar la maqueta es volver a correr `series_inegi.py` y después `reporte_mip.py`.
- Si el INEGI cambia la dirección de las consultas, se regeneran los IQY desde el Banco y
  se sustituyen los archivos; el código no cambia. El LEEME explica cómo (tarea S-E).

# Hallazgos por fuente

Se anotan aquí con fecha y quién lo vio, para que las dos familias aprendan de las dos
fuentes.

- 2026-10-22 (Lázaro): el enlace de la tutora `sinegi.page.link/6GNA` abre el tema 600917
  del Banco de Indicadores = "Cuentas nacionales › Producto interno bruto trimestral, base
  2018 › Valores a precios de 2018"; el tema padre 600916 agrupa también los valores a
  precios corrientes y los índices. El Banco exporta XLS, IQY, CSV y TSV desde Descargar.
- 2026-10-22 (Lázaro): el INEGI avisa que desde el 1 dic 2025 solo existe la versión nueva
  del Banco; los IQY de la versión anterior requieren su convertidor
  (`/app/indicadores/convertidoriqy.aspx`). Generar los IQY siempre desde la versión nueva.
- 2026-10-22 (Lázaro): el PIB trimestral base 2018 llega a rama (86 ramas manufactureras),
  no a clase; la EMIM y el INPP llegan a algunas clases.
- 2026-10-22 (Lázaro): primer IQY real leído sin token (sección "Cómo lee un IQY el
  programa" y `pruebas/prueba_iqy.py`). Las claves de serie van en el propio IQY
  (`cveser`), así que el catálogo `claves_series.xlsx` solo las documenta. El Banco marca
  con /p1 y /r1 los periodos preliminares y revisados: conviene que Validacion lo copie.
- 2026-10-22 (Lázaro, segundo IQY, claves 702139, 702145, 702233 y 702239, 2007/01 a
  2025/12; se borró el mismo día porque el tercer IQY contiene esas cuatro series). En el Banco de Indicadores la EMIM
  serie 2018 publica el índice de personal ocupado total y los índices de remuneraciones
  medias reales por persona solo hasta SUBSECTOR (316), no a rama 3162 ni a clase. La
  maqueta (páginas 76 y 91) grafica rama y dos clases citando la EMIM: esas series tienen
  que venir de los tabulados de la EMIM, no del Banco. Pregunta para la tutora (9.45).
  Además, las remuneraciones del Banco son índices 2018 = 100 (ya reales, deflactadas por
  el INEGI), no pesos como en la maqueta. Y cuando una serie cuelga de dos ramas del árbol
  ("Indicadores económicos de coyuntura" y "Manufacturas") la respuesta la repite con
  encabezados distintos y valores idénticos: el lector conserva una (prueba_iqy.py).
- 2026-10-22 (Lázaro, tercer IQY: `S4_S5_S6_emim_indices_316_y_personal_total_3162.iqy`,
  rama "Manufacturas" del árbol, 18 series (la copia trae 17 columnas: ver 25 oct), 2007/01 a 2025/12). Resultado del nivel que
  alcanza cada indicador de la EMIM en el Banco: índice de volumen físico de producción,
  índice de personal ocupado total e índices de remuneraciones (reales, medias y totales)
  llegan SOLO a subsector 316. El único que baja más es "Personal ocupado total" en número
  de personas: 316, 3161, 3162, 316211, 316213, 3169, 316991 y 316999. Esas dos clases
  (316211 y 316213) son exactamente las que grafica la maqueta en las páginas 5 y 76, lo que
  sugiere que la responsable construyó sus índices por clase a partir de los absolutos (o
  de los tabulados de la EMIM). Comprobación contra el "texto automático" de la página 76
  (noviembre de 2025): con las personas del Banco, 31-33 da −2.3 %, 3162 −4.2 %, 316211
  −5.9 % y 316213 +1.3 %; la maqueta dice −2.5, −1.5, −2.5 y +2.0. No coincide: revisiones
  del INEGI (/p1, /r1) u otra fuente. El volumen físico por clase (página 5) no está en el
  Banco en ninguna forma; podría salir de "Volumen y valor de producción por clase de
  actividad y producto" (absolutos por producto), por confirmar.
- 2026-10-22 (Lázaro, cuarto IQY: `S9_S10_inpc_general_inpp_general_3133.iqy`, claves
  910392, 910492 y 910503, 1969/01 a 2026/02). INPC general (base 2a quincena de julio de
  2018, actualización de canasta 2024): febrero de 2026 = 144.307, variación anual 4.0 %,
  IGUAL que la maqueta (144.3 y 4.0 %, página 92 y 93); la serie del Banco empieza en 1969.
  INPP "con petróleo y con servicios" (base julio 2019): febrero de 2026 = 133.8 y 1.3 %,
  mientras la maqueta dice 133.6 y 1.1 %. Quinto IQY (clave 910491, borrado el mismo día por no
  usarse): "INPP sin petróleo y con servicios" da 134.5 y 1.7 % en febrero de 2026,
  más lejos todavía. Así que la cifra de la maqueta es el INPP general "con petróleo y con
  servicios" en una versión anterior (el Banco marca febrero de 2026 como preliminar, /p1)
  u otra variante que hay que preguntar a la tutora. Mientras, el programa toma "con
  petróleo y con servicios", que es el INPP de los boletines del INEGI. En el Banco el INPC no baja
  del agregado subyacente (sin genéricos, sin "Calzado y otros tipos de calzado") y el INPP
  no baja de sector (31-33, sin rama 3162 ni clases): esas series de la maqueta salen del
  sistema de índices de precios del INEGI (`inegi.org.mx/app/indicesdeprecios/`), no del
  Banco. Mismo caso que la EMIM por clase (S-8).
- 2026-10-23 (Alejandro): las tres copias del 22 oct estaban cortas. El Banco escribe la
  marca dentro de la celda del periodo ("2026/02 r1", "2026/08 p1") y el filtro de
  `pruebas/prueba_iqy.py` solo aceptaba "AAAA/MM": descartaba sin avisar justo los
  periodos más recientes. Corregido el 23 oct (decisión de la tutora: se usa el último
  periodo aunque traiga marca). Últimos periodos reales al 23 oct 2026: PIB trimestral
  2026/02 r1 (no 2025/04; 2 periodos perdidos), EMIM 2026/08 p1 (no 2025/12; 8 perdidos),
  INPC e INPP 2026/09 p1 (no 2026/02; 7 perdidos). Los valores de los periodos que ya
  estaban en la copia del 22 oct no cambiaron. Por eso los hallazgos de arriba que dicen
  "2007/01 a 2025/12" (EMIM) o "1969/01 a 2026/02" (INPC e INPP) describen las copias
  cortas, no lo que publica el Banco.
- 2026-10-25 (Alejandro, IQY `S3_vab_anual_ramas_corrientes.iqy`, 108 claves, 780967 a
  781074): Cuentas nacionales › Cuentas de bienes y servicios, base 2018 › A precios
  corrientes › Valor agregado bruto en valores básicos, por rama de actividad › 31-33
  completo (total, 21 subsectores y 86 ramas; el Banco admite hasta 500 series por
  selección). Calzado en 2024: 0.3 % y lugar 59 de 86, IGUAL que la maqueta (p. 7); el
  orden coincide en los lugares revisados (1 a 6 y 56 a 59). Revisiones del INEGI contra
  la maqueta: 3361 da 11.9 % (12.0) y 3116 6.3 % (6.1). "Resto de las ramas" = 4.3 %
  sumando montos (4.4 con 100 menos los redondeados). La página dice "FIJO": el IQY va de
  2024 a 2024. El Banco escribe SIEMPRE `aamax=9999`, aunque se elija otro año final; se
  cambió a mano a `aamax=2024` y el INEGI lo respeta (devuelve solo 2024). Ya existe 2025
  p1 (Calzado 0.28 %, lugar 61), que no se usa por ser página fija. La tabla de la maqueta
  no lista las 86 ramas: va del lugar 1 al de la industria y cierra con "Resto de las
  ramas", mientras la sección "Gráficas" dice "tabla de las 86 ramas" (a revisar con el
  EQUIPO WORD en S-C). RESUELTO el 8 dic 2026 por la VF: la tabla va del lugar 1 al de la
  industria y cierra con "Resto de las ramas" (sección "Gráficas" corregida).
- 2026-12-08 (Alejandro, tabla de la p. 7 y versión de los datos). En la VF de Calzado y en
  las maquetas Cemento26 y Hule26 (`C:\INEGI\referencias\`) la tabla es una imagen (metarchivo),
  no una tabla de Word: Arial, encabezado Lugar | Concepto | % (Hule: «Denominación»), el
  total, los lugares 1 al de la industria con su renglón en amarillo #FFFF00 y «Resto de las
  ramas». Las maquetas usan DOS versiones distintas de 2024: la VF y Cemento26 (3361 12.0 %,
  3116 6.1 %, 3273 1.8 %) y Hule26 (3361 11.8 %, 3314 2.2 %, 3273 1.7 %). La consulta vigente
  (descargada el 8 dic a una carpeta temporal, no a `datos/`) es idéntica a la copia del 26
  oct (0 de 86 ramas distintas) y no coincide con ninguna: contra la VF difieren 17 de 58
  renglones leídos, contra Cemento26 4 de 14 y contra Hule26 6 de 41. Coinciden el lugar, la
  participación y el Resto de Calzado (59, 0.3 %, 4.3), el lugar de Cemento (15) y el de Hule
  (41, 0.6 %); Cemento sale 1.7 % (su maqueta, 1.8 %) con Resto 40.5 (40.6) y Hule con Resto
  12.2 (12.3). Pregunta S-12 para la tutora. También: el Banco nombra «3327 - Maquinado de
  piezas…» con guion; `series_scnm.py` lo quita del nombre.
- 2026-10-25 (Alejandro, IQY `S7_S8_puestos_y_remuneracion_media_3162.iqy`, claves 785434,
  785803 y 786172, 2003 a 2025 p1; carpeta Cuentas de bienes y servicios, base 2018 ›
  Insumos de mano de obra). S7: los puestos de la maqueta (p. 75) son los remunerados
  dependientes de la razón social MÁS los no dependientes; la suma reproduce exacto 2003 a
  2023 (2021: 120,918 contra 120,919). 2024 revisado: 102,397 contra 101,521 de la maqueta
  (variación −13.9 % contra −14.7 %). Último dato: 2025 p1, 96,995 puestos, −5.3 %. Los no
  dependientes bajan de 14,434 (2003) a 1,885 (2024); la caída empieza en 2014 y sigue
  después de la reforma de subcontratación de 2021. S8: (remuneración media 786172 / 12) /
  INPC promedio anual × 100, con el INPC en base 2a quincena de julio de 2018, reproduce
  la página 90 en 20 de 22 años; 2011 da 7,240 contra 7,246 (por revisar la etiqueta) y
  2024, revisado, 7,666 contra 7,650 (+0.6 % contra +0.4 %). Último dato: 2025 p1, 7,811
  pesos, +1.9 %. La remuneración media del Banco es exactamente la remuneración de
  asalariados entre los puestos remunerados (23 años), así que S8 no necesita la
  remuneración total. La maqueta dice "por cada persona ocupada"; el cálculo es por puesto
  de trabajo remunerado (redacción, EQUIPO WORD). Las páginas 75 y 90 no dicen FIJO: el
  IQY va sin tope (`aamax=9999`) y se confirma con la tutora (S-11). En el Banco, la rama
  3169 no publica no dependientes en 2025 (ND).
- 2026-12-09 (Alejandro, S7 y S8 implementados). IQY comunes nuevos en `datos/series/comunes/`:
  `S7_puestos_dependientes_y_no_dependientes.iqy` (100 claves) y `S8_remuneracion_media_anual.iqy`
  (50), la unión sin repetir de las descargas definitivas del respaldo
  `C:\INEGI\referencias\BIE_S7_S8_INPC_09dic2026_v3\` (S7/01, 04, 05, 06, 07 y 09; S8/01 a 04),
  sin S7/08 (descargas intermedias), sin S7/02 y 03 (desde 2005; los sustituye S7/09) y sin la
  clave 785487 de S7/06, que es DEP 3339 y no 3399 (la corrige S7/07; confirmado pidiendo cada
  clave sola con `pruebas/nombres_por_clave.py`: 150 claves, una ruta cada una, 0 errores). El
  Banco acepta cada unión en una sola consulta; copias del 9 dic. El INPC de S8 es el general
  del IQY común de S9 (865586, base segunda quincena de julio de 2018): sus 681 meses son
  iguales, a la precisión que publica, al .xls del INPC del respaldo (865541), y el promedio de
  2024 / 100 = 1.3538458333. Comparación única contra los .xls del respaldo: 805 cifras, 0
  diferencias (puestos, totales y remuneraciones de las siete industrias con datos; S8 real
  recalculado con el INPC del .xls). Los controles de Calzado, Cemento y Hule quedan en
  `pruebas/control_s7_s8_bie_2026-12-09.csv` con el nombre y el SHA-256 de cada .xls.
  VF de Calzado (pp. 75 y 90, transcritas en `pruebas/vf_calzado_s7_s8.csv`): 2003 a 2023
  iguales. Las dos diferencias registradas el 25 oct NO se ven en la VF: S7 2021 y S8 2011
  tienen el último dígito tapado por la etiqueta vecina; medida la altura de las barras, la de
  S8 2011 da 7,238 (±3), compatible con 7,240 (el programa) y no con 7,246; la de S7 no
  distingue 120,918 de 120,919. 2024 lo revisó el INEGI: S8 original de la VF 124,286 →
  7,650.18; dato vigente 124,546 → 7,666.19 (S7: 101,521 en la VF, hoy 102,397). Cemento S8
  2024 = 324,110 / 12 / 1.3538458333 = 19,949.96 (su maqueta: 19,950). Hule S7 2022 = 64,507 +
  5,763 = 70,270 y 2025 = 62,355 + 4,499 = 66,854. La maqueta de Hule no sirve de control en S6
  y S8: sus páginas traen las cifras de Calzado (7,650 y 3.8/3.5/5.1). Con datos: Calzado,
  Cemento, Hule, Farmacéutica, Gráfica, Construcción (sector 23) y Lavanderías (una sola unidad,
  8122: S8 completo; S7 con 2022 a 2025 vacíos porque el INEGI no publica los no dependientes).
  Sin datos, con su motivo por rasgo: Cerveza, Tequila, Mezcal (clase), Chocolate, Juguetes y
  Química (clases sin rector), Textil y Automotriz (sin rector, 9.42), Restaurantes (la consulta
  no trae 722), Autotransporte y Mensajería (no trae 484 ni 492, y 4842 y 4922 son ND).
- 2026-12-15 (Alejandro, notas de alcance). S7 y S8: se agregaron 484, 492 y 722 a los IQY
  (sección de INSTRUCCIONES.md); la copia nueva trae las 150 series anteriores iguales, celda por
  celda y con las mismas marcas. Los tres subsectores traen 2025 completo (dependientes 484:
  1,107,750; 492: 101,375; 722: 1,307,560), así que Autotransporte, Mensajería y Restaurantes ya
  no necesitan la regla F. Con la regla C salen Cerveza, Tequila y Mezcal (rama 3121) y Chocolate
  (3113); Lavanderías, con la F, presenta 2021 (8122 no publica los no dependientes de 2022 a
  2025). Automotriz, Textil, Juguetes y Química: S7 suma los puestos de sus unidades y S8
  pondera la remuneración media por los puestos dependientes (2025: Textil 407,840 puestos y
  8,560 pesos; Automotriz 960,464 en 2024, porque 2025 trae un no dependiente en ND, y 22,117
  pesos en 2025). S2 de las no manufactureras (Restaurantes 1.3, Lavanderías 1.1 con 812,
  Mensajería 0.1, Autotransporte 4.3, 3T 2026 p1): contra el valor agregado bruto total, como
  Construcción, con su nota. S3: Textil por subsectores reproduce su maqueta (1.8%, lugar 15 de
  los 21 subsectores, mismos 22 renglones). Automotriz (subsectores de toda la economía, 4.6%,
  lugar 2 de 78) y Chocolate (producción bruta de los Censos 2024 entre ramas) no se
  reproducen: la cifra de Automotriz sí (4.61) pero la lista de la maqueta omite 7 subsectores
  y con los 79 publicados el lugar sería 6; la de Chocolate no (clases 311340 + 311350 = 0.89%
  del total de las ramas manufactureras, no 1.2): quedan en `ranking_pendiente` para la tutora.
  S2 de Construcción: su maqueta mide contra la economía total, y su gráfica es
  23 / valor agregado bruto total a precios corrientes (1T 1993 5.6, 2T 1993 5.1, 3T 1994 7.0, 2T
  1995 4.5, 2T 2020 5.0, 4T 2023 7.4); contra el PIB a precios de mercado daría 5.4, 4.9, 6.7, 4.3,
  4.7 y 6.9. El 3T 2025 de la maqueta (6.8) ya fue revisado por el INEGI (r1): hoy da 6.6; el
  último trimestre, 3T 2026 p1, da 7.1. Claves: VAB total 734409, Total sector 23 734424 (precios
  corrientes).
- 2026-12-09 (Alejandro, S6 implementado; propuesta y scripts en
  `C:\INEGI\referencias\s6_scripts\`). Decisión de la tutora: el procedimiento de su libro de
  Cemento `REmuneracionesEMIM_3.xlsx`, «pagados por esa razón social». Media nominal =
  remuneraciones pagadas al personal dependiente de la razón social (miles de pesos) / personal
  dependiente × 1000 (`Calc!L4`); real = nominal / (INPC general del mes / 100) (`Calc!P4`);
  variación = (real del último mes / real del mismo mes del año anterior − 1) × 100 con las medias
  sin redondear (`Tablas!K101`), un decimal. Fuente: tabulado común
  `EMIM_dependiente_2018_2026-12-09.xlsx` (EMIM_NACIONAL_0, 2018/01 a 2026/09); INPC del IQY común
  de S9. Controles: 3273 en 2018/01, 41,395 personas y 351,772 miles → 8,497.93 nominal y 8,601.58
  real; con los insumos de `Calc` (consulta del 17 jun 2026, filas 89 = 2025/02 y 101 = 2026/02),
  3273, 327310, 327320 y 327330 dan 3.5918 / −0.3043 / 7.0220 / 4.5282, iguales a `Tablas!K101`
  (redondeados, 3.6 / −0.3 / 7.0 / 4.5, la maqueta de Cemento); la variación que publica el INEGI
  es igual a la calculada sobre los Dato (29,202 comparaciones por variable, 0 diferencias; 7,536
  «ND», todos en 2018). REVISIÓN DEL INEGI: con el tabulado del 9 dic, Cemento 2026/02 da 0.6 /
  0.1 / −1.1 / 5.9; cambiaron 15 de los 16 insumos de `Calc` (los mayores, en 2025/02: 3273
  personal −570 y remuneraciones +23,259 miles; 327320 remuneraciones +31,775, +6.35 %); el INPC
  no cambió. La nota general del tabulado lo explica («fueron revisados y actualizados por la
  incorporación de cuestionarios y datos aclarados por los informantes… de forma
  extemporánea»). Calzado no coincide con su maqueta (p. 91, enero de 2026: 3.8 / 3.5 / 5.1, el
  método anterior de remuneraciones totales): con el método nuevo da 5.1 / 6.2 / 2.1; no es meta
  de validación. Hule no se valida (su maqueta trae las cifras de Calzado). Último mes, 2026/09:
  Calzado 4.2 / 3.9 / 4.9; Cemento 0.1 / −4.6 / 4.6 / −0.4; Hule 4.9 / 5.1 / 3.1 / 4.6. La EMIM
  no publica 327391, 327399, 316212, 316214, 316219 ni 326212 («No se publica»), ni las clases de
  Tequila y Mezcal; las no manufactureras quedan «Sin datos». Rótulo nuevo «Periodo remuneraciones
  EMIM» (el tabulado de índices cierra en agosto y el de dependientes en septiembre); mientras el
  Word lea «Periodo EMIM» en la p. 91, el mes del texto será el de S4 y S5 (pedido al EQUIPO
  WORD en el PR). En la maqueta de Cemento la tutora dejó: «SUGERENCIA: PONER A QUI MEJOR LOS
  ÍNDICES PORQUE LOS ABSOLUTOS YA ESTÁN EN LA GRÁFICA ANTERIOR»; conviene confirmarlo con ella.
- 2026-10-25 (Alejandro, catálogo): `pruebas/nombres_por_clave.py` pidió cada clave sola
  al Banco: 134 claves distintas (136 en `cveser`), 0 errores. Las 108 de S3 confirman los
  códigos que se habían asignado por posición. S4_S5_S6 lleva 18 series distintas, no 17:
  la copia trae 17 columnas porque la clase 316110 (702927), única clase de la rama 3161,
  vale lo mismo que 3161 y el lector la quita. 702139, 702145, 702233 y 702239 cuelgan de
  dos carpetas; 702233 y 702239 con dos nombres distintos ("…considerando utilidades
  repartidas" y "…por persona remunerada…"). Cuando las claves vienen de carpetas
  distintas, el Banco agrega al IQY el parámetro `ramas=` (las carpetas del árbol).
- 2026-10-25 (Alejandro, lector): con `prueba_iqy.py` corregido (PR #69), S3 llega con 106
  series en vez de 108: quita las ramas 3231 y 3241 por valer lo mismo que los totales de
  los subsectores 323 y 324, de una sola rama, y el aviso no dice cuáles. Con esa copia el
  ranking tendría 84 ramas, sin 3241 (lugar 6, 2.7 %), y Calzado saldría en el lugar 57.
  Por eso la copia CSV de S3 no se guarda hasta que S-B cambie la regla (sección "Cómo lee
  un IQY"). La de S7-S8 sale completa: 23 observaciones, 2003 a 2025 p1, marca en su
  columna. Las copias en UTF-8 sin BOM se ven con acentos rotos al abrirlas en Excel; con
  `utf-8-sig` se leen bien en los dos.
- 2026-10-30 (Alejandro, núcleo): la "(fila vacía)" que avisaban todas las descargas no
  venía del INEGI. La respuesta trae la tabla de datos (`tableContainerSinScroll`) dentro de
  una tabla de maquetación (`tablePrincipalSinScroll`), que después de ella tiene una fila
  espaciadora `<tr><td></td></tr>` y luego la tabla de notas. `_Tablas` no seguía los
  `</table>` y sumaba esa fila a la última tabla abierta, la de datos. Comprobado en los 5 IQY
  de Calzado: dentro de la tabla de datos cada `<tr>` y cada `<td>` cierran, y vienen
  exactamente el encabezado y los periodos (134, 1, 236, 23 y 693); ninguna fila vacía ni
  periodo sin valor, ni al final ni en medio. Se corrigió `_Tablas` (cada fila va a la tabla
  que la contiene) sin silenciar nada: lo que no es periodo dentro de los datos se sigue
  avisando, con su posición y sus periodos vecinos, y "vacía" (todas sus celdas vacías o con
  solo espacios) se distingue de "sin periodo" (otra celda trae algo). Con el núcleo
  anterior y el corregido salen idénticas las filas, las series, las notas y la copia CSV de
  las 5 respuestas; solo desaparece el aviso. Prueba: `pruebas/test_series_inegi.py`. Las
  copias CSV nunca tuvieron esa fila (el núcleo solo escribe periodos), así que por esto no se
  regenera ninguna. La de S3 completa (108 series, 26 oct) está en `borrador/s-b-scnm` y es
  igual a la respuesta del 30 oct. La de S4_S5_S6 del 23 oct, hecha con el lector anterior,
  trae 17 de 18 series (sin 316110) y se conserva con su aviso conocido ("Quedan 17 series…"):
  la decisión del 29 oct lleva la EMIM al tabulado común (`datos/series/comunes/`, índices
  desde 2007 y absolutos desde 2018), que trae 316110 y es igual mes a mes al IQY en los
  índices de personal y de volumen (236 meses) y en el personal en número de personas (104
  meses). Las dos remuneraciones del Banco (media con utilidades y total real) no están en el
  tabulado (S-9). El IQY se retira cuando `series_mensuales.py` lea lo común.

# Pendientes por decidir en equipo (22 de octubre de 2026)

- **S-1.** RESUELTO el 22 oct 2026: formato del IQY y de la tabla fijados con el primer
  IQY real (sección "Cómo lee un IQY el programa"); cierra 9.44. La EMIM devuelve la misma
  forma con periodos "AAAA/MM" (segundo IQY). Falta comprobar INPC e INPP. 23 oct 2026:
  comprobados, misma forma; los periodos recientes traen marca ("AAAA/MM p1" o "r1"), que
  el lector separa en su propia columna (decisión de la tutora: se usa el último periodo).
- **S-8. Nivel de la EMIM en el Banco (22 oct 2026).** Los índices de volumen físico,
  personal ocupado y remuneraciones llegan solo a subsector 316; la maqueta usa rama y
  clases. Solo "Personal ocupado total" en personas llega a 3162, 316211 y 316213.
  Preguntar a la tutora de dónde salen sus series por clase (tabulados de la EMIM) y con qué
  cifras hizo el texto de la página 76, que no coincide con las personas del Banco.
- **S-10. Precios por rama, clase y genérico (22 oct 2026).** El Banco solo da el INPC
  general y el INPP por sector; el genérico "Calzado y otros tipos de calzado" y el INPP de
  3162, 316211 y 316219 están en el sistema de índices de precios, que exporta a Excel pero
  no a IQY. Decidir con la tutora cómo entran: descarga manual a `datos/series/` o
  consulta directa a ese sistema. Comprobar también qué INPP general usó: "con petróleo y
  con servicios" da 133.8 y 1.3 % en febrero de 2026, "sin petróleo y con servicios" 134.5 y
  1.7 %, y la maqueta dice 133.6 y 1.1 %.
- **S-9. Índices propios a partir de absolutos (22 oct 2026).** Si la responsable construyó
  los índices por clase desde el número de personas (promedio de 2018 = 100), la etapa 1
  podría hacer lo mismo con su regla escrita (índice = personas del mes / promedio mensual
  de 2018 × 100; con los datos del Banco, 3162 en diciembre de 2025 = 84.4) y las
  remuneraciones medias en pesos de 2018 desde "Remuneraciones pagadas al personal ocupado"
  entre personas, deflactadas con el INPC, si esas series llegan a clase. Es una decisión
  metodológica: no se programa hasta que la tutora lo confirme (9.45).
- **S-2.** D-5: participación y ranking a precios corrientes o constantes.
- **S-3.** D-6: deflactor y regla exacta de las remuneraciones a pesos de 2018. RESUELTO
  para las series anuales (S8) el 25 oct 2026 con la maqueta (delegación de la tutora):
  INPC promedio de los 12 meses, en su base original (2a quincena de julio de 2018 = 100).
  Falta la regla de las mensuales (S6). RESUELTO para S6 el 9 dic 2026 por la tutora (consulta
  directa de Alejandro): el método de su libro de Cemento (`REmuneracionesEMIM_3.xlsx`), media
  mensual por persona dependiente de la razón social / INPC del mes; hallazgo del 9 dic.
- **S-4.** Nombres de hoja, columnas y rótulos de Oraciones de arriba: los confirma el
  EQUIPO EXCEL y pasan a la sección 5.7 del plan antes de que el Word los lea.
- **S-5.** Genérico del INPC por industria (15 industrias) y clases que publican la EMIM y
  el INPP en cada una: lo valida la tutora.
- **S-6.** Qué significan las notas "COMBO" de la maqueta (aspecto de las gráficas).
- **S-7.** Si el Excel de series lleva además un IQY incrustado para que quien lo abra
  refresque en Excel; openpyxl no crea conexiones de consulta web, así que sería un archivo
  junto al Excel, no dentro.
- **S-11. Páginas anuales sin "FIJO" (25 oct 2026).** La maqueta marca FIJO la página 7
  (S3, 2024), pero no la 75 ni la 90 (S7 y S8, también anuales del SCNM). Hoy sus IQY van
  sin tope y traen 2025 p1. Confirmar con la tutora si se actualizan al último año, como
  las series mensuales y trimestrales, o se quedan en 2024 (9.45). 9 dic 2026: el programa
  usa el último año publicado (2025 p1) y la constante `ANIO_CORTE_SCNM` de
  `motores/series_scnm.py` fija otro año en una línea cuando se decida; el Origen de las
  cifras de las pp. 75 y 90 lo dice.
- **S-12. Versión de los datos de la página 7 (8 dic 2026).** La página es FIJA en 2024, pero
  sus maquetas usan dos versiones distintas de los datos de 2024 (VF y Cemento26; Hule26) y
  la que publica hoy el INEGI es una tercera (hallazgo del 8 dic). El lugar de Calzado (59),
  Cemento (15) y Hule (41) es el mismo en todas, pero Cemento da 1.7 % en lugar del 1.8 % de
  su maqueta y cambian algunos lugares intermedios de la tabla. Preguntar a la tutora qué
  fecha de consulta usamos; mientras tanto, el programa usa la copia del 26 oct, igual a la
  vigente. Tampoco se ha visto con ella una tabla de más de 59 lugares (se dibuja con aviso).

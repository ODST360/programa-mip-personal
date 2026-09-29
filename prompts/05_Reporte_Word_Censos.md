| **Etapa**       | Propuesta de una cuarta etapa: reporte Word de Censos Económicos        |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 0.3 BORRADOR, 29 de septiembre de 2026 (0.3 registra las decisiones C-1, C-2 y C-3 del dueño del repo; 0.1 del 24 sep; 0.2 agrega el origen de cada indicador y corrige las oraciones de informalidad, tecnologías, financiamiento e ingresos por internet para que digan lo que el motor calcula). Es una PROPUESTA del EQUIPO WORD para presentar a la tutora y a la responsable; nada de lo que aquí se describe está programado todavía |
| **Programa**    | No existe aún. Será una parte nueva de `reporte_mip.py` (decisión C-3: un solo Word por industria), que lee los 12 Excel de indicadores CE |
| **Responsable** | EQUIPO WORD (PLAN_EQUIPO.md, sección 3)                                |

# Para qué es este documento

El capítulo de cadenas de valor (etapas 1 a 3, prompts 01 a 03) ya está resuelto: el
programa calcula la MIP, dibuja las gráficas y arma el Word por industria. En paralelo,
`ejecutar.py` genera desde hace meses **12 indicadores de Censos Económicos por
industria**, que hoy solo existen como archivos de Excel: nadie los ha llevado a un
documento.

Este borrador propone cómo hacerlo. No es un contrato todavía: es lo que el EQUIPO WORD
llevaría a la reunión para que la responsable apruebe, corrija o descarte. Todo lo que
requiere su decisión está en la última sección.

# De dónde sale la propuesta

De dos lugares, no de la imaginación:

1. **`prompts/referencias/TextilConfPublicado.pdf`**, el estudio publicado por el INEGI
   "Conociendo la industria textil y de la confección" (Colección de estudios sectoriales
   y regionales, 2024). Su índice muestra que el capítulo "Cadenas de valor" (páginas 17
   a 24) es exactamente el que ya replicamos, y que **justo después vienen los capítulos
   hechos con Censos Económicos**: "Características de las unidades económicas" (25),
   "Tamaño de los establecimientos" (26), "Personal ocupado según sexo" (30) y
   "Capacitación" (32). Esas páginas son la maqueta natural de lo que falta.
2. **Los 12 Excel que el programa ya genera**, cuya estructura se revisó indicador por
   indicador para no proponer ninguna sección que no tenga datos detrás.

Tres patrones que se copian del documento publicado:

- **Pregunta de sí o no** (página 32, "¿Se dio capacitación al personal ocupado?"): barras
  apiladas al 100 % con dos series, "Sí" y "No", y el porcentaje dentro de cada tramo. Es
  la forma de todos nuestros indicadores de tecnología digital, ventas por internet,
  financiamiento y discapacidad.
- **Reparto por tamaño** (página 26): barras agrupadas con tres series —unidades
  económicas, personal ocupado y producción bruta— sobre los cuatro tamaños de
  establecimiento. Es exactamente nuestro indicador 01.
- **Composición por sexo** (página 30): barras apiladas al 100 %, mujeres y hombres.

Y tres detalles de forma que ahí cambian respecto a nuestro capítulo de MIP: el título de
la gráfica lleva las unidades **en paréntesis y en el renglón de abajo** ("(Porcentaje)"),
la fuente dice **"Fuente: INEGI. Censos Económicos, 2019."** en vez de la de la Matriz, y
la nota que define un concepto va con asterisco al pie de la página.

# Entrada y salida propuestas

- **Entrada**: la carpeta `Indicadores_CE/` de la industria, con sus 12 Excel. La genera
  `ejecutar.py` con las opciones 1 o 3, en `resultados/<Industria>/Indicadores_CE/`.
- **Salida**: el mismo Word por industria que ya genera `reporte_mip.py`, en `resultados/Reportes_Word/`, con el capítulo de Censos añadido (C-3).
- Los archivos se localizan por su **número de orden** (`01_`, `02_`, …), nunca por el
  nombre completo, porque el resto del nombre varía
  (`01_Estratos_Cerveza_COMPLETO_Formateado.xlsx`, `09_Por_sexo_Cerveza_ajustado_FINAL…`).
- Igual que el Word de MIP: el programa **no calcula nada**. Lee los porcentajes que ya
  están en los Excel y solo los presenta. Si un dato falta, se omite la oración y se avisa.

# Estructura propuesta (una sección por página)

Siete secciones, de los 12 indicadores. El orden va de lo general a lo particular, como en
el estudio publicado.

1. **Características de las unidades económicas.** Párrafo de entrada con el número de
   unidades económicas, el personal ocupado y la producción bruta de la industria
   (indicador 01, hoja `Rama_y_clases_detectadas`, que trae los tres totales). Sin gráfica.
   Ojo: la página 25 del estudio publicado sí lleva una, pero es la evolución del número
   de establecimientos en 2003, 2018 y 2023, y mezcla dos Censos Económicos con el DENUE.
   Nuestros Excel traen un solo levantamiento, así que esa serie **no se puede reproducir**
   y no se inventa.
2. **Tamaño de los establecimientos.** "El X% de los establecimientos fueron micro y
   generaron el Y% de la producción; en contraste, las grandes, que son el Z%,
   concentraron el W% del personal ocupado." Gráfica: barras agrupadas de unidades
   económicas, personal ocupado y producción bruta por tamaño (indicador 01, hoja
   `TablasCon100`). Nota al pie con los rangos de personal de cada tamaño, como en la
   página 26.
3. **Personal ocupado según sexo.** "Del personal ocupado, el X% fueron hombres y el Y%
   mujeres", y en qué tamaño de establecimiento la participación de las mujeres es mayor.
   Gráficas: barras apiladas del total (indicador 09) y por tamaño (indicador 10).
4. **Informalidad.** "De las unidades económicas con hasta 5 personas ocupadas, el X%
   fueron informales" (indicador 05) y cómo se reparte el personal informal entre mujeres
   y hombres (indicador 12). La base de datos solo registra informalidad en los estratos
   "Hasta 2" y "3 a 5", así que la cifra NO puede decirse de toda la industria: en Cerveza
   es 37.2 % sobre las micro de hasta 5 personas y sería 18.6 % sobre todas las unidades.
   Gráfica: barras apiladas de los estratos Hasta 2, 3 a 5 y Hasta 5.
5. **Tecnología digital.** "El X% de las unidades económicas usaron algún tipo de
   tecnología digital" (indicador 02) y, "de las que usaron tecnología digital, el Y%
   usó …" (indicador 06: su base son las que sí usaron, y como una unidad puede usar
   varias, los porcentajes no suman 100). Gráficas: apiladas sí/no por tamaño y tabla de
   tipos de tecnología.
6. **Ventas por internet.** "El X% de las unidades económicas realizaron ventas por
   internet" (indicador 03) y "las unidades que venden por internet concentraron el Y% de
   los ingresos de la industria" (indicador 08). OJO: el 08 mide los ingresos TOTALES de
   las unidades que venden por internet, no lo que vendieron por internet; la oración no
   puede decir "el Y% de los ingresos provino de ventas por internet".
   Gráficas: apiladas sí/no por tamaño y columnas de la participación en los ingresos.
7. **Financiamiento.** "El X% de las unidades económicas obtuvieron financiamiento"
   (indicador 04) y, "de las que lo obtuvieron, el Y% acudió a …" (indicador 07: base las
   que sí obtuvieron; respuesta múltiple, no suma 100). Gráficas: apiladas sí/no por tamaño y
   tabla de fuentes.
8. **Inclusión laboral.** "El X% de las unidades económicas contrataron personal con
   discapacidad" (indicador 11), y en qué tamaños se concentra. Gráfica: apiladas sí/no
   por tamaño.

Cada sección lleva, como en el capítulo de MIP: encabezado, uno o dos párrafos con las
cifras, título de gráfica centrado en negrita, unidades entre paréntesis, la gráfica, la
fuente y, cuando haga falta, la nota al pie.

# Anclajes propuestos (qué leería el Word de cada Excel)

Esto es lo que habría que **acordar con el EQUIPO EXCEL**, porque esas hojas las escribe
su motor `generar_indicadores_SELECTOR.py` y hoy no hay ningún compromiso de que no
cambien de forma. Es el equivalente de la sección 5.1 de PLAN_EQUIPO.md para los Excel CE.
Lo que hay hoy, revisado sobre la industria Cerveza:

| Indicador | Hoja | Qué trae |
|---|---|---|
| 01_Estratos | `TablasCon100` | Encabezados `Grupos, Estrato, Unidades económicas, Personal ocupado, Producción bruta`; fila `Total` en 100 y una fila por estrato |
| 01_Estratos | `Rama_y_clases_detectadas` | Totales absolutos: unidades económicas, personal y producción bruta |
| 02_Uso_de_TICs | `Hoja1` | `Grupos, Estrato, Sí`; fila `Total` y una por estrato |
| 03_Ventas_internet | `Hoja1` | `Grupos, Estrato, %` |
| 04_Financiamiento | `Hoja1` | `Grupos, Estrato, Sí` |
| 05_UE_informales | `Tabla` | `Denominación, %` con el total de la actividad |
| 06_Cuales_TICs | `Tablas` | Tipo de tecnología por estrato, con columna `Total de la actividad` |
| 07_Fuentes_financiamiento | `Tablas` | Fuente de financiamiento por estrato, con `Total de la actividad` |
| 08_Ingresos_Internet | `Tablas` | `Grupos, Estrato, %` de los ingresos |
| 09_Por_sexo | `Tablas` | `Actividad económica, Hombres, Mujeres` |
| 10_PO_Sexo_Estratos | `Final` | `Grupos, Estrato, Mujeres, Hombres` |
| 11_Discapacidad | `Final` | `Denominación, Grupos, Estrato, Si contrataron personal con discapacidad` |
| 12_Informales_por_sexo | `Final` | `Denominación, Estrato, % Mujeres, % Hombres, Tasa de informalidad` |

Todas las hojas se leerían por contenido —el texto de los encabezados y las filas `Total`
y de estrato—, nunca por posición fija, igual que en las otras etapas.

# Origen de cada indicador

Acuerdo con la tutora (28 sep 2026): cada cifra se rastrea hasta la base y cada decisión
se justifica por su sentido económico. Cadena: `datos/VariablesCE Requeridas_02NOV25.xlsx`
(una hoja por industria; fila 3 de encabezados; una fila "Total de la actividad" por rama,
clase o suma, seguida de los seis estratos) → `motores/generar_indicadores_SELECTOR.py`
(EQUIPO EXCEL) → los 12 Excel de `Indicadores_CE/` → el Word. El motor escribe los
porcentajes como FÓRMULAS en las hojas de cálculo (Calc, BaseCalc…) y como VALORES en
las hojas finales (TablasCon100, Hoja1, Tabla, Tablas, Final), que son las que leería el
Word. Revisado sobre el código y la base el 28 sep 2026.

| Ind. | Numerador (columna de la base) | Denominador | Pregunta económica |
|---|---|---|---|
| 01 | UE (D), personal ocupado (E) y producción bruta (F, millones de pesos) de cada estrato | El mismo total de la actividad | ¿La producción se concentra en pocos establecimientos grandes? |
| 02 | UE que usaron tecnología digital (T) | Total de UE (D) | Grado de adopción digital |
| 03 | UE que vendieron por internet (AG) | Total de UE (D; hoy igual a AE, el universo propio de la pregunta) | Acceso al comercio electrónico |
| 04 | UE que obtuvieron financiamiento (AL) | Total de UE (D) | Acceso al crédito |
| 05 | UE informales (H), solo estratos Hasta 2 y 3 a 5 | UE de esos dos estratos (D) | Informalidad de las micro de hasta 5 personas |
| 06 | UE por tipo de tecnología (V a AD) | UE que sí usaron tecnología (T) | Qué tecnologías usan las que sí adoptan; respuesta múltiple |
| 07 | UE por fuente (AM a AY) | UE que sí obtuvieron financiamiento (AL) | Con quién se financian; respuesta múltiple |
| 08 | Ingresos de las UE que vendieron por internet (AJ) | Ingresos totales (AH) | Peso económico de las unidades que ya venden en línea |
| 09 | Hombres (J) y mujeres (I) | Personal ocupado (E), fila Total | Composición por sexo del empleo |
| 10 | Hombres (J) y mujeres (I) por estrato | Personal ocupado (E) del estrato | En qué tamaños se concentra el empleo femenino |
| 11 | UE que contrataron personal con discapacidad (P) | UE del bloque de discapacidad (N; hoy igual a D) | Inclusión laboral |
| 12 | Personal informal: mujeres (L), hombres (M), total (K) | Personal informal (K), o personal por sexo (I, J) o total (E) según la tasa | Quién trabaja en la informalidad y con qué intensidad |

Estratos y tamaños: los seis estratos de la base son de personal ocupado por unidad
económica (Hasta 2, 3 a 5, 6 a 10, 11 a 50, 51 a 250, 251 y más) y el motor los agrupa en
micro (hasta 10), pequeñas (11 a 50), medianas (51 a 250) y grandes (251 y más). Son los
cortes de la manufactura; para comercio y servicios (Restaurantes, Lavanderías) la
estratificación oficial (DOF, 30 jun 2009) usa otros cortes y combina personal con
ventas. Hay que decirlo en la nota al pie o decidir otra agrupación (C-4).

Supuestos del motor que el texto debe respetar o que hay que decidir:
- Una celda vacía de la base se toma como 0. Casos hoy: Cerveza, columna AF (7 celdas) y
  Cemento, AY, estrato "De 251 y más".
- Las hojas finales redondean en Python y las de cálculo con ROUND de Excel: pueden
  diferir en 0.1 cuando la cifra termina en 5. El Word lee las finales.
- La fila Total de TablasCon100 lleva 100 escrito; los estratos redondeados pueden no
  sumar exactamente 100.
- El año del levantamiento no está en la base ni en el código (C-5).

# Diseño editorial

Se hereda del capítulo de MIP para que los dos documentos se vean como uno solo: carta
vertical, márgenes de 0.5 pulgadas, Arial 12, interlineado sencillo, párrafos justificados,
encabezados de 14 puntos en negrita, cada sección en su página, y las reglas de
composición que ya se aplicaron el 24 de septiembre de 2026 (título, gráfica y fuente
nunca se separan de página).

Las dos diferencias que trae el estudio publicado y que habría que decidir si se adoptan:
unidades entre paréntesis bajo el título, y la línea de fuente de los Censos.

# Textos

Las mismas reglas del prompt 03: frases condicionales según los datos, máximo tres cifras
por frase, un decimal, sin causalidad ni opiniones, nada inventado y las definiciones
fijas copiadas igual para todas las industrias. Nada de archivos de texto por industria.

# Advertencias que hay que tener presentes

- Hoy **solo seis industrias tienen indicadores de Censos**: Automotriz, Calzado, Cemento,
  Cerveza, Chocolate y TextilConfecc. Las otras seis (Juguete, Tequila, Mezcal,
  Lavanderías, Hule y Restaurantes) están en espera de la base corregida, por el pendiente
  9.13 de PLAN_EQUIPO.md.
- Por ese mismo pendiente, el indicador **02_Uso_de_TICs** quedó bajo sospecha para las
  seis industrias en espera, porque en su base las columnas "Sí" y "No" traen el mismo
  número. La sección 5 de este borrador no debería generarse para ellas hasta que llegue
  la base corregida.
- Observación menor del mismo pendiente: en la base vigente, hoja Cerveza, la columna
  "No realizaron ventas por internet" viene vacía en las siete filas.
- La base en espera trae más problemas, vistos el 28 sep 2026 y anotados en PLAN_EQUIPO.md
  (9.13): las columnas de ventas por internet Sí/No parecen invertidas (Lavanderías: 38 654
  de 38 859 unidades "sí vendieron"), los ingresos de las que no venden por internet son
  casi cero, y la producción bruta y los ingresos parecen venir en miles de pesos aunque
  el encabezado dice millones. Afectan a los indicadores 01, 03 y 08 de esas industrias.
- El estudio publicado tiene capítulos que **nuestros datos no cubren**: puestos de
  trabajo y remuneraciones salen del Sistema de Cuentas Nacionales, no de los Censos
  Económicos. No se proponen aquí y no se deben inventar.

# Decisiones tomadas (29 de septiembre de 2026)

Las tomó el dueño del repositorio (EQUIPO WORD) con la información de la responsable del
proyecto. Cambian lo que dice este borrador en tres puntos y dejan abiertos los demás.

| Pendiente | Decisión | Qué cambia en este documento |
|---|---|---|
| **C-1. ¿Hay maqueta?** | **Sí hay maqueta** del capítulo de Censos, pero todavía no está en el repositorio. | La maqueta manda sobre este borrador en estructura, orden, textos y aspecto, igual que `ModeloMaqueta_2.docx` mandó en el capítulo de MIP. Cuando llegue se guarda en `prompts/referencias/` y se revisa este prompt contra ella. Mientras no llegue, lo que aquí se dice de la estructura y el diseño es provisional; lo que se puede adelantar sin maqueta es la lectura de los 12 Excel. |
| **C-2. ¿Qué indicadores entran?** | **Entran los 12.** | Ninguno sale del capítulo. El orden y el reparto en secciones de este borrador quedan sujetos a la maqueta (C-1). |
| **C-3. ¿Documento aparte o un solo Word?** | **Un solo Word por industria**: el capítulo de Censos va en el mismo documento que el de cadenas de valor. | El programa es `reporte_mip.py`, no uno nuevo; la salida sigue siendo un archivo por industria en `resultados/Reportes_Word/`, y la pregunta de cómo se llamaría un segundo archivo desaparece. El orden entre capítulos lo fija la maqueta; en el estudio publicado, Censos va después de cadenas de valor. |

Siguen abiertos C-4 (tamaños o estratos), C-5 (año y línea de fuente), C-6 (contrato de
hojas con el EQUIPO EXCEL), C-7 (auditoría) y C-8 (informalidad). Varios los resolverá la
maqueta en cuanto llegue.

# Pendientes por decidir en equipo (24 de septiembre de 2026)

- **C-1. ¿Hay maqueta?** DECIDIDO el 29 sep 2026: sí hay, falta traerla (ver arriba). Pregunta original: con el MIP, la responsable entregó `ModeloMaqueta_2.docx` y de ahí
  salió todo. ¿Existe una maqueta equivalente para el capítulo de Censos, o se trabaja
  sobre las páginas 25 a 32 del estudio publicado?
- **C-2. Qué indicadores entran y en qué orden.** DECIDIDO el 29 sep 2026: entran los 12; el orden, según la maqueta. Pregunta original: este borrador propone los 12 repartidos
  en siete secciones. ¿Entran todos? ¿Sobra alguno? ¿Falta algo que el programa no calcula?
- **C-3. ¿Documento aparte o un solo Word?** DECIDIDO el 29 sep 2026: un solo Word. Pregunta original: en el estudio publicado, el capítulo de
  cadenas de valor va antes que el de Censos. Si se unen, este capítulo iría después del
  actual; si no, sería un segundo archivo por industria. Y en ese caso, cómo se llama.
- **C-4. Tamaños o estratos.** El estudio publicado usa cuatro tamaños (micro, pequeñas,
  medianas y grandes); nuestros Excel traen seis estratos agrupados en esos cuatro.
  ¿Se presentan los cuatro grupos, los seis estratos, o ambos?
- **C-5. Año y línea de fuente.** Confirmar con qué levantamiento de los Censos Económicos
  corresponden los datos y, por lo tanto, qué dice exactamente la línea de fuente.
- **C-6. Contrato con el EQUIPO EXCEL.** Las hojas de la tabla de anclajes hoy no son un
  compromiso. Si este capítulo se aprueba, hay que fijarlas en PLAN_EQUIPO.md como se hizo
  con las seis hojas del Excel MIP.
- **C-7. Auditoría.** Si el capítulo se aprueba, el prompt 04 necesita una sección
  equivalente a la 7.2 para comprobar que toda cifra del Word de Censos existe idéntica en
  su Excel.
- **C-8. Informalidad.** ¿Se presenta como lo que es (micro de hasta 5 personas) o se pide
  a la tutora una base con informalidad para todos los estratos? No se puede decir "de la
  industria" con los datos de hoy.

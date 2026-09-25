| **Etapa**       | Propuesta de una cuarta etapa: reporte Word de Censos Económicos        |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 0.1 BORRADOR, 24 de septiembre de 2026. Es una PROPUESTA del EQUIPO WORD para presentar a la tutora y a la responsable; nada de lo que aquí se describe está programado todavía |
| **Programa**    | No existe aún. Sería un programa nuevo (o una parte nueva de `reporte_mip.py`) que lee los 12 Excel de indicadores CE |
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
- **Salida**: un Word por industria en `resultados/Reportes_Word/`.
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
4. **Informalidad.** "El X% de las unidades económicas de la industria fueron informales"
   (indicador 05) y cómo se reparte el personal informal entre mujeres y hombres
   (indicador 12). Gráfica: barras apiladas por tamaño.
5. **Tecnología digital.** "El X% de las unidades económicas usaron algún tipo de
   tecnología digital" (indicador 02) y cuáles fueron las más usadas (indicador 06).
   Gráficas: apiladas sí/no por tamaño y tabla de tipos de tecnología.
6. **Ventas por internet.** "El X% de las unidades económicas realizaron ventas por
   internet" (indicador 03) y qué parte de los ingresos provino de ellas (indicador 08).
   Gráficas: apiladas sí/no por tamaño y columnas de la participación en los ingresos.
7. **Financiamiento.** "El X% de las unidades económicas obtuvieron financiamiento"
   (indicador 04) y de qué fuentes (indicador 07). Gráficas: apiladas sí/no por tamaño y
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
- El estudio publicado tiene capítulos que **nuestros datos no cubren**: puestos de
  trabajo y remuneraciones salen del Sistema de Cuentas Nacionales, no de los Censos
  Económicos. No se proponen aquí y no se deben inventar.

# Pendientes por decidir en equipo (24 de septiembre de 2026)

- **C-1. ¿Hay maqueta?** Con el MIP, la responsable entregó `ModeloMaqueta_2.docx` y de ahí
  salió todo. ¿Existe una maqueta equivalente para el capítulo de Censos, o se trabaja
  sobre las páginas 25 a 32 del estudio publicado?
- **C-2. Qué indicadores entran y en qué orden.** Este borrador propone los 12 repartidos
  en siete secciones. ¿Entran todos? ¿Sobra alguno? ¿Falta algo que el programa no calcula?
- **C-3. ¿Documento aparte o un solo Word?** En el estudio publicado, el capítulo de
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

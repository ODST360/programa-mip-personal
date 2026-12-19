# Validación de textos: maquetas de la tutora contra el Word (18 dic 2026)

Para Alejandro, que hereda el Word. Última actividad del EQUIPO WORD: comparar las maquetas del 9 dic
2026 (`prompts/referencias/maquetas_2026-12-09/`) con el Word que genera el programa, corregir en el
Word lo que era solo redacción y dejar anotado lo que necesita una decisión de la tutora o un cambio en
los Excel. Regla de la tutora (24 nov y 18 dic): los textos salen de la maqueta, no los redacta una IA.

## 1. Cómo se hizo y qué alcance tiene

- Corrida completa del 18 dic sobre `main` (ebefa49), en una copia con las cinco bases nuevas: 16 Word.
- Se compararon, oración por oración y título por título, las 10 maquetas contra su Word. Referencia
  para corregir: las cuatro revisadas del formato 26 (Calzado, Cemento, Farmacéutica y Textil y
  confección). Automotriz, Cerveza, Chocolate y Construcción son del formato 25 y redactan distinto por
  diseño. Hule y Juguete están sin revisar por la tutora y conservan cifras de la plantilla de Calzado.
- La comparación es por programa y empareja oraciones parecidas: **no** revisa gráficas, tablas de
  cifras ni paginación, y puede emparejar mal alguna oración. La revisión a ojo de cada Word contra su
  maqueta sigue pendiente (ver 9.68 del plan).
- En las cuatro maquetas revisadas del formato 26, cerca de la mitad de las oraciones ya salían
  idénticas (Calzado 204 de 396, Cemento 195 de 388, Farmacéutica 137 de 277, Textil 120 de 300).

## 2. Corregido en el Word (solo redacción; ninguna cifra cambia)

Rama `word-textos-maqueta-2026-12-18`. En cada caso la oración nueva es la de la maqueta revisada.

| Dónde | Antes | Ahora (maqueta) | Archivo |
|---|---|---|---|
| Fuentes de financiamiento, industria y unidades | «Las fuentes principales de financiamiento fueron Bancos y Cajas de ahorro popular.» | «La fuente principal de financiamiento fueron Bancos y Cajas de ahorro popular.» | `word/censos.py` |
| Tipo de tecnología, industria y unidades | «La tecnología más utilizada fue «Buscadores» con el 85.7 por ciento.» | «La tecnología más utilizada fueron los buscadores con el 85.7 por ciento.» | `word/censos.py` |
| Destino de la producción por unidad (p. 36) | «…el 82.5% de la producción se destinó a la demanda final y el 17.5% se vendió como insumo a otras actividades, es decir, fue a la demanda intermedia.» | «…el 82.5% de la producción se destinó a la demanda final y el resto se destinó como insumo a otras actividades, es decir, se envió a la demanda intermedia.» | `word/clases.py` |
| Destino por unidad sin demanda final (maqueta de Cemento, clase 327320) | la misma oración con 0.0% | «En la clase … la producción se destinó a la demanda intermedia por lo que no envió producción a la demanda final.» | `word/clases.py` |
| Demanda final por unidad (p. 37) | «…se distribuyó en 82.4% al consumo privado y de gobierno y 17.6% a las exportaciones.» | «…se distribuyó en el consumo privado y de gobierno en 82.4% y las exportaciones 17.6 por ciento.» | `word/clases.py` |

Notas de estas correcciones:

- **Tecnología.** Las maquetas solo traen el caso de los buscadores. Si la etapa 1 escribe otra
  tecnología, el Word conserva «fue «<nombre>»» (no hay oración de la maqueta que copiar): ver T-3.
- **Demanda final.** Se conserva «y de gobierno» porque el Excel junta los dos consumos (pregunta D-3).
- **Destino por unidad.** La maqueta alterna «se destinó como insumo a otras actividades, es decir,»
  (6 veces) y «se constituyó como insumo de otras actividades; es decir,» (3 veces); se tomó la primera.
- Comprobación: texto de los 16 Word antes y después. Cambian solo esas cuatro oraciones (177
  párrafos en total) y ninguna otra; 651 pruebas en verde (7 nuevas, `pruebas/test_word_textos_maqueta.py`).

## 3. Pendiente: lo decide la tutora

El Word no se cambió en estos puntos porque la maqueta y los datos no dicen lo mismo, o porque dos
maquetas de la tutora se contradicen. Preguntas para ella:

| # | Qué | Maqueta | Word hoy | Por qué no se copió |
|---|---|---|---|---|
| T-1 | **Construcción: destino de la producción** | 99.3% (236), 94.0% (237) y 5.5% (238) a la demanda final | 0.3%, 40.1% y 0.0% | Las dos cifras están en la hoja Demandas: la maqueta usa el bloque con inversión (FBKF) y el Word el bloque A, sin inversión (regla del 23 oct, tomada de Calzado). En Construcción casi toda la demanda final es inversión, así que el Word deja una lectura engañosa. Decidir qué bloque va cuando la inversión pesa (rasgo, no nombre de industria). Si cambia, toca también a la etapa 1 |
| T-2 | Ingresos por ventas por internet (oración, encabezado y título de la gráfica) | «la participación de las ventas por Internet en el total de los ingresos fue de 38.9 por ciento»; «Participación de las ventas por Internet en el total de los ingresos de las unidades económicas de …» | «las unidades económicas que realizaron ventas por internet concentraron el 38.9% de los ingresos totales» | La cifra es la misma, pero mide los ingresos de las unidades que venden por internet, no las ventas por internet (advertencia 1 del prompt 05; `documentos/Evidencia_C7a_ventas_internet_2026-11-24.md`). Si la tutora confirma su redacción, se copia tal cual |
| T-3 | Tecnología más utilizada cuando no son los buscadores | no hay ejemplo | «fue «<nombre>»» | Falta la oración de la tutora para las otras ocho tecnologías |
| T-4 | Discapacidad por tamaño | «se incrementa la proporción de personal con discapacidad contratado» | «…la proporción de establecimientos que contrataron personal con discapacidad» | El indicador 11 mide establecimientos, no personal. Si confirma su redacción, se copia |
| T-5 | Uso de tecnología por tamaño | «En … se observa que conforme aumenta el tamaño de las unidades económicas **grandes** se incrementa el uso de tecnologías digitales» (Calzado y Cemento) | «En …, conforme aumenta el tamaño de las unidades económicas se incrementa el uso de tecnologías digitales» | «grandes» parece un error de la maqueta; con su respuesta se agrega «se observa que» |
| T-6 | Sección de la matriz de la industria: introducción, títulos y fórmula del valor agregado | «La Matriz de Insumo-Producto (MIP) ofrece información…», «Principales proveedores de insumos», «Destino de la producción (demandas intermedia y final)», «Demandas intermedia y final de …», «Principales clientes de …», «Este monto se destina a remuneraciones, ganancias…» | Textos de la maqueta de la matriz del 24 nov («Proveedores estratégicos», «Demanda final e intermedia de …», fórmula en recuadro) | Dos maquetas de la tutora redactan distinto esta sección. El Word sigue la del 24 nov por su decisión del 3 nov; preguntar si ahora manda la del 9 dic |
| T-7 | Origen de los insumos: «…importados, situación favorable por el impacto positivo en los empleos y las remuneraciones, así como en la cadena de suministro de bienes y servicios en la economía nacional» | Va en unas unidades y en otras no | Sin esa frase | Falta la regla: ¿cuándo aplica (insumos nacionales mayoritarios)? |
| T-8 | Proveedor y cliente principal por unidad | «…fue la Fabricación de cemento y productos a base de cemento en plantas integradas con 51.6% del total»; el cliente va sin porcentaje | «…fue Fabricación de cemento y productos a base de cemento en plantas integradas (327310), con 51.6% del total»; el cliente con su porcentaje | El artículo («el Curtido», «la Fabricación», «los Trabajos») depende del nombre de la actividad y el programa no lo conoce. Decidir si va el código y si el cliente lleva porcentaje |
| T-9 | Estados | Siempre «seis entidades federativas» | Las entidades de 1 % o más y «Resto» | Decisión de la tutora del 16 dic (P7 y P10): sin acción. Las maquetas quedaron con la regla anterior |
| T-10 | Unidades económicas en el tiempo (pp. 44 a 46) | Hasta 2025, con el DENUE | Hasta 2023, con los Censos | Por confirmar con ella (sección J, punto 7) |
| T-11 | Títulos del INPP | «…y de dos clases de la Industria del calzado», «…de las tres clases que conforman la Industria del cemento» | «…y de las clases de la industria …» | Las maquetas no coinciden entre sí |
| T-12 | Puestos de trabajo | Calzado: «lo que representó la variación de…»; Cemento: «una variación de…»; Farmacéutica: «un aumento de…» | La de Calzado | Las maquetas no coinciden entre sí |

## 4. Pendiente: EQUIPO EXCEL (etapa 1 o catálogo)

| # | Qué | Evidencia |
|---|---|---|
| E-1 | Cifras que la maqueta revisada y el Excel dan distintas para el mismo dato. En tres el Excel de la matriz confirma al Word y la maqueta trae un dato que quedó de otra unidad: Calzado 316211, demanda final (maqueta 25.6%, Excel 89.2%); Cemento 327399, insumos nacionales (62.1% contra 66.7%); Textil 313, demanda final (60.1% contra 39.5%). En dos falta revisar la base de Censos: Cemento 327310, buscadores (88.9% contra 97.6%); Farmacéutica, mujeres en esquema informal (75.7% contra 48.9%) | Hoja «Hallazgos» del reporte de validación |
| E-2 | Nombre del genérico del INPC con su artículo. La maqueta de Farmacéutica dice «los precios de los medicamentos»; el Word, «los precios del medicamentos», porque la oración antepone «del» al nombre del catálogo. También «del neumáticos» (Hule) y «del juguetes y juegos de mesa» (Juguete). Propuesta: que el catálogo traiga el nombre con su artículo («los medicamentos») | `motores/catalogo_industrias.py`, campo `inpc` |
| E-3 | Base de Censos del 10 nov: ventas por internet de Hule, Lavanderías y Restaurantes, y cifras en miles | Revisión a ciegas del 18 dic |
| E-4 | Maquetas de Hule y Juguete: no sirven para validar cifras hasta que la tutora las revise | 25 diferencias de cifras vienen de ahí |

## 5. Errores de escritura de las maquetas que el Word no copia

El Word escribe la forma correcta. Para avisar a la tutora:

| Maqueta | Dice | Debe decir |
|---|---|---|
| Las cuatro revisadas | «…son **aquellos** que tienen hasta 5 personas ocupadas» | «aquellas» (las unidades económicas) |
| Calzado y Cemento | «Fuentes de financiamiento **la clase** …», «Personal ocupado **clase** … según estado», «la participación de las mujeres en el personal ocupado **la clase** …» | falta «de» |
| Calzado y Farmacéutica | «respecto al mismo mes **de año** anterior» | «del año anterior» |
| Calzado, Cemento y Farmacéutica | «en las **Industria** manufactureras»; título con la palabra «FIJO» | «Industrias manufactureras»; «FIJO» es una nota interna |
| Calzado y Cemento | «(SCIAN.» sin cerrar el paréntesis; «(Porcentajes respecto al total de cada estrato» sin cerrar | paréntesis de cierre |
| Las de formato 26 | «Año base julio **2019**» | El INPC tiene base segunda quincena de julio de 2018 |
| Calzado | «51.6% fueron de origen nacional y **48.6%** importados» | suma 100.2; el Excel dice 48.4% |
| Calzado | «Para referirse a esta actividad se utilizarán indistintamente los términos … se emplearán de manera indistinta, considerándose equivalentes» | la oración quedó con dos verbos; Cemento trae la forma limpia («…se emplearán de manera indistinta como sinónimos») |
| Farmacéutica | «se divide en tres subsectores de actividad económica» | son dos clases |
| Cemento | «el 97.4% de la producción se destinó a la demanda intermedia y el resto se constituyó como insumo de otras actividades; es decir, 2.6% se envió a la demanda final» | la oración mezcla intermedia y final |
| Farmacéutica | «posicionándose en el lugar 17 entre las 86 que conforman las industrias manufactureras» | falta «ramas» |

## 6. Dónde está el detalle

- Reporte celda por celda (cada oración de la maqueta junto a la del Word, por industria y por tema):
  `Validacion_maqueta_vs_Word_2026-12-18.xlsx`, entregado a Alejandro fuera del repositorio (los `.xlsx`
  no se versionan). Hojas: Hallazgos, Resumen, Por tema y Diferencias.
- Para repetir la comparación después de una corrida: los dos programas que la hicieron
  (`comparar_maquetas.py` y `clasificar.py`) van con ese reporte; solo leen.

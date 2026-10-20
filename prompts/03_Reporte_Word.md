| **Etapa**       | 3 de 3: reporte Word                                                   |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 2.0 unificada, 8 de septiembre de 2026 (formato del prompt optimizado de la tutora, 1 sep 2026; contenido según la maqueta `prompts/referencias/ModeloMaqueta_2.docx`; sustituye al Prompt_Reporte_Graficas_MIP_Estilo_Automotriz.docx; 2.1, 15 de septiembre de 2026: mapa de encadenamientos generado por el Word; 2.2, 24 de septiembre de 2026, petición de la responsable: encuadre del documento, columna derecha del mapa en dos bloques, oración de proveedores con el número de actividades, oración de origen centrada en los bienes y sin la nota del agregado; 2.3, 28 de septiembre de 2026, acuerdo con la tutora: sección "Origen de cada cifra del Word" con la trazabilidad y la lectura económica de cada dato; 2.4, 1 de octubre de 2026, tarea W2: el Word ya no calcula nada, lee los campos de la sección 5.4 de PLAN_EQUIPO.md; 2.5, 5 de octubre de 2026, tarea W6 parcial: el nombre de la industria en la prosa es el "Nombre editorial" que la etapa 1 escribe en Validacion desde el catálogo de industrias, E8) |
| **Programa**    | `reporte_mip.py`                                                        |
| **Responsable** | EQUIPO WORD (PLAN_EQUIPO.md, sección 3)                                |

# Propósito

Generar, por industria, el capítulo "Encadenamientos productivos y generación de valor" con la estructura de la maqueta de la responsable: texto de análisis, una gráfica por sección, fuente y notas al pie. El Word interpreta y presenta los resultados de la etapa 1; no recalcula, normaliza ni modifica la metodología MIP. Todo el texto es adaptativo: se arma con los datos del Excel, sin archivos de texto por industria.

# Entrada y salida

- Entrada: `MIP_[Industria]_Resultados.xlsx` con InsTot, Origen, Demandas, Clientes, VAB y Validacion. Opcionales, mientras la etapa 2 los prepara: la hoja `Comparativos` y la carpeta `graficas/` con PNG (02_Graficas_Excel.md).
- Salida: `[industria]_MIP2018_Reporte_graficas_estilo_Automotriz.docx` en `resultados/Reportes_Word/` (el nombre se conserva por compatibilidad con la auditoría; ver pendiente P-9).
- Nunca entregar texto sin gráficas ni pedir modelos adicionales.

# Estructura del reporte (una sección por página, en este orden)

1. **Encadenamientos productivos y generación de valor.** Dos párrafos de introducción; título "Mapa de encadenamientos de la industria"; el mapa, esquema de tres columnas que dibuja el Word (ver "Mapa de encadenamientos" más abajo); fuente; nota al pie sobre la MIP. Si falta InsTot o Clientes, en lugar del mapa va un marcador [PENDIENTE] resaltado.
2. **Proveedores estratégicos.** Párrafo fijo + "El X% del total de insumos requeridos para su producción proviene de las siguientes cuatro actividades: <cuatro primeros proveedores>". X% se LEE de la fila "Principales proveedores" que la etapa 1 escribe en InsTot bajo "Resto de las actividades" (decisión del equipo, 28 sep 2026: el Word no calcula). Si la fila no está, la oración va sin cifra ("Los insumos requeridos para su producción provienen principalmente de las siguientes cuatro actividades: …"), la página lleva [PENDIENTE] y la consola lo avisa. El número va en letra y es el de proveedores listados ("de las siguientes tres actividades" si InsTot trae tres; "de la siguiente actividad" si trae uno), para que la oración se entienda sola. Sin nota sobre el agregado de industria (retirada el 24 sep 2026). Gráfica: tabla de proveedores (InsTot, último bloque).
3. **Integración nacional e importada de insumos.** "el X% fueron de origen nacional y el Y% importados." + una oración con los tres proveedores que la etapa 1 marca con "Sí" en la columna "Destacado" de Origen, en el orden de la tabla (tarea W2, 1 oct 2026: el Word ya no los elige ni los ordena). La regla de selección es de la etapa 1 (prompt 01, Origen; pedido de la responsable del 24 sep 2026: que hable de los insumos y la maquinaria, no del suministro de personal): entre los diez principales, primero los bienes (sectores SCIAN 11, 21, 22 y 31-33), de mayor a menor contenido nacional; los servicios solo completan la terna si hay menos de tres bienes; los servicios de empleo (SCIAN 5613) nunca, ni las filas n.d. Si falta la columna, la oración va sin terna, la página lleva [PENDIENTE] y la consola lo avisa. Si los tres traen Nacional = 100.0 tal como vienen del Excel: "Destacan por ser 100% insumos nacionales: <a (Clase x), b y c>"; si no: "Entre los bienes utilizados como insumos, los de mayor contenido nacional fueron: <a (Clase x, 99.5%), b y c>" ("Entre sus insumos, …" cuando la terna incluye un servicio). La tabla y la gráfica no cambian. Gráfica: tabla de origen (Origen, último bloque).
4. **Comparativo de insumos: nacionales e importados.** Oración comparativa ("mayor a la que generaron …, igual a la de … y menor a la de …") redactada con lo que dice la columna "Comparación con la industria" de Comparativos A: el Word no compara cifras. Si falta la columna, la oración se omite y la página lleva [PENDIENTE]. Gráfica: barras apiladas de los cinco conceptos.
5. **Generación de valor agregado.** Dos párrafos fijos, las dos fórmulas centradas en negrita dentro de un recuadro sombreado que ocupa todo el ancho de texto, de margen a margen (callout lavanda, el mismo del mapa; primero la del valor de la producción, luego la del valor agregado), "los insumos representaron el X% del valor de la producción y el valor agregado bruto el Y%" + oración comparativa leída de la columna "Comparación con la industria" de Comparativos B (igual que la sección 4). Gráfica: tabla de dos celdas, "Insumos totales" y "Valor agregado", columnas de los cinco conceptos. Nota al pie sobre el VAB.
6. **Encadenamientos hacia adelante: destino de la producción.** "el X% se destina al consumo final … el Y% … demanda intermedia. En este último caso, su producción se utiliza en actividades como <dos primeros clientes>". Gráfica: pastel DI / DF (bloque B de Demandas). Nota al pie sobre la demanda intermedia.
7. **Componentes de la demanda final.** "la demanda final fue de X% y se distribuyó en Y% a las exportaciones y Z% al consumo privado y de gobierno"; si un componente vale 0.0 tal como viene del Excel, "correspondió en su totalidad a …". Definición general del consumo privado y las exportaciones. Gráfica: pastel Consumo privado / Exportaciones (bloque D). Nota al pie sobre la demanda final.
8. **Clientes estratégicos de la demanda intermedia.** "destinando el X% … corresponde principalmente a <tres primeros clientes con su %>". Gráfica: tabla de clientes (Clientes, último bloque).

Cada gráfica lleva: título centrado en negrita (con 8 pt de separación antes de la imagen cuando no lleva línea de unidades, como el mapa), línea de unidades ("Porcentaje", "Porcentaje respecto a la producción total", etc.), la imagen, y la fuente exacta: **"Fuente: INEGI. Elaborado con base en la Matriz de Insumo-Producto, 2018."**

# Reglas de lectura

- Consumir los porcentajes existentes. No volver a aplicar comercio ni reconstruir Demandas o VAB.
- El Word no hace NINGÚN cálculo (contrato confirmado el 28 sep 2026): ni sumas, ni restos, ni rankings, ni comparaciones entre celdas. Lo que necesite lo escribe la etapa 1 (PLAN_EQUIPO.md, 5.4) y el Word solo lo lee, lo muestra con un decimal y elige la redacción. Mientras un campo de la 5.4 no exista, se omite esa cifra o comparación y se marca [PENDIENTE]; nunca se sustituye con un cálculo propio. Desde la tarea W2 (1 oct 2026) el mapa y las secciones 3, 4 y 5 leen esos campos; solo quedan dos reglas de redacción, listadas abajo en "Cifras que el Word deriva".
- Usar el ÚLTIMO bloque de cada hoja (agregado de industria o unidad única), el mismo que grafican las Chartsheets. Ver pendiente P-7.
- Demandas: bloque B para DI/DF, bloque D para Consumo/Exportaciones. Mantener los nombres de bloques.
- VAB: VBP = Insumos + VAB; VBP = 100.0 es referencia, no barra. No sustituir VBP por P.1.
- Origen debe cerrar en 100.0 con tolerancia 0.1. Si no cierra, no normalizar en silencio: advertir en consola y marcar la fila como n.d. con nota.
- Clientes puede traer menos de 10 filas por el corte de 0.1. Respetar exactamente las filas del Excel.
- Comparativos: cinco conceptos (cuatro agregados + la industria), filas que sumen 100, sin celdas vacías; cualquier desviación se advierte en consola y la fila afectada no se compara.
- Nombre de la industria en la prosa (W6, 5 oct 2026; decisión del 3 oct, 9.8 del plan): el texto de la fila "Nombre editorial" de la hoja Validacion (sección 1, columna B), que la etapa 1 escribe desde `motores/catalogo_industrias.py` (contrato 5.5 de PLAN_EQUIPO.md). Ya trae artículo y preposición ("la industria de la cerveza", "los servicios de mensajería y paquetería"); el Word lo usa tal cual en el título, el mapa, la prosa y los títulos de gráfica, y no mantiene una segunda tabla de nombres. Respaldo, solo si esa fila falta o está vacía (industria fuera del catálogo): el nombre adaptativo anterior, avisado en consola: una unidad SCIAN → "la industria de <actividad>"; agregado → "la industria <Nombre>" tomado de la fila Industria de Validacion (o del nombre del archivo), limpiado: sin número de orden al inicio ("4Lavanderías" → "Lavanderías"), guiones bajos como espacios ("textil_y_confeccion" → "Textil y confeccion") y mayúsculas pegadas separadas ("TextilConfecc" → "Textil Confecc"). Solo se limpia, nunca se agregan acentos ni se cambian palabras. El nombre del archivo Word tampoco lleva el número de orden.

# Gráficas: de dónde salen

- Si existe `graficas/<nombre>.png` junto al Excel (tabla de 02_Graficas_Excel.md), se inserta tal cual. El aspecto de las gráficas es del EQUIPO EXCEL.
- Antes de insertar nada se comprueba que esa carpeta `graficas/` sea de UNA sola industria, es decir, que junto al Excel no haya otro `MIP_*_Resultados.xlsx`. Si la comparten varios, sus PNG son los de la última industria generada (los nombres son fijos y se sobrescriben): en ese caso NO se insertan, se usan los dibujos propios con los datos de esta industria, se anota bajo la fuente y se explica en consola cómo rehacer el paso 1. Una imagen de otra industria sería una cifra falsa, que es lo que prohíbe el control de calidad (24 sep 2026).
- Si falta un PNG, la página lleva en su lugar un marcador "[PENDIENTE: falta graficas/<nombre>.png junto al Excel MIP]" resaltado en amarillo y sin línea de fuente, y la consola lo lista. Desde el 27 sep 2026 el Word ya no dibuja versiones provisionales (se retiraron cuando la etapa 2 entregó los ocho PNG). Ninguna imagen se inventa: sin PNG no hay gráfica.
- Si falta la hoja Comparativos, las secciones 4 y 5 conservan su texto y llevan un marcador "[PENDIENTE: …]" resaltado en amarillo en lugar de la gráfica. Ver pendiente P-6.
- El mapa de encadenamientos es la excepción: no viene de `graficas/`, lo dibuja siempre el Word (sección siguiente).

# Mapa de encadenamientos (sección 1)

Decisión de la tutora (15 sep 2026): el Word contiene el mapa. Es un esquema de tres columnas, como el de la maqueta, armado únicamente con cifras que ya están en el Excel MIP y que aparecen en otras páginas del mismo Word. Cada bloque CIERRA EN 100 sobre su propia base (dueño del repo, 25 sep 2026): antes el mapa listaba el Top 10 y se callaba el resto, así que el lector veía diez cifras que sumaban entre 62 y 88 según la industria y no sabía qué faltaba.

- **Proveedores** (columna izquierda): las SEIS primeras filas de la tabla de la sección 2 (InsTot, último bloque) MÁS la fila "Resto de las actividades", que va en gris, con la cifra "Mapa: resto desde el séptimo" de InsTot (100 menos los seis primeros, la escribe la etapa 1), y una línea de cierre "Total" con la fila "Mapa: total" de InsTot. Así el bloque sigue cerrando en 100 y la tabla completa de diez queda en la sección 2. Base rotulada bajo el encabezado: "De cada 100 pesos de insumos".
- **Clientes** (columna derecha, bloque 1): igual, con las seis primeras filas de Clientes (último bloque) y las filas "Mapa: resto desde el séptimo" y "Mapa: total" de Clientes como "Resto de las actividades" y línea "Total". Base: "De cada 100 pesos de ventas intermedias"; en el encabezado sigue la referencia "Demanda intermedia: X% de la producción".
- **Demanda final** (columna derecha, bloque 2): los dos componentes del bloque D de Demandas y su línea "Total", que es la columna "Total" de ese bloque. Base: "De cada 100 pesos de demanda final"; en el encabezado, "Y% de la producción". Va separado y con su propio color (rosa) para que no se lea como una sola lista con los clientes (responsable, 24 sep 2026).
- La línea "Total" muestra la suma de las filas dibujadas, no un 100 fijo, tal como la escribe la etapa 1 (PLAN_EQUIPO.md 5.4): si por lo que fuera un bloque no cerrara, se vería ahí. El Word no la suma.
- **Actividad principal** (centro): el nombre de la industria usado en la prosa, la lista de sus unidades SCIAN y un único par de cifras, "Valor de la producción: insumos X% y valor agregado Y%" (VAB, bloque de porcentajes). El origen nacional e importado y el destino de la producción salieron del mapa: tienen su propia página y aquí solo añadían bases distintas.
- **Nota al pie del mapa**, dentro de la imagen: "Cada bloque suma 100% sobre su propia base: los porcentajes de un bloque no se comparan con los de otro."
- **Imagen para impresión**: se exporta al ancho de texto del documento (7.5" = 19.05 cm) a 300 ppp y sin margen blanco alrededor, de modo que el contenido llega a los bordes. Alto según el contenido, hasta 5.2". El ancho se reparte con las columnas de proveedores y clientes anchas, la central angosta y las flechas pegadas a las columnas.
- **Tamaños de letra**, pensados para el tamaño impreso (la figura se dibuja en pulgadas reales y se inserta 1:1, así que el punto dibujado es el punto impreso): encabezados de columna 12 pt, nombres de actividades y cifras 10 pt, subtítulos de bloque 9 pt y nota al pie 8 pt. Un encabezado que no quepa en su columna baja de tamaño lo justo. Si un nombre no cabe ni con la letra mínima, se recorta con puntos suspensivos y el nombre completo queda en las tablas de las secciones 2 y 8.
- Arial y paleta morada de las Chartsheets; flechas proveedores → actividad → clientes. Los tres totales llevan el mismo estilo y contraste.
- **Columna central**: el contenido (nombre de la industria, unidades SCIAN y el par insumos / valor agregado) va centrado verticalmente, con las unidades SCIAN juntas y sin repartir el hueco sobrante.
- Si falta alguna de esas filas o la columna Total, el mapa se dibuja sin esa fila o sin esa línea (nunca con una suma propia), la sección 1 lleva [PENDIENTE] y la consola lo avisa.
- Lo que en el mapa de la maqueta era cualitativo (ilustración de la fábrica, íconos por actividad, descripción de la actividad) no se genera: no sale del Excel.

# Origen de cada cifra del Word

Acuerdo con la tutora (28 sep 2026): toda cifra debe poder rastrearse hasta la base del INEGI, y cada decisión de presentación debe justificarse por lo que significa económicamente. Cadena completa: `datos/MIP18Completa.xlsx` (INEGI, Matriz de Insumo-Producto 2018, producto por producto, millones de pesos a precios básicos) → etapa 1 (`ejecutar.py` y `motores/`, contrato en el prompt 01) → `MIP_<industria>_Resultados.xlsx` → este programa, que solo lee. Todas las hojas se leen en su ÚLTIMO bloque: el agregado de industria, o la unidad única. La misma tabla, en forma de comentarios, está en `reporte_mip.py` (cabecera y un comentario por sección), y la consola imprime el archivo y las hojas leídas.

| Sección | Cifra o lista del Word | Hoja del Excel MIP → celdas | De dónde la saca la etapa 1 | Lectura económica |
|---|---|---|---|---|
| 1 Mapa | Proveedores (6 + Resto + Total) | InsTot: col B concepto, col C %; Resto y Total = filas "Mapa: resto desde el séptimo" y "Mapa: total" | Matriz Total, columna de la industria; base = insumos totales (UETONI) menos comercio 43/46 | De quién compra la industria (encadenamiento hacia atrás) |
| 1 Mapa | Clientes (6 + Resto + Total) y "Demanda intermedia: X%" | Clientes: col A, col B; Resto y Total = filas "Mapa: …" de Clientes; X% = Demandas bloque B, "Demanda intermedia" | Matriz Doméstica, fila de la industria, columnas de demanda intermedia, sin comercio | A quién le vende como insumo (encadenamiento hacia adelante) |
| 1 Mapa | Consumo privado y de gobierno, Exportaciones y Total, "Y% de la producción" | Demandas bloque D (Total = su columna "Total"); Y% = bloque B, "Demanda final" | Matriz Doméstica, CP + CG y P.6 | Destino final de lo que produce |
| 1 Mapa | Insumos X% y Valor agregado Y% | VAB bloque "B. Porcentajes", última columna | Matriz Total: UETONI y B.1bV; VBP = Insumos + VAB | Cuánto de cada peso producido es valor nuevo |
| 2 | "El X%" y las cuatro actividades | InsTot: X% = fila "Principales proveedores" bajo "Resto", col C; actividades = col B de las cuatro primeras filas | Etapa 1: suma de los cuatro primeros proveedores (PLAN_EQUIPO.md 5.1) | Concentración de proveedores: cuánto depende de pocas actividades |
| 3 | "X% nacional / Y% importados" | Origen, fila "Total ajustado (sin comercio)", col D y col E | Matrices Doméstica (UON) e Importada (UOIET) sobre el total de la matriz Total, sin comercio | Integración nacional de la cadena: cuánto de lo que compra se produce en México |
| 3 | Tres proveedores destacados | Origen: filas con "Sí" en la columna "Destacado" (col F); col A, col B, col D | Mismo cálculo, por proveedor; la terna la elige la etapa 1 (prompt 01, Origen) | Qué insumos físicos (bienes) ya se abastecen en el país |
| 4 | "mayor / igual / menor que …" | Comparativos A, col D "Comparación con la industria" (sobre la col B "Insumos nacionales") | `motores/comparativos.py`: la industria sin comercio; los cuatro agregados, de las hojas de nivel Sector | Si la industria está más o menos integrada que la economía, las manufacturas, los servicios y el comercio |
| 5 | "insumos X% / valor agregado Y%" | VAB bloque B (NO Comparativos) | Matriz Total: UETONI y B.1bV | Capacidad de generar valor frente a lo que paga a proveedores |
| 5 | "mayor / igual / menor que …" | Comparativos B, col D "Comparación con la industria" (sobre la col C "Valor agregado bruto") | Hojas de nivel Sector, valores originales | Si genera más o menos valor por peso producido que los agregados |
| 6 | "X% consumo final / Y% demanda intermedia" y dos clientes | Demandas bloque B (base UPPB, la producción); Clientes col A | Matriz Doméstica, fila de la industria | Si produce sobre todo bienes finales o insumos para otros |
| 7 | "demanda final X%" | La misma cifra de la sección 6 (bloque B) | Igual | — |
| 7 | "Y% exportaciones / Z% consumo privado y de gobierno" | Demandas bloque D (base CP + CG + P.6); bloque C si falta el D | Matriz Doméstica: P.6 y CP + CG | Orientación al mercado interno o al exterior |
| 8 | "el X%" y tres clientes con su % | Demandas bloque B "Demanda intermedia"; Clientes col A y col B | Igual que el mapa | Qué actividades dependen de esta industria como proveedora |
| Todas | Nombre de la industria en la prosa | Validacion, fila "Nombre editorial" (col B); respaldo: InsTot, título del último bloque (col A) o Validacion, fila "Industria" | `motores/catalogo_industrias.py` (E8), cuya clave sale de Parametros_Industrias.xlsx o de las hojas del Excel CE | Nombre fijo por industria, aprobado por tabla (9.8) |

**Cifras que el Word deriva** (no existen tal cual en una celda; cada una está señalada con un comentario en el código):
- Sección 2, "El X%": YA NO. Desde el 28 sep 2026 el equipo decidió que el Word no calcula y esta cifra la escribe la etapa 1 (PLAN_EQUIPO.md, 9.15 b).
- Mapa (Resto y Total), terna de la sección 3 y comparaciones de las secciones 4 y 5: YA NO. Desde la tarea W2 (1 oct 2026) se leen de los campos de PLAN_EQUIPO.md 5.4 que escribe la etapa 1 (9.24).
- Quedan dos reglas de redacción, que no producen cifras (PLAN_EQUIPO.md 5.4): "100%" cuando los tres destacados traen Nacional = 100.0 tal como vienen del Excel (sección 3) y "en su totalidad" cuando un componente del bloque D vale 0.0 (sección 7). Antes eran umbrales (99.95 y 0.05); ahora se compara con el valor escrito en la celda.

**Consumo privado y de gobierno** (decisión del 3 oct 2026, revisión del programa de la tutora, punto 7; sustituye a la del 28 sep): la cifra es CP + CG y el Word la llama "consumo privado y de gobierno" en la sección 7 y en el mapa; la definición de la sección 7 dice "el gasto en bienes y servicios de consumo final que realizan las familias y el gobierno". El Word acepta como encabezado del bloque D "Consumo privado y de gobierno" (el nuevo, tarea E10) y "Consumo Privado" (el anterior). En la sección 7, "esta se distribuyó en X% … y Y% …" se refiere a la demanda final: X e Y son porcentajes de la demanda final (bloque D), no de la producción; el bloque D deja fuera FBKF y VarExist.

**Textos que hay que revisar con la responsable por su contenido económico** (PLAN_EQUIPO.md, 9.23; no se cambian sin su visto bueno porque vienen de la maqueta):
- La sección 6 dice que la demanda final se destina "al consumo final, es decir, directamente al consumidor", cuando también incluye exportaciones, inversión (FBKF) y variación de existencias.
- La definición de la sección 7 no es copia íntegra de la maqueta: se quitó lo específico de cerveza y se añadió la definición de exportaciones.

# Diseño editorial

- Carta vertical, márgenes de 0.5 pulgadas, fondo blanco, Arial 12 en todo el documento. Sin portada ni encabezado de página.
- Encabezados de sección 14 pt negrita; párrafos justificados; títulos de gráfica 12 pt negrita centrados; fuente 10 pt centrada; notas al pie 10 pt.
- Interlineado sencillo y 8 pt después de cada párrafo, como la maqueta (con el 1.15 y 10 pt de la plantilla de python-docx la primera página se pasaba en algunas industrias y Word dejaba una hoja casi vacía). Idioma español (México) en el estilo Normal, para que Word no subraye el texto, y propiedades del archivo: título con la industria y autor "Programa MIP".
- Cada sección empieza en página nueva por la propiedad "salto de página anterior" de su primer párrafo, no por un carácter de salto al final de la sección anterior. Encabezados, títulos de gráfica, línea de unidades e imagen llevan "conservar con el siguiente": título, imagen y fuente nunca quedan en páginas distintas. Control de líneas viudas y huérfanas.
- Anchos de imagen: tablas 7.0", pasteles 5.0", comparativo 5.5", columnas del VBP 3.4" cada una, mapa 7.5" (el ancho de texto, ver "Imagen para impresión").

# Texto interpretativo

- Frases condicionales según los datos. No afirmar que un componente es principal sin comprobarlo (por ejemplo, si DI > DF la oración se invierte).
- Máximo tres cifras por frase, un decimal, sin el sufijo `.0` en códigos SCIAN.
- Sin causalidad, opiniones ni datos externos. Si falta un dato, se omite la oración o se marca; nunca se inventa.
- Los textos fijos de la maqueta (definiciones de MIP, valor agregado, demanda intermedia y demanda final) se copian idénticos para todas las industrias.
- Conjunción "e" ante palabras que empiezan con i/hi.

# Control de calidad

- Abrir el Word y revisar todas las páginas al 100 %: gráficas completas, textos y etiquetas sin recortes, sin superposiciones, coherencia entre narrativa y datos, fuente bajo cada gráfica, cada sección en su página.
- Toda cifra del Word debe existir idéntica en el Excel MIP (tolerancia 0.1). Una cifra que no esté en el Excel es falla crítica.
- Los únicos marcadores admitidos son los transitorios del contrato ([PENDIENTE] por hoja o PNG faltante, o por la fila "Principales proveedores" de InsTot mientras la etapa 1 no la escriba), siempre resaltados para que no pasen a la entrega final sin resolverse.
- Las cifras del mapa de encadenamientos son las mismas filas y porcentajes de las secciones 2, 3, 5, 6, 7 y 8, incluidos los porcentajes de la producción que rotulan los encabezados CLIENTES y DEMANDA FINAL (los de la sección 6); se comprueban contra el Excel igual que ellas.
- Al final el programa imprime: actividad, secciones incluidas, archivo, nombre usado en la prosa, PNG faltantes y páginas pendientes, más las advertencias de validación.

# Pendientes por decidir en equipo (8 sep 2026)

- **P-6. Marcadores transitorios.** La tutora prohíbe placeholders. Las notas de "gráfica provisional" desaparecieron el 27 sep 2026 con el respaldo provisional. Los [PENDIENTE] solo pueden aparecer si falta la hoja Comparativos o un PNG de graficas/: confirmar que no queda ninguno antes de cualquier entrega a la responsable.
- **P-7. Una subsección por unidad SCIAN.** La tutora pide subsección por unidad más síntesis agregada. El programa y la maqueta trabajan solo con el agregado. Decidir con la responsable (relacionado con P-3).
- **P-8. Nombres de industria.** RESUELTO el 5 oct 2026 (W6 parcial): el Word lee el nombre editorial que la etapa 1 escribe en Validacion desde el catálogo de industrias (E8). Queda para la responsable aprobar los 15 textos propuestos por el EQUIPO EXCEL en `motores/catalogo_industrias.py`; Tequila y Mezcal todavía no tienen nombre (saldrían con el respaldo adaptativo y aviso).
- **P-9. Página final "Nota metodológica y fuente".** La tutora la propone, tomada de Validacion. La maqueta no la tiene. Preguntar a la responsable. Y decidir si se renombra el archivo de salida (hoy conserva "estilo_Automotriz").
- **P-10. Mapa de encadenamientos.** RESUELTO (15 sep 2026): la tutora pidió que el Word lo contenga y se genera como esquema (sección "Mapa de encadenamientos"). Queda por confirmar con la responsable si el diseño le sirve o prefiere sustituirlo por su propia ilustración (PLAN_EQUIPO.md, 9.14).

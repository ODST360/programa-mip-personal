| **Etapa**       | 3 de 3: reporte Word                                                   |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 2.0 unificada, 8 de septiembre de 2026 (formato del prompt optimizado de la tutora, 1 sep 2026; contenido según la maqueta `prompts/referencias/ModeloMaqueta_2.docx`; sustituye al Prompt_Reporte_Graficas_MIP_Estilo_Automotriz.docx; 2.1, 15 de septiembre de 2026: mapa de encadenamientos generado por el Word; 2.2, 24 de septiembre de 2026, petición de la responsable: encuadre del documento, columna derecha del mapa en dos bloques, oración de proveedores con el número de actividades, oración de origen centrada en los bienes y sin la nota del agregado) |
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
2. **Proveedores estratégicos.** Párrafo fijo + "El X% del total de insumos requeridos para su producción proviene de las siguientes cuatro actividades: <cuatro primeros proveedores>". El número va en letra y es el de proveedores listados ("de las siguientes tres actividades" si InsTot trae tres; "de la siguiente actividad" si trae uno), para que la oración se entienda sola. Sin nota sobre el agregado de industria (retirada el 24 sep 2026). Gráfica: tabla de proveedores (InsTot, último bloque).
3. **Integración nacional e importada de insumos.** "el X% fueron de origen nacional y el Y% importados." + una oración con tres proveedores destacados, elegidos entre los diez principales de la tabla de Origen (responsable, 24 sep 2026: que hable de los insumos y la maquinaria, no del suministro de personal): primero los bienes (sectores SCIAN 11, 21, 22 y 31-33), de mayor a menor contenido nacional; los servicios solo completan la terna si hay menos de tres bienes; los servicios de empleo (SCIAN 5613: agencias de empleo, suministro de personal temporal y permanente) nunca se mencionan, ni las filas n.d. Si los tres traen 100.0: "Destacan por ser 100% insumos nacionales: <a (Clase x), b y c>"; si no: "Entre los bienes utilizados como insumos, los de mayor contenido nacional fueron: <a (Clase x, 99.5%), b y c>" ("Entre sus insumos, …" cuando la terna incluye un servicio). La tabla y la gráfica no cambian. Gráfica: tabla de origen (Origen, último bloque).
4. **Comparativo de insumos: nacionales e importados.** Oración comparativa calculada con Comparativos A ("mayor a la que generaron … y menor a la de …"). Gráfica: barras apiladas de los cinco conceptos.
5. **Generación de valor agregado.** Dos párrafos fijos, las dos fórmulas centradas en negrita dentro de un recuadro sombreado que ocupa todo el ancho de texto, de margen a margen (callout lavanda, el mismo del mapa; primero la del valor de la producción, luego la del valor agregado), "los insumos representaron el X% del valor de la producción y el valor agregado bruto el Y%" + oración comparativa con Comparativos B. Gráfica: tabla de dos celdas, "Insumos totales" y "Valor agregado", columnas de los cinco conceptos. Nota al pie sobre el VAB.
6. **Encadenamientos hacia adelante: destino de la producción.** "el X% se destina al consumo final … el Y% … demanda intermedia. En este último caso, su producción se utiliza en actividades como <dos primeros clientes>". Gráfica: pastel DI / DF (bloque B de Demandas). Nota al pie sobre la demanda intermedia.
7. **Componentes de la demanda final.** "la demanda final fue de X% y se distribuyó en Y% a las exportaciones y Z% al consumo privado"; si un componente es 0, "correspondió en su totalidad a …". Definición general del consumo privado y las exportaciones. Gráfica: pastel Consumo privado / Exportaciones (bloque D). Nota al pie sobre la demanda final.
8. **Clientes estratégicos de la demanda intermedia.** "destinando el X% … corresponde principalmente a <tres primeros clientes con su %>". Gráfica: tabla de clientes (Clientes, último bloque).

Cada gráfica lleva: título centrado en negrita (con 8 pt de separación antes de la imagen cuando no lleva línea de unidades, como el mapa), línea de unidades ("Porcentaje", "Porcentaje respecto a la producción total", etc.), la imagen, y la fuente exacta: **"Fuente: INEGI. Elaborado con base en la Matriz de Insumo-Producto, 2018."**

# Reglas de lectura

- Consumir los porcentajes existentes. No volver a aplicar comercio ni reconstruir Demandas o VAB.
- Usar el ÚLTIMO bloque de cada hoja (agregado de industria o unidad única), el mismo que grafican las Chartsheets. Ver pendiente P-7.
- Demandas: bloque B para DI/DF, bloque D para Consumo/Exportaciones. Mantener los nombres de bloques.
- VAB: VBP = Insumos + VAB; VBP = 100.0 es referencia, no barra. No sustituir VBP por P.1.
- Origen debe cerrar en 100.0 con tolerancia 0.1. Si no cierra, no normalizar en silencio: advertir en consola y marcar la fila como n.d. con nota.
- Clientes puede traer menos de 10 filas por el corte de 0.1. Respetar exactamente las filas del Excel.
- Comparativos: cinco conceptos (cuatro agregados + la industria), filas que sumen 100, sin celdas vacías; cualquier desviación se advierte en consola y la fila afectada no se compara.
- Nombre de la industria en la prosa: una unidad SCIAN → "la industria de <actividad>"; agregado → "la industria <Nombre>" tomado de la fila Industria de Validacion (o del nombre del archivo), limpiado: sin número de orden al inicio ("4Lavanderías" → "Lavanderías"), guiones bajos como espacios ("textil_y_confeccion" → "Textil y confeccion") y mayúsculas pegadas separadas ("TextilConfecc" → "Textil Confecc"). Solo se limpia, nunca se agregan acentos ni se cambian palabras. El nombre del archivo Word tampoco lleva el número de orden. Ver pendiente P-8.

# Gráficas: de dónde salen

- Si existe `graficas/<nombre>.png` junto al Excel (tabla de 02_Graficas_Excel.md), se inserta tal cual. El aspecto de las gráficas es del EQUIPO EXCEL.
- Antes de insertar nada se comprueba que esa carpeta `graficas/` sea de UNA sola industria, es decir, que junto al Excel no haya otro `MIP_*_Resultados.xlsx`. Si la comparten varios, sus PNG son los de la última industria generada (los nombres son fijos y se sobrescriben): en ese caso NO se insertan, se usan los dibujos propios con los datos de esta industria, se anota bajo la fuente y se explica en consola cómo rehacer el paso 1. Una imagen de otra industria sería una cifra falsa, que es lo que prohíbe el control de calidad (24 sep 2026).
- Si falta un PNG, la página lleva en su lugar un marcador "[PENDIENTE: falta graficas/<nombre>.png junto al Excel MIP]" resaltado en amarillo y sin línea de fuente, y la consola lo lista. Desde el 27 sep 2026 el Word ya no dibuja versiones provisionales (se retiraron cuando la etapa 2 entregó los ocho PNG). Ninguna imagen se inventa: sin PNG no hay gráfica.
- Si falta la hoja Comparativos, las secciones 4 y 5 conservan su texto y llevan un marcador "[PENDIENTE: …]" resaltado en amarillo en lugar de la gráfica. Ver pendiente P-6.
- El mapa de encadenamientos es la excepción: no viene de `graficas/`, lo dibuja siempre el Word (sección siguiente).

# Mapa de encadenamientos (sección 1)

Decisión de la tutora (15 sep 2026): el Word contiene el mapa. Es un esquema de tres columnas, como el de la maqueta, armado únicamente con cifras que ya están en el Excel MIP y que aparecen en otras páginas del mismo Word. Cada bloque CIERRA EN 100 sobre su propia base (dueño del repo, 25 sep 2026): antes el mapa listaba el Top 10 y se callaba el resto, así que el lector veía diez cifras que sumaban entre 62 y 88 según la industria y no sabía qué faltaba.

- **Proveedores** (columna izquierda): las SEIS primeras filas de la tabla de la sección 2 (InsTot, último bloque) MÁS la fila "Resto de las actividades", que va en gris, y una línea de cierre "Total" con la suma de lo que se muestra. Las filas del Top 10 que no caben se suman al resto, así que el bloque sigue cerrando en 100 y la tabla completa de diez queda en la sección 2. Base rotulada bajo el encabezado: "De cada 100 pesos de insumos".
- **Clientes** (columna derecha, bloque 1): igual, con las seis primeras filas de Clientes (último bloque), su "Resto de las actividades" y su línea "Total". Base: "De cada 100 pesos de ventas intermedias"; en el encabezado sigue la referencia "Demanda intermedia: X% de la producción".
- **Demanda final** (columna derecha, bloque 2): los dos componentes del bloque D de Demandas y su línea "Total". Base: "De cada 100 pesos de demanda final"; en el encabezado, "Y% de la producción". Va separado y con su propio color (rosa) para que no se lea como una sola lista con los clientes (responsable, 24 sep 2026).
- La línea "Total" muestra la SUMA de las filas dibujadas, no un 100 fijo: si por lo que fuera un bloque no cerrara, se vería ahí.
- **Actividad principal** (centro): el nombre de la industria usado en la prosa, la lista de sus unidades SCIAN y un único par de cifras, "Valor de la producción: insumos X% y valor agregado Y%" (VAB, bloque de porcentajes). El origen nacional e importado y el destino de la producción salieron del mapa: tienen su propia página y aquí solo añadían bases distintas.
- **Nota al pie del mapa**, dentro de la imagen: "Cada bloque suma 100% sobre su propia base: los porcentajes de un bloque no se comparan con los de otro."
- **Imagen para impresión**: se exporta al ancho de texto del documento (7.5" = 19.05 cm) a 300 ppp y sin margen blanco alrededor, de modo que el contenido llega a los bordes. Alto según el contenido, hasta 5.2". El ancho se reparte con las columnas de proveedores y clientes anchas, la central angosta y las flechas pegadas a las columnas.
- **Tamaños de letra**, pensados para el tamaño impreso (la figura se dibuja en pulgadas reales y se inserta 1:1, así que el punto dibujado es el punto impreso): encabezados de columna 12 pt, nombres de actividades y cifras 10 pt, subtítulos de bloque 9 pt y nota al pie 8 pt. Un encabezado que no quepa en su columna baja de tamaño lo justo. Si un nombre no cabe ni con la letra mínima, se recorta con puntos suspensivos y el nombre completo queda en las tablas de las secciones 2 y 8.
- Arial y paleta morada de las Chartsheets; flechas proveedores → actividad → clientes. Los tres totales llevan el mismo estilo y contraste.
- **Columna central**: el contenido (nombre de la industria, unidades SCIAN y el par insumos / valor agregado) va centrado verticalmente, con las unidades SCIAN juntas y sin repartir el hueco sobrante.
- Si falta la fila "Resto" de InsTot o de Clientes, el mapa se dibuja igual pero la consola avisa que ese bloque no cierra en 100.
- Lo que en el mapa de la maqueta era cualitativo (ilustración de la fábrica, íconos por actividad, descripción de la actividad) no se genera: no sale del Excel.

# Diseño editorial

- Carta vertical, márgenes de 0.5 pulgadas, fondo blanco, Arial 12 en todo el documento. Sin portada ni encabezado de página.
- Encabezados de sección 14 pt negrita; párrafos justificados; títulos de gráfica 12 pt negrita centrados; fuente 10 pt centrada; notas al pie 10 pt.
- Interlineado sencillo y 8 pt después de cada párrafo, como la maqueta (con el 1.15 y 10 pt de la plantilla de python-docx la primera página se pasaba en algunas industrias y Word dejaba una hoja casi vacía). Idioma español (México) en el estilo Normal, para que Word no subraye el texto, y propiedades del archivo: título con la industria y autor "Programa MIP".
- Cada sección empieza en página nueva por la propiedad "salto de página anterior" de su primer párrafo, no por un carácter de salto al final de la sección anterior. Encabezados, títulos de gráfica, línea de unidades e imagen llevan "conservar con el siguiente": título, imagen y fuente nunca quedan en páginas distintas. Control de líneas viudas y huérfanas.
- Anchos de imagen: tablas 7.0", pasteles 5.0", comparativo 5.5", columnas del VBP 3.4" cada una, mapa 7.0".

# Texto interpretativo

- Frases condicionales según los datos. No afirmar que un componente es principal sin comprobarlo (por ejemplo, si DI > DF la oración se invierte).
- Máximo tres cifras por frase, un decimal, sin el sufijo `.0` en códigos SCIAN.
- Sin causalidad, opiniones ni datos externos. Si falta un dato, se omite la oración o se marca; nunca se inventa.
- Los textos fijos de la maqueta (definiciones de MIP, valor agregado, demanda intermedia y demanda final) se copian idénticos para todas las industrias.
- Conjunción "e" ante palabras que empiezan con i/hi.

# Control de calidad

- Abrir el Word y revisar todas las páginas al 100 %: gráficas completas, textos y etiquetas sin recortes, sin superposiciones, coherencia entre narrativa y datos, fuente bajo cada gráfica, cada sección en su página.
- Toda cifra del Word debe existir idéntica en el Excel MIP (tolerancia 0.1). Una cifra que no esté en el Excel es falla crítica.
- Los únicos marcadores admitidos son los transitorios del contrato ([PENDIENTE] por hoja o PNG faltante), siempre resaltados para que no pasen a la entrega final sin resolverse.
- Las cifras del mapa de encadenamientos son las mismas filas y porcentajes de las secciones 2, 3, 5, 6, 7 y 8, incluidos los porcentajes de la producción que rotulan los encabezados CLIENTES y DEMANDA FINAL (los de la sección 6); se comprueban contra el Excel igual que ellas.
- Al final el programa imprime: actividad, secciones incluidas, archivo, nombre usado en la prosa, PNG faltantes y páginas pendientes, más las advertencias de validación.

# Pendientes por decidir en equipo (8 sep 2026)

- **P-6. Marcadores transitorios.** La tutora prohíbe placeholders. Las notas de "gráfica provisional" desaparecieron el 27 sep 2026 con el respaldo provisional. Los [PENDIENTE] solo pueden aparecer si falta la hoja Comparativos o un PNG de graficas/: confirmar que no queda ninguno antes de cualquier entrega a la responsable.
- **P-7. Una subsección por unidad SCIAN.** La tutora pide subsección por unidad más síntesis agregada. El programa y la maqueta trabajan solo con el agregado. Decidir con la responsable (relacionado con P-3).
- **P-8. Nombres de industria.** Confirmar si se aceptan los adaptativos ("la industria Calzado", "la industria de elaboración de cerveza") o se quiere un nombre pulido por industria, que tendría que venir de la etapa 1 (P-2).
- **P-9. Página final "Nota metodológica y fuente".** La tutora la propone, tomada de Validacion. La maqueta no la tiene. Preguntar a la responsable. Y decidir si se renombra el archivo de salida (hoy conserva "estilo_Automotriz").
- **P-10. Mapa de encadenamientos.** RESUELTO (15 sep 2026): la tutora pidió que el Word lo contenga y se genera como esquema (sección "Mapa de encadenamientos"). Queda por confirmar con la responsable si el diseño le sirve o prefiere sustituirlo por su propia ilustración (PLAN_EQUIPO.md, 9.14).

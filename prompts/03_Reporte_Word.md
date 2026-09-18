| **Etapa**       | 3 de 3: reporte Word                                                   |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 2.0 unificada, 8 de septiembre de 2026 (formato del prompt optimizado de la tutora, 1 sep 2026; contenido según la maqueta `prompts/referencias/ModeloMaqueta_2.docx`; sustituye al Prompt_Reporte_Graficas_MIP_Estilo_Automotriz.docx; 2.1, 15 de septiembre de 2026: mapa de encadenamientos generado por el Word) |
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
2. **Proveedores estratégicos.** Párrafo fijo + "El X% del total de insumos requeridos para su producción proviene de: <cuatro primeros proveedores>". Gráfica: tabla de proveedores (InsTot, último bloque).
3. **Integración nacional e importada de insumos.** "el X% fueron de origen nacional y el Y% importados. Destacan por ser 100% insumos nacionales: <filas de Origen con 100.0, con su clase SCIAN>"; si no hay ninguna, las tres de mayor contenido nacional. Gráfica: tabla de origen (Origen, último bloque).
4. **Comparativo de insumos: nacionales e importados.** Oración comparativa calculada con Comparativos A ("mayor a la que generaron … y menor a la de …"). Gráfica: barras apiladas de los cinco conceptos.
5. **Generación de valor agregado.** Dos párrafos fijos, las dos fórmulas centradas en negrita dentro de un recuadro sombreado (callout lavanda, el mismo del mapa; primero la del valor de la producción, luego la del valor agregado), "los insumos representaron el X% del valor de la producción y el valor agregado bruto el Y%" + oración comparativa con Comparativos B. Gráfica: tabla de dos celdas, "Insumos totales" y "Valor agregado", columnas de los cinco conceptos. Nota al pie sobre el VAB.
6. **Encadenamientos hacia adelante: destino de la producción.** "el X% se destina al consumo final … el Y% … demanda intermedia. En este último caso, su producción se utiliza en actividades como <dos primeros clientes>". Gráfica: pastel DI / DF (bloque B de Demandas). Nota al pie sobre la demanda intermedia.
7. **Componentes de la demanda final.** "la demanda final fue de X% y se distribuyó en Y% a las exportaciones y Z% al consumo privado"; si un componente es 0, "correspondió en su totalidad a …". Definición general del consumo privado y las exportaciones. Gráfica: pastel Consumo privado / Exportaciones (bloque D). Nota al pie sobre la demanda final.
8. **Clientes estratégicos de la demanda intermedia.** "destinando el X% … corresponde principalmente a <tres primeros clientes con su %>". Gráfica: tabla de clientes (Clientes, último bloque).

Cada gráfica lleva: título centrado en negrita, línea de unidades ("Porcentaje", "Porcentaje respecto a la producción total", etc.), la imagen, y la fuente exacta: **"Fuente: INEGI. Elaborado con base en la Matriz de Insumo-Producto, 2018."**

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
- Si falta un PNG, el Word dibuja una versión provisional fiel a los mismos valores (matplotlib) y añade bajo la fuente una nota gris "gráfica provisional". Ninguna imagen se inventa: sin datos no hay gráfica.
- Si falta la hoja Comparativos, las secciones 4 y 5 conservan su texto y llevan un marcador "[PENDIENTE: …]" resaltado en amarillo en lugar de la gráfica. Ver pendiente P-6.
- El mapa de encadenamientos es la excepción: no viene de `graficas/`, lo dibuja siempre el Word y nunca lleva nota provisional (sección siguiente).

# Mapa de encadenamientos (sección 1)

Decisión de la tutora (15 sep 2026): el Word contiene el mapa. Es un esquema de tres columnas, como el de la maqueta, armado únicamente con cifras que ya están en el Excel MIP y que aparecen en otras páginas del mismo Word:

- **Proveedores** (columna izquierda): las mismas filas que la tabla de la sección 2 (InsTot, último bloque, Top 10, sin "Resto"), con código SCIAN, denominación y porcentaje de los insumos totales.
- **Actividad principal** (centro): el nombre de la industria usado en la prosa; la lista de sus unidades SCIAN (títulos de bloque de InsTot, detectados por su forma "código - nombre"); y un resumen con tres pares de cifras: Insumos / Valor agregado (VAB, bloque B, sección 5), Nacionales / Importados (Origen, fila "Total ajustado", sección 3) y Demanda intermedia / Demanda final (Demandas, bloque B, sección 6). Un par que no esté en el Excel se omite y se avisa en consola.
- **Clientes** (columna derecha): las mismas filas que la tabla de la sección 8 (Clientes, último bloque, Top 10, sin "Resto"), con su porcentaje de la demanda intermedia. Debajo, en una tira rotulada "Componentes de la demanda final", Consumo privado y Exportaciones del bloque D de Demandas (los mismos de la sección 7).
- Imagen de 7.0" de ancho y hasta 4.9" de alto, Arial, paleta morada de las Chartsheets, flechas proveedores → actividad → clientes. El tamaño de letra de cada fila se ajusta para que el nombre quepa sin encimarse; si ni con la letra mínima cabe, se recorta con puntos suspensivos (el nombre completo está en las tablas de las secciones 2 y 8).
- Lo que en el mapa de la maqueta era cualitativo (ilustración de la fábrica, íconos por actividad, descripción de la actividad) no se genera: no sale del Excel.

# Diseño editorial

- Carta vertical, márgenes de 0.5 pulgadas, fondo blanco, Arial 12 en todo el documento. Sin portada ni encabezado de página.
- Encabezados de sección 14 pt negrita; párrafos justificados; títulos de gráfica 12 pt negrita centrados; fuente 10 pt centrada; notas al pie 10 pt.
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
- Los únicos marcadores admitidos son los transitorios del contrato ([PENDIENTE] por hoja faltante y "gráfica provisional" por PNG faltante), siempre resaltados para que no pasen a la entrega final sin resolverse.
- Las cifras del mapa de encadenamientos son las mismas filas y porcentajes de las secciones 2, 3, 5, 6, 7 y 8; se comprueban contra el Excel igual que ellas.
- Al final el programa imprime: actividad, secciones incluidas, archivo, nombre usado en la prosa, gráficas provisionales y páginas pendientes, más las advertencias de validación.

# Pendientes por decidir en equipo (8 sep 2026)

- **P-6. Marcadores transitorios.** La tutora prohíbe placeholders. Los [PENDIENTE] y las notas de "gráfica provisional" existen solo mientras la etapa 2 entrega Comparativos y PNG. Confirmar que desaparecen antes de cualquier entrega a la responsable.
- **P-7. Una subsección por unidad SCIAN.** La tutora pide subsección por unidad más síntesis agregada. El programa y la maqueta trabajan solo con el agregado. Decidir con la responsable (relacionado con P-3).
- **P-8. Nombres de industria.** Confirmar si se aceptan los adaptativos ("la industria Calzado", "la industria de elaboración de cerveza") o se quiere un nombre pulido por industria, que tendría que venir de la etapa 1 (P-2).
- **P-9. Página final "Nota metodológica y fuente".** La tutora la propone, tomada de Validacion. La maqueta no la tiene. Preguntar a la responsable. Y decidir si se renombra el archivo de salida (hoy conserva "estilo_Automotriz").
- **P-10. Mapa de encadenamientos.** RESUELTO (15 sep 2026): la tutora pidió que el Word lo contenga y se genera como esquema (sección "Mapa de encadenamientos"). Queda por confirmar con la responsable si el diseño le sirve o prefiere sustituirlo por su propia ilustración (PLAN_EQUIPO.md, 9.14).

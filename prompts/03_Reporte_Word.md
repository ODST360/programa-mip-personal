| **Etapa**       | 3 de 3: reporte Word                                                   |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 2.0 unificada, 8 de septiembre de 2026 (formato del prompt optimizado de la tutora, 1 sep 2026; contenido según la maqueta `prompts/referencias/ModeloMaqueta_2.docx`; sustituye al Prompt_Reporte_Graficas_MIP_Estilo_Automotriz.docx) |
| **Programa**    | `reporte_mip.py`                                                        |
| **Responsable** | EQUIPO WORD (PLAN_EQUIPO.md, sección 3)                                |

# Propósito

Generar, por industria, el capítulo "Encadenamientos productivos y generación de valor" con la estructura de la maqueta de la responsable: texto de análisis, una gráfica por sección, fuente y notas al pie. El Word interpreta y presenta los resultados de la etapa 1; no recalcula, normaliza ni modifica la metodología MIP. Todo el texto es adaptativo: se arma con los datos del Excel, sin archivos de texto por industria.

# Entrada y salida

- Entrada: `MIP_[Industria]_Resultados.xlsx` con InsTot, Origen, Demandas, Clientes, VAB y Validacion. Opcionales, mientras la etapa 2 los prepara: la hoja `Comparativos` y la carpeta `graficas/` con PNG (02_Graficas_Excel.md).
- Salida: `[industria]_MIP2018_Reporte_graficas_estilo_Automotriz.docx` en `resultados/Reportes_Word/` (el nombre se conserva por compatibilidad con la auditoría; ver pendiente P-9).
- Nunca entregar texto sin gráficas ni pedir modelos adicionales.

# Estructura del reporte (una sección por página, en este orden)

1. **Encadenamientos productivos y generación de valor.** Dos párrafos de introducción; título "Mapa de encadenamientos de la industria"; el mapa queda como marcador resaltado "[Aquí va el mapa de encadenamientos de la industria]" (fuera de alcance por ahora); fuente; nota al pie sobre la MIP.
2. **Proveedores estratégicos.** Párrafo fijo + "El X% del total de insumos requeridos para su producción proviene de: <cuatro primeros proveedores>". Gráfica: tabla de proveedores (InsTot, último bloque).
3. **Integración nacional e importada de insumos.** "el X% fueron de origen nacional y el Y% importados. Destacan por ser 100% insumos nacionales: <filas de Origen con 100.0, con su clase SCIAN>"; si no hay ninguna, las tres de mayor contenido nacional. Gráfica: tabla de origen (Origen, último bloque).
4. **Comparativo de insumos: nacionales e importados.** Oración comparativa calculada con Comparativos A ("mayor a la que generaron … y menor a la de …"). Gráfica: barras apiladas de los cinco conceptos.
5. **Generación de valor agregado.** Dos párrafos fijos, las dos fórmulas centradas en negrita, "los insumos representaron el X% del valor de la producción y el valor agregado bruto el Y%" + oración comparativa con Comparativos B. Gráfica: tabla de dos celdas, "Insumos totales" y "Valor agregado", columnas de los cinco conceptos. Nota al pie sobre el VAB.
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

# Diseño editorial

- Carta vertical, márgenes de 0.5 pulgadas, fondo blanco, Arial 12 en todo el documento. Sin portada ni encabezado de página.
- Encabezados de sección 14 pt negrita; párrafos justificados; títulos de gráfica 12 pt negrita centrados; fuente 10 pt centrada; notas al pie 10 pt.
- Anchos de imagen: tablas 7.0", pasteles 5.0", comparativo 5.5", columnas del VBP 3.4" cada una.

# Texto interpretativo

- Frases condicionales según los datos. No afirmar que un componente es principal sin comprobarlo (por ejemplo, si DI > DF la oración se invierte).
- Máximo tres cifras por frase, un decimal, sin el sufijo `.0` en códigos SCIAN.
- Sin causalidad, opiniones ni datos externos. Si falta un dato, se omite la oración o se marca; nunca se inventa.
- Los textos fijos de la maqueta (definiciones de MIP, valor agregado, demanda intermedia y demanda final) se copian idénticos para todas las industrias.
- Conjunción "e" ante palabras que empiezan con i/hi.

# Control de calidad

- Abrir el Word y revisar todas las páginas al 100 %: gráficas completas, textos y etiquetas sin recortes, sin superposiciones, coherencia entre narrativa y datos, fuente bajo cada gráfica, cada sección en su página.
- Toda cifra del Word debe existir idéntica en el Excel MIP (tolerancia 0.1). Una cifra que no esté en el Excel es falla crítica.
- Los únicos marcadores admitidos son los transitorios del contrato ([PENDIENTE] por hoja faltante, "gráfica provisional" por PNG faltante y el marcador del mapa), siempre resaltados para que no pasen a la entrega final sin resolverse.
- Al final el programa imprime: actividad, secciones incluidas, archivo, nombre usado en la prosa, gráficas provisionales y páginas pendientes, más las advertencias de validación.

# Pendientes por decidir en equipo (8 sep 2026)

- **P-6. Marcadores transitorios.** La tutora prohíbe placeholders. Los [PENDIENTE] y las notas de "gráfica provisional" existen solo mientras la etapa 2 entrega Comparativos y PNG. Confirmar que desaparecen antes de cualquier entrega a la responsable.
- **P-7. Una subsección por unidad SCIAN.** La tutora pide subsección por unidad más síntesis agregada. El programa y la maqueta trabajan solo con el agregado. Decidir con la responsable (relacionado con P-3).
- **P-8. Nombres de industria.** Confirmar si se aceptan los adaptativos ("la industria Calzado", "la industria de elaboración de cerveza") o se quiere un nombre pulido por industria, que tendría que venir de la etapa 1 (P-2).
- **P-9. Página final "Nota metodológica y fuente".** La tutora la propone, tomada de Validacion. La maqueta no la tiene. Preguntar a la responsable. Y decidir si se renombra el archivo de salida (hoy conserva "estilo_Automotriz").
- **P-10. Mapa de encadenamientos.** Fuera de alcance: esquema generado, ilustración de la responsable u omitirlo.

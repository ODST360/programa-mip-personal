| **Etapa**       | 2 de 3: visualización en Excel                                         |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 2.0 unificada, 8 de septiembre de 2026 (base: prompt optimizado de la tutora, 1 sep 2026, más el PROMPT_graficas_excel.docx original de la responsable y el contrato de PLAN_EQUIPO.md; 2.1, 29 de septiembre de 2026: columna "Comparación con la industria" en Comparativos (tarea E1)) |
| **Programa**    | `motores/mip_por_industria.py` (las Chartsheets se crean en la misma corrida de `ejecutar.py`) |
| **Responsable** | EQUIPO EXCEL (PLAN_EQUIPO.md, sección 3)                               |

# Propósito

Añadir a los resultados de la etapa 1 las gráficas editables y compatibles con Microsoft Excel, sin recalcular ni alterar ningún valor. Desde septiembre de 2026 esta etapa también entrega lo que el Word (etapa 3) necesita para replicar la maqueta de la responsable: la hoja `Comparativos` y las imágenes PNG de las gráficas.

# Contrato de compatibilidad

- Entrada: el `MIP_[Industria]_Resultados.xlsx` de la etapa 1 con InsTot, Origen, Demandas, Clientes, VAB y Validacion.
- Conservar las seis hojas de datos con sus valores, fórmulas y formatos. Se permiten hojas auxiliares únicamente si permanecen ocultas.
- Crear Chartsheets nativas mediante un motor compatible (XlsxWriter o equivalente) y asignar cada gráfica con `set_chart()`. No usar hojas convencionales como sustituto ni gráficos incrustados. Una Chartsheet registrada pero sin dibujo es una hoja en blanco y es falla.
- Salida en el programa actual: el MISMO archivo, con 15 hojas en este orden: InsTot, Gproveedores, Origen, Gorigen, Demandas, Clientes, Gclientes, VAB, Comparativos, Gorigencomp, Gvbpinsumos, Gvbpvab, Validacion, DatosGorigen (oculta), DatosGorigencomp (oculta). Ver pendiente P-1 de 01_Motor_MIP_por_Industria.md sobre si se pasa a un archivo aparte.

# Detección dinámica de datos

- No usar rangos fijos. Detectar los bloques por título SCIAN, encabezados y las filas Total, Total ajustado, DI ajustada, Resto, Insumos, VAB y VBP.
- Bloque graficado: el ÚLTIMO de cada hoja, que es el "Agregado de industria" cuando hay dos o más unidades SCIAN y la unidad única cuando hay una. Registrarlo en Validacion. Ver pendiente P-3.
- Las gráficas de Demandas y VAB leen los porcentajes ya calculados por la etapa 1. No reconstruir porcentajes.
- En Clientes, graficar únicamente las filas visibles de la etapa 1, que pueden ser menos de 10 por el corte de 0.1.

# Gráficas obligatorias (Chartsheets)

## Gproveedores

- Fuente: Top visible y Resto del último bloque de InsTot; excluir Total.
- Barras horizontales, una serie "Participación", color #7030A0, sin borde, etiquetas de valor con un decimal, sin título ni escala visible del eje de valores.
- Categorías completas en Arial 12, sin cortes. Orden descendente según la hoja.

## Gorigen

- Fuente: Total ajustado y proveedores visibles del último bloque de Origen.
- Gráfica divergente horizontal alimentada por la hoja auxiliar oculta DatosGorigen: mismas categorías, Nacional multiplicada por −1 e Importada positiva. No modificar Origen. El valor absoluto de cada dato de DatosGorigen debe coincidir con Origen (tolerancia 0.1).
- Nacional a la izquierda, #7030A0; Importada a la derecha, #D0ACBB. Sin bordes; superposición 100 %; ancho del intervalo 30 %; etiquetas con la magnitud positiva y un decimal. Categorías independientes a la izquierda y leyenda clara.

## Gclientes

- Fuente: clientes visibles y Resto del último bloque de Clientes; excluir "DI - Demanda intermedia ajustada".
- Barras horizontales, serie "Participación en la demanda intermedia", #7030A0, sin borde, etiquetas con un decimal, sin título ni escala visible.

## Gráficas recomendadas (tutora) y su destino

La tutora recomienda además Gdemandas (bloque B de Demandas: DI frente a DF), GdemFinal (bloque D: Consumo frente a Exportaciones) y Gvab (Insumos y VAB del bloque porcentual, sin VBP como barra). En el programa esas tres gráficas no existen como Chartsheets: el Word las necesita como imágenes (sección siguiente). Ver pendiente P-4 sobre si también se crean como Chartsheets.

# Entregables nuevos para el Word (PLAN_EQUIPO.md, 5.2 y 5.3)

## Hoja `Comparativos`

Dentro del mismo Excel, con dos bloques y los mismos cinco conceptos en cada uno:

    A3  A. Origen de los insumos (porcentaje de los insumos totales)
    A4  Concepto | Insumos nacionales | Insumos importados
    A5  Industrias manufactureras
    A6  Economía nacional
    A7  <nombre de la industria: ver la regla bajo el esquema>
    A8  Servicios
    A9  Comercios

    A11 B. Componentes del valor de la producción (porcentaje del VBP)
    A12 Concepto | Insumos totales | Valor agregado bruto
    A13 … las mismas cinco filas en el mismo orden

- Un decimal; cada fila suma 100.0; orden de filas fijo; celda vacía (nunca 0) si un agregado no se puede calcular.
- Nombre de la fila de la industria (`mip_por_industria.py`, función `nombre_en_comparativos`; corrección del 1 oct 2026 al pendiente 9.22 j): con una sola unidad SCIAN, su nombre tal como viene de la MIP ("Elaboración de cerveza", el del último bloque de InsTot y el de la maqueta en la sección 5); con dos o más, "Industria" más el nombre de la carpeta limpio como lo limpia el Word para su prosa ("Industria Textil Confecc", "Industria Automotriz"), porque la fila suma todas las unidades y ninguna la nombra. Es la etiqueta de la industria en las tres Chartsheets de Comparativos y en sus PNG. El nombre definitivo de cada industria sigue en el pendiente 9.8 / P-8.

**Criterio metodológico del bloque A:** los cuatro referentes agregados se calculan con los valores originales de la MIP, mientras que la industria analizada usa los valores ajustados sin comercio empleados en la hoja Origen. Esta combinación reproduce la referencia vigente y fue ratificada para el entregable, pero las bases no son homogéneas; por ello no debe interpretarse como una comparación construida con exactamente el mismo tratamiento metodológico. La justificación económica de mantener esta combinación queda pendiente de confirmación con la responsable.

- Columna D "Comparación con la industria" en los dos bloques (PLAN_EQUIPO.md 5.4, tarea E1, 29 sep 2026; `comparativos.py`, función `comparacion_con_industria`): en cada fila de agregado, "mayor", "menor" o "igual" según si LA INDUSTRIA es mayor, menor o igual que ese agregado, en Insumos nacionales (bloque A) y en Valor agregado bruto (bloque B). Se comparan los valores a un decimal, tal como están escritos, que es lo que lee el Word para sus oraciones "mayor a … y menor a …" de las secciones 4 y 5. La fila de la industria y las filas sin valor quedan vacías. Con Cerveza (312120), A y B: mayor que manufactureras y economía nacional, menor que servicios y comercios, como en la maqueta. Las Chartsheets, la hoja auxiliar DatosGorigencomp y los PNG siguen leyendo solo las columnas B y C. Lectura económica: A, si la industria está más o menos integrada a proveedores nacionales que cada agregado; B, si genera más o menos valor agregado por peso producido.
- Qué sectores SCIAN forman "Industrias manufactureras", "Servicios", "Comercios" y "Economía nacional" lo decide y documenta el EQUIPO EXCEL en Validacion (pendiente 9.3 de PLAN_EQUIPO.md).
- Referencia con los valores de cerveza: `prompts/referencias/Componentes_VBP_Cerv.xlsx` (bloque B) y la maqueta (bloque A).

## Carpeta `graficas/` con PNG

Junto a cada `MIP_[Industria]_Resultados.xlsx`, en la MISMA carpeta que ese Excel y solo para esa industria, una carpeta `graficas/` con archivos de nombre fijo. Como los nombres son fijos, dos industrias nunca pueden compartir carpeta: la segunda borraría los PNG de la primera y el Word acabaría insertando gráficas de otra industria (corregido el 24 sep 2026; el Word se defiende y avisa si encuentra una carpeta compartida). Los archivos son:

| Archivo | Contenido (bloque de la maqueta) |
|---|---|
| proveedores.png | Barras horizontales, Top 10 + Resto del último bloque de InsTot |
| origen.png | Barras divergentes Nacional / Importada, Total ajustado + Top 15 del último bloque de Origen |
| origen_comparativo.png | Barras apiladas horizontales, 5 conceptos (Comparativos A) |
| vbp_insumos.png | Columnas "Insumos totales", 5 conceptos (Comparativos B) |
| vbp_vab.png | Columnas "Valor agregado bruto", 5 conceptos (Comparativos B) |
| demanda_intermedia_final.png | Pastel DI frente a DF (bloque B de Demandas) |
| demanda_final_componentes.png | Pastel Consumo privado frente a Exportaciones (bloque D) |
| clientes.png | Barras horizontales, Top visible + Resto del último bloque de Clientes |

- PNG, fondo blanco, 200 ppp o más, SIN título ni fuente dentro de la imagen (los pone el Word).
- Cómo se exportan: con matplotlib, en la misma corrida de `ejecutar.py`. `motores/comparativos.py` genera `origen_comparativo.png` y `motores/graficas_png.py` los otros siete, leyendo el último bloque de cada hoja ya escrita (nunca recalculan). Proveedores y clientes se representan con barras horizontales #7030A0; Origen con barras divergentes, Nacional #7030A0 e Importada #D0ACBB. Los pasteles usan azul #1F6E8C y naranja #ED7D31; los comparativos usan azul claro #BDD7EE y durazno #F8CBAD. Los tamaños se mantienen compatibles con el Word para no alterar la paginación. Si falta un dato, no se genera ese PNG, se avisa en Validacion y el Word usa su versión provisional.

# Calidad técnica y visual

- No considerar suficiente que la Chartsheet o el XML existan. Abrir o renderizar el libro y comprobar visualmente cada gráfica: no vacía, series apuntando a los rangos correctos, etiquetas legibles, categorías sin cortes, sin superposición indebida.
- Confirmar que el archivo abre en Microsoft Excel sin "reparar", que las gráficas son editables y que las hojas auxiliares permanecen ocultas.
- Registrar en Validacion las Chartsheets creadas, rangos fuente, series, hojas auxiliares y resultado de la revisión visual; y, cuando existan, la hoja Comparativos y los PNG exportados.

# Pendientes por decidir en equipo (8 sep 2026)

- **P-3. Una gráfica por unidad SCIAN o solo el agregado.** La tutora pide un juego de Chartsheets por unidad (Gprov_312120, Gorig_…, Gcli_…) más el agregado. El programa grafica solo el último bloque (agregado o unidad única), igual que el Word. Decidir con la responsable.
- **P-4. Chartsheets adicionales.** Si además de los PNG se quieren Gdemandas, GdemFinal y Gvab como Chartsheets editables.
- **P-5. Aspecto de la maqueta frente a la paleta morada.** Este prompt y las Chartsheets usan #7030A0 / #D0ACBB; la maqueta de la responsable usa tablas con encabezado azul (#94DCF8) y rosa (#E49EDD), pasteles naranja/azul y comparativos azul claro/durazno. Definir qué paleta manda en los PNG que van al Word.

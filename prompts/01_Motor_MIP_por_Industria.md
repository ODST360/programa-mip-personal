| **Etapa**       | 1 de 3: cálculo                                                        |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 2.0 unificada, 8 de septiembre de 2026 (base: prompt optimizado de la tutora, 1 sep 2026, más lo vigente del PROMPT_MIP_POR_INDUSTRIA.md original; 2.1, 29 de septiembre de 2026: filas "Principales proveedores", "Mapa: resto desde el séptimo" y "Mapa: total" en InsTot, las dos del mapa en Clientes la columna Total del bloque D de Demandas y la columna Destacado de Origen (tarea E1); 2.2, 2 de octubre de 2026: Validacion documenta Comparativos con cifras absolutas (sección 3b) y las hojas de nivel Sector, rama `alejandro/cierre-comparativos`; 2.3, 4 de octubre de 2026: rótulo "Consumo privado y de gobierno" en Demandas, tarea E10; 2.4, 4 de octubre de 2026: Origen Top 10 + Resto, tarea E9; 2.5, 16 de octubre de 2026: filas "Código rector", "Nombre rector" y "Nivel rector" en Validacion, la clave SCIAN de la industria que leen los CSV y el Word, hecha por Lázaro con acuerdo de Alejandro a partir de los CSV de Calzado de la tutora; 2.6, 22 de octubre de 2026: Origen con Top 15 sin Resto en la industria y Top 10 sin Resto por unidad, como la maqueta VF de Calzado, tarea C3, revierte E9 en Origen) |
| **Programa**    | `ejecutar.py` + `motores/mip_por_industria.py` + `motores/lector_mip.py` |
| **Responsable** | EQUIPO EXCEL (PLAN_EQUIPO.md, sección 3)                               |

# Propósito

Ejecutar el procesamiento completo de la Matriz de Insumo-Producto por industria a partir de MIP18Completa.xlsx y un archivo de parámetros SCIAN. Esta etapa es la única fuente de cálculo. Las etapas 2 (gráficas Excel) y 3 (Word) consumen sus resultados sin recalcularlos.

Este documento es el contrato metodológico: el motor se contrasta contra él y la auditoría (04_Auditoria.md) lo usa como especificación de referencia.

# Contrato de entrada y salida

| **Entrada** | **Especificación** |
|----|----|
| MIP | `datos/MIP18Completa.xlsx` |
| Parámetros | `datos/Parametros*.xlsx`: hoja Parametros o primera hoja; columnas codigo_scian, nombre_completo_ref, nombre_corto |
| Salida | Un `MIP_[Industria]_Resultados.xlsx` por industria, cada uno en su propia carpeta (`resultados/MIP_por_industria/<industria>/` en la opción 2, `resultados/<industria>/MIP/` en la 3) junto a su carpeta `graficas/`, y, cuando se corren todas, `ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip`. Una carpeta por industria es obligatoria: los PNG llevan nombre fijo y en una carpeta común se sobrescriben entre industrias (24 sep 2026) |
| Hojas de datos exactas | InsTot, Origen, Demandas, Clientes, VAB, Validacion |
| Hojas de gráfica | En el programa actual van DENTRO del mismo archivo la hoja Comparativos, las seis Chartsheets de la etapa 2 (Gproveedores, Gorigen, Gclientes, Gorigencomp, Gvbpinsumos, Gvbpvab) y sus dos auxiliares ocultas (DatosGorigen, DatosGorigencomp): 15 hojas en total. Ver 02_Graficas_Excel.md y el pendiente P-1 al final. |

# Reglas rectoras

- Abrir los archivos completos. No solicitar ni usar modelos; no inventar ni estimar datos; no generar Producto E, hojas auxiliares visibles, archivos vacíos ni ZIP individuales por industria.
- Regla de implementación: si falta lógica, se implementa; si hay herramientas de ejecución, se ejecuta. No se entregan diagnósticos ni esqueletos en lugar del archivo.
- Leer codigo_scian como texto y quitar únicamente un sufijo `.0`. Conservar ceros y códigos especiales. Ningún código termina en `.0` en las tablas finales.
- Agrupar por nombre_corto. Si está vacío, usar nombre_completo_ref + "_" + codigo_scian. Para nombres con prefijo común y código al final (Automotriz 3361, Automotriz 3362…), agrupar por el prefijo.
- Cuando una industria contenga varias unidades SCIAN, sumar valores absolutos antes de calcular porcentajes. Nunca promediar porcentajes.
- Si la misma industria aparece en dos bases de entrada, detenerse y pedir que quede solo la vigente; no sumar dos veces.

# Detección SCIAN y matrices

| **Nivel** | **Regla** | **Hojas** |
|----|----|----|
| Sector | 2 dígitos o 31-33 / 48-49 | TotalSector, DomésticaSector, ImportadaSector |
| Subsector | 3 dígitos | TotalSubsector, DomésticaSubsector, ImportadaSubsector |
| Rama | 4 dígitos | TotalRama, DomésticaRama, ImportadaRama |
| Clase | 6 dígitos | TotalClase, DomésticaClase, ImportadaClase |

- Aceptar como alias nombres de hoja con o sin acento ("Doméstica" / "Domestica"), pero registrar en Validacion el nombre real usado.
- Validar que las tres hojas del nivel existan antes de procesar. Si falta una hoja estructural completa, detener la corrida: no generar resultados falsos.
- Detectar dinámicamente, nunca por posición fija: fila inferior de encabezados con códigos SCIAN; fila superior con UTPB, UPPB, UIPB, DI, DA, DF; columna Concepto; bloques SCIAN en filas y en columnas; UETONI (Total), UON (Doméstica), UOIET (Importada); columnas CP, CG, P.51b, P.52, P.6, P.7 y YA0 cuando existan; filas B.1bV - Valor agregado bruto y P.1 - Producción.
- La coincidencia SCIAN se hace por código al inicio del texto ("3361 - Fabricación de automóviles y camiones"), no por posición ni solo por denominación. Si el código no se encuentra, no se generan resultados falsos.

# Ajuste de comercio
**Razón económica del ajuste:** el comercio (sectores SCIAN 43 y 46) representa principalmente servicios y márgenes de distribución, no un insumo que la industria transforme directamente. Mantenerlo dentro del denominador puede ocultar el peso de los proveedores productivos reales; por eso se resta únicamente en InsTot, Origen y Clientes, donde se busca describir los encadenamientos productivos.
| **Nivel** | **Códigos** |
|-----------|-----------------------------------------------------|
| Sector    | 43 y 46 |
| Subsector | 431 y 461 |
| Rama      | 431 y 461; si no existen, códigos con esos prefijos (4311, 4611) |
| Clase     | 431110 y 461110 |

- Aplicar el ajuste únicamente en InsTot, Origen y Clientes. Demandas y VAB usan valores originales.
- Identificar comercio por código, no por texto libre. Coincidencia exacta cuando exista; si no, todos los códigos disponibles con el prefijo. Restar solo comercio positivo.
- Proveedor (InsTot y Origen): buscar comercio en las filas de la matriz contra la columna de la unidad objetivo; si es positivo, restarlo del denominador y excluirlo del Top y del Resto.
- Cliente (Clientes): buscar comercio en las columnas del bloque DI contra la fila de la unidad objetivo; si es positivo, restarlo de DI_total y excluirlo del Top y del Resto. Si no hay comercio positivo, usar DI_total sin ajuste.
- Documentar en Validacion los códigos detectados, sus valores, si fueron positivos y si se excluyeron.

Validaciones del ajuste, con tolerancia de 0.1 por redondeo:
- InsTot: denominador ajustado = UETONI − comercio proveedor positivo; Top 10 + Resto = 100.0.
- Origen: total general, doméstico e importado se ajustan por separado; Nacional + Importada = 100.0.
- Clientes: DI ajustada = DI original − comercio cliente positivo; Top + Resto = 100.0.

# Especificación de las hojas

## InsTot

- Un bloque horizontal por unidad SCIAN, con título `[codigo] - [nombre]` y columnas Código SCIAN, Concepto, %. Si hay dos o más unidades, un bloque final "Agregado de industria" (suma de absolutos).
- Total = 100.0; Top 10 proveedores en orden descendente; Resto de las actividades = ROUND(100 − SUM(porcentajes listados), 1).
- % = ROUND(valor / (UETONI − comercio proveedor positivo) × 100, 1).
- Fila "Principales proveedores (suma de los cuatro primeros)" (PLAN_EQUIPO.md 5.1 y 5.4, tarea E1, 29 sep 2026). En cada bloque va en la fila que sigue a "Resto de las actividades": col A vacía, col B con el rótulo exacto, col C = ROUND(SUM(los cuatro primeros % del Top, ya redondeados), 1). Si hay menos de cuatro proveedores se suman todos; si falta alguno, la celda queda vacía. Es la cifra "El X% … proviene de" de la sección 2 del Word, que no calcula. Se suman los porcentajes redondeados, igual que en el Resto, para que la cifra se compruebe sumando la tabla; con Cerveza (312120) reproduce el 67.7 de la maqueta. Lectura económica: mide qué tanto se concentran las compras de insumos (sin comercio) en pocas actividades proveedoras, es decir, cuánto depende la industria de sus principales proveedores. La fila queda fuera del rango de Gproveedores, y su rótulo no empieza con "Total" ni "Resto" para no confundir a los lectores de `graficas_png.py` y del Word.
- Filas "Mapa: resto desde el séptimo" y "Mapa: total" (PLAN_EQUIPO.md 5.4, tarea E1, 29 sep 2026), una bajo otra después de "Principales proveedores", col A vacía, col B el rótulo exacto. El mapa de encadenamientos del Word muestra solo los seis primeros proveedores; para que ese bloque cierre en 100: resto del mapa = ROUND(100 − SUM(los seis primeros % ya redondeados), 1), igual a Resto + filas 7 a 10 de la tabla; total del mapa = ROUND(seis primeros + resto del mapa, 1), suma de control que debe dar 100.0. Con seis filas o menos, el resto del mapa es el Resto de la tabla; si falta un porcentaje, celdas vacías. Con Cerveza (312120): 100 − 74.2 = 25.8 y total 100.0, las mismas cifras que dibujaba el Word. No es una cifra económica nueva, es presentación: el bloque del mapa se lee "de cada 100 pesos de insumos". Los rótulos llevan "resto" y "total" en minúscula y después de "Mapa:" para que ningún lector los tome por las filas Total o Resto de la tabla.

## Origen

- Un bloque vertical por unidad: Código SCIAN, Concepto, Total, Nacional %, Importada %.
- Fila "Total ajustado (sin comercio)" y, debajo, los proveedores principales por magnitud absoluta del Total, sin comercio positivo: 15 en el bloque de la industria (el último de la hoja: agregado, rector o unidad única) y 10 en cada unidad, sin fila de Resto (C3, 22 oct 2026; maqueta VF de Calzado, p. 28 a 33; PLAN_EQUIPO 9.47 y delegación de la tutora, regla 1). Razón económica: la integración nacional del conjunto ya la da la fila Total ajustado; la tabla sirve para ver el contenido nacional de los proveedores principales, y una fila Resto mezcla proveedores distintos cuyo porcentaje conjunto no informa de ninguno. Constantes `TOP_ORIGEN_INDUSTRIA` y `TOP_ORIGEN_UNIDAD` de `mip_por_industria.py`.
- Por proveedor: Nacional = ROUND(doméstico / total × 100, 1); Importada = ROUND(importado / total × 100, 1). Un proveedor sin desglose queda con celdas vacías, nunca 0.0 inventado.
- Sin fila Resto desde C3 (E9, del 4 oct 2026, sumaba los absolutos de los proveedores fuera del Top 10 con su nacional e importado; se retiró con su aviso de desglose incompleto). Los proveedores listados no suman el Total ajustado; `verificar_excel` controla que su suma en valores absolutos (columna C, millones de pesos) no lo pase, que no haya fila Resto y que haya como máximo 15 proveedores en el bloque de la industria y 10 en los demás.
- Fila Total: ajustar por separado total general, UON y UOIET. Nacional + Importada cierra en 100.0 con tolerancia 0.1.
- Columna F "Destacado" (PLAN_EQUIPO.md 5.4, tarea E1, 29 sep 2026): "Sí" en tres proveedores de cada bloque, elegidos entre los DIEZ primeros de la tabla: primero los bienes (sectores SCIAN 11, 21, 22 y 31-33), de mayor a menor Nacional %; los servicios solo completan la terna si hay menos de tres bienes; nunca los servicios de empleo (código que empieza con 5613, o concepto "suministro de personal", "servicios de empleo" o "agencias de empleo") ni las filas sin Nacional %. A igual Nacional % se respeta el orden de la tabla (por valor). Las demás celdas quedan vacías. Es la misma regla y el mismo desempate que usaba reporte_mip.py (proveedores_destacados, pedido de la responsable del 24 sep 2026); se comprobó igual en 20,000 casos aleatorios y en las seis industrias. Con Cerveza (312120): envases de vidrio (93.4), envases metálicos (90.0) y cultivo de cebada (100.0); el suministro de personal (561330), aunque es 100% nacional, queda fuera. Lectura económica: qué insumos físicos (materias primas y maquinaria) se abastecen principalmente en el país; el suministro de personal no es un insumo que la industria transforme. Decidir si la oración dice "100%" sigue en el Word: es una regla de redacción, no una cifra.

## Demandas
**Razón económica:** se usa la matriz Doméstica porque el objetivo es describir cómo se utiliza la producción generada en el país. La matriz Total incorpora también importaciones del mismo producto y mezclaría producción nacional con oferta importada; por eso UPPB de la matriz Doméstica es la base adecuada para distribuir esa producción entre demanda intermedia y demanda final.
- Fuente obligatoria: matriz Doméstica, valores originales, denominador UPPB (no UTPB: mezcla el uso de importaciones y produce DI mayores a 100 en algunas unidades). Sin ajuste de comercio. Convención validada contra la referencia 03_Demandas y ratificada por la responsable (ago 2026).
- Cuatro bloques en este orden:
  - A. Sin FBKF ni VarExist, sobre DI + CP + CG + P.6. Columnas: Demanda intermedia, Demanda final (= CP + CG + P.6), Consumo privado y de gobierno (= CP + CG: consumo de los hogares y del gobierno; hasta el 3 oct 2026 se rotulaba "Consumo Privado", que no decía que incluye al gobierno), Exportaciones (= P.6).
  - B. Con FBKF y VarExist, sobre UPPB. Columnas: Demanda intermedia, Demanda final (= CP + CG + P.51b + P.52 + P.6), Consumo privado y de gobierno, FBKF, VarExist, Exportaciones.
  - C. Composición interna de la demanda final, sobre CP + CG + P.51b + P.52 + P.6: Consumo privado y de gobierno, FBKF, VarExist, Exportaciones.
  - D. Composición simplificada, sobre CP + CG + P.6: Consumo privado y de gobierno, Exportaciones.
- Cada bloque incluye una fila por unidad SCIAN. Si la industria tiene 2 o más unidades SCIAN, se añade una fila final "Agregado de industria"; con una sola unidad no se agrega porque sería un duplicado. Fórmula general: ROUND(componente / base × 100, 1).
- Bloque D, columna "Total" (PLAN_EQUIPO.md 5.4, tarea E1, 29 sep 2026): a la derecha de Exportaciones, en cada fila, Total = ROUND(Consumo privado y de gobierno % + Exportaciones %, 1), sumando los porcentajes ya redondeados. Es la línea Total del bloque Demanda final del mapa de encadenamientos, que muestra la suma de lo que se dibuja: puede dar 99.9 o 100.1 por redondeo y no se fuerza a 100 (en las seis industrias de 02NOV25 da 100.0 en todas las filas). Si la base CP + CG + P.6 es cero (p. ej. Cemento 327320, concreto), las tres celdas quedan vacías, nunca 0. Con Cerveza (312120): 41.7 + 58.3 = 100.0. El encabezado "Total" es de columna, no de fila: los lectores del bloque D (graficas_png.py y el Word) toman Consumo privado y de gobierno y Exportaciones por su encabezado exacto (el texto vive en una sola constante, `graficas_png.ROTULO_CONSUMO`, que usan la hoja y el pastel; el Word acepta además el rótulo anterior), y la autoverificación de Demandas solo revisa los bloques con Demanda intermedia y Demanda final (A y B).
- Componentes de la demanda final que NO entran: YA0 - Discrepancia estadística y P.7 - Importaciones. YA0 es la partida con que el INEGI cuadra las cuentas, no un destino de la producción; en la MIP 2018 vale 0 en las 12 hojas (comprobado el 2026-10-20 con el lector del motor). P.7 solo existe en las hojas Total, ya restada en la DF, y Demandas lee la matriz Doméstica. Si una edición futura trajera YA0 distinta de 0, el bloque B dejaría de cerrar en 100 y `verificar_excel` lo avisaría cuando su peso pase de 0.1 puntos.
- Origen de UPPB y DI (PLAN_EQUIPO.md 9.22 m): hoja Doméstica del nivel de la unidad (DomésticaSector, DomésticaSubsector, DomésticaRama o DomésticaClase de `MIP18Completa.xlsx`), fila de la unidad SCIAN, en millones de pesos a precios básicos de 2018. UPPB es la primera columna después de Concepto y DI (total de la demanda intermedia) la segunda. `lector_mip.py` las toma por posición y no por encabezado, porque en DomésticaClase los rótulos están en la fila de códigos y no en la fila Concepto. Comprobado el 2026-10-20 en las cuatro hojas Doméstica (20, 78, 263 y 834 filas, tolerancia 0.01): UPPB = DI + DF, DF = suma de sus componentes, DI = suma de las columnas SCIAN y UPPB = DI + CP + CG + P.51b + P.52 + P.6. Control en cada corrida: el bloque B (DI y DF sobre UPPB) debe cerrar en 100 y `verificar_excel` avisa si se aleja más de 0.1; el bloque A cierra en 100 por construcción, porque su base es la suma de sus propias columnas, y no sirve de control.

## Clientes
**Razón económica:** se usa la matriz Doméstica porque esta hoja busca identificar quién compra la producción generada en el país dentro de la demanda intermedia. Usar la matriz Total mezclaría la producción nacional con importaciones del mismo producto y cambiaría el universo de compradores que se quiere describir.
- Solo Demanda Intermedia. Un bloque horizontal por unidad: Denominación (`[codigo] - [nombre]`) y %.
- Fila inicial "DI - Demanda intermedia ajustada" = 100.0.
- Ordenar por valor de DI y mostrar hasta 10 clientes con porcentaje redondeado ≥ 0.1. Los positivos que redondean a 0.0 no se listan y quedan íntegros en Resto. Es criterio de presentación: no altera sumas de control.
- Resto de las actividades = ROUND(100 − SUM(porcentajes visibles), 1).
- No incluir CP, CG, P.51b, P.52, P.6, P.7 ni YA0.
- Filas "Mapa: resto desde el séptimo" y "Mapa: total" (PLAN_EQUIPO.md 5.4, tarea E1, 29 sep 2026): en cada bloque, las dos filas que siguen a "Resto de las actividades", con el texto en la col A y el % en la col B. Misma regla que en InsTot, sobre los clientes visibles: resto del mapa = ROUND(100 − SUM(los seis primeros % ya redondeados), 1), igual a Resto + filas 7 a 10; total del mapa = ROUND(seis primeros + resto del mapa, 1) = 100.0. Con seis clientes visibles o menos (p. ej. Automotriz 3362, cuatro), el resto del mapa es el Resto de la tabla. Con Cerveza (312120): 100 − 79.3 = 20.7 y 100.0, las mismas cifras del bloque Clientes del mapa del Word. Es presentación: el bloque se lee "de cada 100 pesos de ventas intermedias".

## VAB
**Razón económica:** se usa VBP = Insumos + VAB porque esos dos componentes representan la estructura productiva que se quiere comparar: cuánto del valor de la producción corresponde a insumos y cuánto a valor agregado. Esta base permite que ambas participaciones cierren en 100.0. La fila P.1 se conserva solo como referencia porque incorpora impuestos netos sobre los productos y no reproduce esa estructura porcentual.
- Sin ajuste de comercio. Dos bloques: A. Valores absolutos y B. Porcentajes. Columnas: Denominación y una por unidad SCIAN. Si la industria tiene 2 o más unidades SCIAN, se añade una columna final "Agregado de industria"; con una sola unidad no se agrega porque sería un duplicado.
- Filas: Insumos (= UETONI), VAB (= B.1bV), VBP (= Insumos + VAB).
- Insumos % = ROUND(Insumos / VBP × 100, 1); VAB % = ROUND(VAB / VBP × 100, 1); VBP % = 100.0.
- NO usar P.1 - Producción como base: incluye impuestos netos sobre los productos y sus porcentajes no cierran en 100. P.1 se documenta en Validacion como informativo. Convención de la referencia VAB.xlsx, ratificada por la responsable (ago 2026).

## Validacion

Documenta la corrida completa para que se pueda reproducir a mano. Cuatro secciones:

1. Qué se corrió: fecha, industria, archivo MIP, unidad monetaria (millones de pesos a precios básicos, 2018), códigos SCIAN y nivel, la clave SCIAN de la industria en tres filas de rótulo exacto ("Código rector", "Nombre rector", "Nivel rector": el código rector documentado en `motores/catalogo_industrias.py` o, con una sola unidad SCIAN, esa unidad, con el nombre que publica la MIP; vacías y con AVISO en la sección 4 cuando hay dos o más unidades sin rector, nunca se elige una; las leen `reporte_mip.py` y `exportar_csv.py` para encabezar las tablas como lo hace la tutora, 16 oct 2026), hojas reales consultadas (las del nivel de la industria y, para los agregados de Comparativos, las de nivel Sector) y de dónde salieron las unidades SCIAN.
2. Cómo se calculó: las decisiones metodológicas de este documento (comercio, Doméstica/UPPB, VBP, redondeo, Resto de InsTot y Clientes = 100 − suma de porcentajes redondeados; Origen sin Resto, con Top 15 en el bloque de la industria y Top 10 por unidad (C3); Principales proveedores = suma de los cuatro primeros redondeados, resto del mapa = 100 − suma de los seis primeros redondeados, en InsTot y en Clientes, Total del bloque D de Demandas = Consumo privado y de gobierno + Exportaciones redondeados, Destacado de Origen = regla de bienes antes que servicios sin 5613, Comparación de Comparativos = mayor/menor/igual a un decimal; bloques A y B de Comparativos, con el criterio del bloque A y la nota de que su justificación económica está pendiente con la responsable, PLAN_EQUIPO 9.22 i).
3. Ajuste de comercio con números: por unidad y, cuando la industria tenga dos o más unidades SCIAN, una fila adicional "Agregado de industria"; muestra insumos originales / comercio restado / ajustados / nacionales / importados, y DI original / comercio restado / ajustada; además documenta qué códigos de comercio se restaron y por cuánto.
3b. Comparativos con números (2 oct 2026): por cada una de las cinco filas, en millones de pesos, los insumos totales, nacionales e importados del bloque A; los insumos, el VAB y el VBP del bloque B; y los códigos SCIAN sumados. Con estas cifras se reproduce a mano cada porcentaje de Comparativos (Nacional % = Nacionales / Insumos totales del bloque A; VAB % = VAB / VBP del bloque B). La fila de la industria muestra en A sus insumos sin comercio y en B los originales, por eso los dos totales difieren. Una fila no calculable dice "no calculable (ver avisos)". Los rótulos llevan el prefijo "Comparativos — " para que ninguna fila nueva empiece con "Industria" en la columna A.
4. Gráficas y avisos: rangos fuente de cada Chartsheet, bloque graficado (unidad única o agregado), errores o advertencias.

La hoja Validacion es lo que el motor DICE que hizo; la auditoría lo demuestra desde MIP18Completa.xlsx.

# Formato

- Arial 12; encabezados en negrita, centrados, fondo #DCE6F1; porcentajes 0.0; absolutos #,##0.0; texto a la izquierda y números a la derecha; ajustar texto y anchos.
- Sin filas ni columnas ocultas en las hojas de datos ni bordes negros internos. Las únicas hojas ocultas permitidas son DatosGorigen y DatosGorigencomp (etapa 2).

# Validaciones finales, errores y entrega

- Abrir cada Excel antes de empaquetar: hojas exactas y pobladas, fórmulas sin errores, cierres con tolerancia 0.1, códigos sin `.0`, ZIP con solo Excel y sin ZIP anidados.
- Si falla una industria (código no localizado, denominador faltante, estructura inconsistente): crear sus seis hojas con una nota clara, documentar el error en Validacion y continuar con las demás. Si falta la MIP o una matriz estructural requerida: detener la corrida.
- Una industria cuyas clases SCIAN no existen en la MIP 2018 (Tequila y Mezcal, SCIAN 2023) queda como "MIP PENDIENTE": no es falla, su paquete se llama PAQUETE_..._solo_CE.zip.
- Respuesta final: industrias procesadas, códigos, nombres de los Excel generados y ruta del ZIP.

# Pendientes por decidir en equipo (8 sep 2026)

- **P-1. ¿Gráficas dentro del mismo Excel o en un archivo aparte?** El prompt de la tutora separa la etapa 2 en `MIP_[Industria]_Resultados_con_Graficas.xlsx`. El programa actual, la auditoría (sección 3 de 04_Auditoria.md) y el Word esperan un solo archivo con 15 hojas. Decidir con la responsable y el EQUIPO EXCEL; si se separa, cambian ejecutar.py, 02, 03 y 04.
- **P-2. Nombre de industria en Validacion.** Hoy se guarda el nombre de la carpeta ("1Juguete", "TextilConfecc"). El Word lo usa para la prosa ("la industria Textil Confecc"). Si se quiere un nombre limpio ("Industria textil y de la confección"), la etapa 1 debería escribirlo en Validacion o en Parametros (columna nueva). Ver también 03, pendiente P-8.

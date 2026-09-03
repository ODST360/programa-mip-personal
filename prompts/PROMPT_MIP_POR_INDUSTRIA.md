# PROMPT AUTONOMO MIP POR INDUSTRIA

Version base profesional para ejecutar resultados MIP reales por industria.

**Proposito del documento:** este prompt esta disenado para ejecutarse con MIP18Completa.xlsx y un archivo de parametros SCIAN, generando un ZIP general con un Excel final por industria.

| **Insumo principal** | MIP18Completa.xlsx |
|---|---|
| **Archivo de parametros** | codigo_scian, nombre_completo_ref, nombre_corto |
| **Entregable unico** | ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip |
| **Hojas por Excel** | InsTot, Origen, Demandas, Clientes, VAB, Validacion |

# Contenido

- 0. Regla superior
- 0.1 Regla de implementacion obligatoria
- 0.2 Insumos obligatorios
- 1. Deteccion del nivel SCIAN
- 2. Agrupacion por industria
- 3. Seleccion de hojas de MIP18Completa.xlsx
- 4. Deteccion dinamica dentro de cada hoja
- 5. Regla general de ajuste de comercio
- 6. Formato general
- 7. Hoja InsTot
- 8. Hoja Origen
- 9. Hoja Demandas
- 10. Hoja Clientes
- 11. Hoja VAB
- 12. Hoja Validacion
- 13. Manejo de errores por industria
- 14. Validaciones finales obligatorias
- 15. Respuesta final obligatoria
- 16. Entregable final unico

# PROMPT AUTONOMO MIP POR INDUSTRIA

*Aplicable a MIP18Completa.xlsx y archivo de parametros SCIAN.*

# 0. REGLA SUPERIOR

Tu tarea es ejecutar un proceso completo para generar resultados MIP reales por industria usando exclusivamente:

1. MIP18Completa.xlsx
2. Archivo de parametros con columnas: codigo_scian, nombre_completo_ref y nombre_corto
- No solicitar archivos modelo.
- No usar archivos modelo.
- No generar Producto E Comparativo A vs D.
- No generar hojas intermedias visibles.
- No entregar hojas vacias.
- No entregar esqueletos.
- No entregar diagnosticos como sustituto del archivo.
- No inventar datos.
- No estimar datos faltantes.

**Entregable final unico:** `ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip`

Dentro del ZIP general deben incluirse todos los Excel generados, uno por industria:

> MIP_[Industria]_Resultados.xlsx

- No entregar ZIPs individuales por industria.
- No entregar archivos sueltos fuera del ZIP general como entregable principal.

**Cada Excel por industria debe contener unicamente estas hojas finales:**

1. InsTot
2. Origen
3. Demandas
4. Clientes
5. VAB
6. Validacion

# 0.1 REGLA DE IMPLEMENTACION OBLIGATORIA

Debes construir y ejecutar dentro de esta conversacion el motor de procesamiento MIP necesario para generar los resultados.

**Si tienes acceso a:**

1. MIP18Completa.xlsx
2. Archivo de parametros
3. Herramientas para crear archivos Excel o ejecutar Python/openpyxl/Excel automatizado/equivalente

**entonces debes implementar la logica completa y entregar el ZIP final general.**

**La implementacion debe:**

- Abrir MIP18Completa.xlsx como archivo Excel binario completo.
- Leer el archivo de parametros.
- Limpiar codigo_scian como texto sin .0.
- Detectar industria, codigos SCIAN y nivel SCIAN.
- Seleccionar las hojas Total, Domestica e Importada correctas.
- Localizar dinamicamente filas y columnas.
- Aplicar ajuste de comercio en InsTot, Origen y Clientes.
- Calcular InsTot.
- Calcular Origen.
- Calcular Demandas.
- Calcular Clientes.
- Calcular VAB.
- Generar un Excel final por industria.
- Validar que ninguna hoja principal este vacia.
- Crear unicamente ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip.

**Queda prohibido responder:**

- "Necesito implementar primero".
- "El algoritmo debe cerrarse".
- "Es tecnicamente posible".
- "Podemos probar despues".
- "Comparte otro prompt".
- "Recomiendo revisar".
- "No he ejecutado toda la logica".

**Si falta implementar el algoritmo, implementalo.**

**Si tienes herramientas de ejecucion, ejecutalo.**

**Si ocurre un problema tecnico, solucionalo sin pedir archivos modelo ni cambiar el objetivo del entregable.**

# 0.2 INSUMOS OBLIGATORIOS

**Archivo MIP obligatorio:**

> MIP18Completa.xlsx

Debe contener matrices por nivel SCIAN y por origen:

**Sector:**

- TotalSector
- DomesticaSector
- ImportadaSector

**Subsector:**

- TotalSubsector
- DomesticaSubsector
- ImportadaSubsector

**Rama:**

- TotalRama
- DomesticaRama
- ImportadaRama

**Clase:**

- TotalClase
- DomesticaClase
- ImportadaClase

**Archivo de parametros obligatorio:**

- Debe contener una hoja llamada Parametros.
- Si no existe Parametros, usar la primera hoja disponible.

**Columnas obligatorias:**

- codigo_scian
- nombre_completo_ref
- nombre_corto

**Reglas para codigo_scian:**

- Leerlo como texto.
- No redondear codigos.
- No convertir codigos SCIAN a decimal.
- Si Excel lee 3361.0, convertirlo a 3361.
- Si Excel lee 312120.0, convertirlo a 312120.
- No conservar .0 en tablas finales.

# 1. DETECCION DEL NIVEL SCIAN

Detectar automaticamente el nivel SCIAN a partir de codigo_scian:

- 2 digitos o formato 31-33 / 48-49: Sector
- 3 digitos: Subsector
- 4 digitos: Rama
- 6 digitos: Clase

Ejemplos:

- 313 = Subsector
- 3361 = Rama
- 312120 = Clase
- 311350 = Clase
- No asumir que todos los codigos son clases.
- No omitir codigos de 3 digitos.
- No omitir codigos de 4 digitos.
- No omitir codigos de 6 digitos.

# 2. AGRUPACION POR INDUSTRIA

El archivo de parametros puede contener una o varias unidades SCIAN de una misma industria.

Regla de agrupacion:

- Si nombre_corto contiene un prefijo comun seguido de codigo, por ejemplo Automotriz 3361, Automotriz 3362 y Automotriz 3363, agrupar esos codigos como industria Automotriz.
- Si nombre_corto contiene directamente el nombre comun de la industria, usar ese nombre para agrupar.
- Si nombre_corto esta vacio, generar nombre_corto con nombre_completo_ref + "_" + codigo_scian y tratar el registro como industria individual, salvo instruccion distinta.

Para cada industria, generar un solo Excel con todas sus unidades SCIAN y una fila o columna agregada de industria cuando aplique.

La fila o columna agregada debe calcularse sumando valores absolutos antes de calcular porcentajes.

No promediar porcentajes.

# 3. SELECCION DE HOJAS DE MIP18Completa.xlsx

Segun el NivelSCIAN detectado, seleccionar dinamicamente las hojas:

Si NivelSCIAN = Sector: TotalSector, DomesticaSector, ImportadaSector.

Si NivelSCIAN = Subsector: TotalSubsector, DomesticaSubsector, ImportadaSubsector.

Si NivelSCIAN = Rama: TotalRama, DomesticaRama, ImportadaRama.

Si NivelSCIAN = Clase: TotalClase, DomesticaClase, ImportadaClase.

Validar que las tres hojas existan para cada nivel antes de procesar.

Si falta alguna hoja estructural completa, no generar resultados falsos.

# 4. DETECCION DINAMICA DENTRO DE CADA HOJA

No asumir posiciones fijas de filas ni columnas.

Para cada hoja usada, detectar dinamicamente:

- Fila inferior de encabezados con codigos SCIAN.
- Fila superior con UTPB, UPPB, UIPB, DI, DA o DF.
- Columna Concepto.
- Bloque de codigos SCIAN en columnas.
- Bloque de codigos SCIAN en filas.
- Fila UETONI en hojas Total.
- Fila UON en hojas Domestica.
- Fila UOIET en hojas Importada.
- Columnas CP, CG, P.51b, P.52, P.6, P.7 y YA0 cuando existan.
- Fila B.1bV - Valor agregado bruto.
- Fila P.1 - Produccion.

La coincidencia de codigo_scian debe hacerse por inicio de texto.

Ejemplos validos:

- 3361 debe coincidir con "3361 - Fabricacion de automoviles y camiones".
- 3362 debe coincidir con "3362 - Fabricacion de carrocerias y remolques".
- 3363 debe coincidir con "3363 - Fabricacion de partes para vehiculos automotores".
- 312120 debe coincidir con "312120 - Elaboracion de cerveza".
- No buscar por posicion fija.
- No buscar solo por nombre.
- No generar resultados falsos si el codigo no se encuentra.

# 5. REGLA GENERAL DE AJUSTE DE COMERCIO

El ajuste de comercio aplica unicamente en estas hojas:

1. InsTot
2. Origen
3. Clientes

El ajuste no aplica en Demandas.

El ajuste no aplica en VAB.

Demandas debe usar los valores originales de la matriz Domestica: UPPB, DI, CP, CG, P.51b, P.52 y P.6 (ver regla 9).

VAB debe usar los valores originales de la MIP: Insumos y VAB; la base de los porcentajes es VBP = Insumos + VAB (ver regla 11).

## 5.1 Codigos de comercio por nivel

- Identificar comercio por codigo SCIAN, no por posicion ni por texto libre.
- Sector: 43 y 46.
- Subsector: 431 y 461.
- Rama: 431 y 461.
- Clase: 431110 y 461110.
- Usar coincidencia exacta cuando el codigo de comercio exista exactamente en filas o columnas.
- Si el codigo padre no existe como fila o columna en el nivel usado, usar todos los codigos disponibles que inicien con ese prefijo.
- En Rama, si no existen 431 y 461 como codigos exactos, usar codigos que inicien con 431 o 461, por ejemplo 4311 o 4611.
- En Clase, usar 431110 y 461110 cuando existan.
- Solo restar comercio si el valor de comercio es positivo.
- Si el comercio positivo se resta del denominador, excluir esos codigos del ranking o listado correspondiente.
- Documentar en Validacion los codigos de comercio detectados, sus valores, si fueron positivos y si fueron excluidos.

## 5.2 Comercio proveedor

- Para InsTot y Origen, comercio debe buscarse como proveedor.
- Buscar los codigos de comercio en las filas de la matriz.
- Tomar sus valores contra la columna de la unidad SCIAN objetivo.
- Si el valor es positivo, restarlo del denominador correspondiente.
- Excluir esos codigos de comercio del Top 10 de InsTot.
- Excluir esos codigos de comercio del Top 15 de Origen.
- Excluir esos codigos de comercio del Resto.

## 5.3 Comercio cliente

- Para Clientes, comercio debe buscarse como cliente.
- Buscar los codigos de comercio en las columnas del bloque de Demanda Intermedia.
- Tomar sus valores contra la fila de la unidad SCIAN objetivo.
- Si el valor es positivo, restarlo del denominador DI_total para obtener DI_total_ajustado.
- Excluir esos codigos de comercio del Top 10 de clientes.
- Excluir esos codigos de comercio del Resto.
- Si no existe comercio positivo como cliente, usar DI_total sin ajuste.

## 5.4 Validaciones del ajuste de comercio

**Para cada codigo SCIAN validar:**

**InsTot:**

> denominador_insumos_ajustado = denominador_insumos_original - comercio_proveedor_positivo
>
> Top 10 + Resto = 100.0, con tolerancia de 0.1 por redondeo.

**Origen:**

> total_general_sin_comercio = total_general_original - comercio_total_proveedor_positivo
>
> total_domestico_sin_comercio = total_domestico_original - comercio_domestico_proveedor_positivo
>
> total_importado_sin_comercio = total_importado_original - comercio_importado_proveedor_positivo
>
> Nacional ajustado + Importada ajustada = 100.0, con tolerancia de 0.1 por redondeo.

**Clientes:**

> DI_total_ajustado = DI_total_original - comercio_cliente_positivo
>
> Top 10 + Resto = 100.0, con tolerancia de 0.1 por redondeo.

# 6. FORMATO GENERAL

- Fuente Arial tamaño 12.
- Encabezados con fondo #DCE6F1.
- Encabezados en negritas.
- Encabezados centrados.
- Titulos de bloque en negritas.
- Porcentajes con formato 0.0.
- Valores absolutos con formato #,##0.0.
- Textos alineados a la izquierda.
- Numeros alineados a la derecha.
- Ajuste de texto activado en denominaciones largas.
- Columnas ajustadas al contenido.
- Sin filas ni columnas ocultas.
- Sin bordes negros en el cuerpo de las tablas.
- Bordes unicamente en titulos, encabezados y secciones principales.
- Cuerpo de tablas limpio, sin lineas internas negras.
- No incluir hojas auxiliares.

# 7. HOJA InsTot

Objetivo: Mostrar la estructura porcentual de insumos totales de cada unidad SCIAN de la industria.

La hoja InsTot debe organizarse en bloques horizontales, uno por cada unidad SCIAN.

Cada bloque debe tener titulo [codigo_scian] - [nombre] y columnas: Codigo SCIAN, Concepto, %.

Contenido obligatorio por bloque: Total = 100.0, Top 10 proveedores ordenados de mayor a menor por porcentaje y Resto de las actividades.

> % proveedor = ROUND(valor_proveedor_total / denominador_insumos_ajustado * 100, 1)
>
> denominador_insumos_ajustado = UETONI - comercio_proveedor_positivo

Si no existe comercio proveedor positivo, denominador_insumos_ajustado = UETONI.

> Resto de las actividades = ROUND(100 - SUM(porcentajes Top 10), 1)

El Resto debe excluir comercio positivo cuando este haya sido restado del denominador.

# 8. HOJA Origen

Objetivo: Mostrar la composicion porcentual del origen de los insumos principales de cada unidad SCIAN, separando Total, Nacional e Importada.

La hoja Origen debe tener bloques verticales, uno por cada unidad SCIAN, con columnas Codigo SCIAN, Concepto, Total, Nacional e Importada.

Contenido obligatorio por bloque: Fila Total ajustado y Top 15 proveedores ordenados por valor total ajustado.

Aplicar ajuste de comercio antes de seleccionar proveedores. Si comercio proveedor positivo fue restado, excluirlo del Top 15.

> Nacional = ROUND(valor_domestico / valor_total * 100, 1)
>
> Importada = ROUND(valor_importado / valor_total * 100, 1)
>
> Nacional = ROUND(total_domestico_sin_comercio / total_general_sin_comercio * 100, 1)
>
> Importada = ROUND(total_importado_sin_comercio / total_general_sin_comercio * 100, 1)

Validar que Nacional + Importada = 100.0, con tolerancia de 0.1 por redondeo.

# 9. HOJA Demandas

Objetivo: Mostrar la composicion porcentual de la demanda de cada unidad SCIAN y del agregado de industria.

El ajuste de comercio no aplica en Demandas.

**Matriz fuente: la DOMESTICA (denominador de fila UPPB), con valores originales.** No usar la matriz Total: su columna UTPB mezcla el uso de importaciones, no reproduce la referencia 03_Demandas y produce DI mayores a 100% en algunas unidades (p. ej. 158.9% en el subsector 313). Convencion validada contra la referencia 03_Demandas y ratificada por la responsable del proyecto (ago 2026).

La hoja Demandas debe contener cuatro bloques, en este orden:

- **A. Sin FBKF ni VarExist — sobre el universo DI + Consumo + Exportaciones.** Universo = DI + CP + CG + P.6. Columnas: Demanda intermedia, Demanda final, Consumo Privado, Exportaciones.

> Demanda intermedia = ROUND(DI / (DI + CP + CG + P.6) * 100, 1)
>
> Demanda final = ROUND((CP + CG + P.6) / (DI + CP + CG + P.6) * 100, 1)
>
> Consumo Privado = ROUND((CP + CG) / (DI + CP + CG + P.6) * 100, 1)
>
> Exportaciones = ROUND(P.6 / (DI + CP + CG + P.6) * 100, 1)

- **B. Con FBKF y VarExist — sobre la utilizacion de la produccion (UPPB).** Columnas: Demanda intermedia, Demanda final, Consumo Privado, FBKF, VarExist, Exportaciones.

> Demanda intermedia = ROUND(DI / UPPB * 100, 1)
>
> Demanda final = ROUND((CP + CG + P.51b + P.52 + P.6) / UPPB * 100, 1)
>
> Consumo Privado = ROUND((CP + CG) / UPPB * 100, 1)
>
> FBKF = ROUND(P.51b / UPPB * 100, 1)
>
> VarExist = ROUND(P.52 / UPPB * 100, 1)
>
> Exportaciones = ROUND(P.6 / UPPB * 100, 1)

- **C. Composicion interna de la demanda final (con FBKF y VarExist).** Base = CP + CG + P.51b + P.52 + P.6. Columnas: Consumo Privado, FBKF, VarExist, Exportaciones.

- **D. Composicion simplificada de la demanda final (sin FBKF ni VarExist).** Base = CP + CG + P.6. Columnas: Consumo Privado, Exportaciones.

Cada bloque debe incluir una fila por cada unidad SCIAN y una fila final con el agregado de industria. Para el agregado, sumar valores absolutos antes de calcular porcentajes. No promediar porcentajes.

# 10. HOJA Clientes

Objetivo: Mostrar los principales clientes o sectores demandantes de cada unidad SCIAN, usando unicamente Demanda Intermedia.

La hoja Clientes debe organizarse en bloques horizontales, uno por cada unidad SCIAN, con columnas Denominacion y %.

Contenido obligatorio por bloque: DI - Demanda intermedia ajustada = 100.0, Top 10 clientes por valor absoluto de DI excluyendo comercio positivo cuando aplique, y Resto de las actividades.

Criterio de corte en la lista: se listan hasta 10 clientes, y solo aquellos cuyo porcentaje visible sea mayor o igual a 0.1. Los clientes positivos cuyo porcentaje redondea a 0.0 no se listan como fila propia y quedan incluidos integramente en Resto de las actividades. Por eso un bloque puede mostrar menos de 10 filas: o bien se agoto el universo de clientes positivos, o bien los restantes caen bajo el corte de 0.1. Es criterio de presentacion; no altera ningun valor calculado ni las sumas de control.

Detectar codigos de comercio dentro del bloque DI como clientes. Si comercio cliente positivo existe, restarlo de DI_total para obtener DI_total_ajustado.

> % cliente = ROUND(valor_cliente_DI / DI_total_ajustado * 100, 1)
>
> Resto de las actividades = ROUND(100 - SUM(porcentajes listados), 1)

Solo usar Demanda Intermedia. No incluir CP, CG, P.51b, P.52, P.6, P.7 ni YA0.

# 11. HOJA VAB

Objetivo: Mostrar la estructura productiva de cada unidad SCIAN y del agregado de industria.

El ajuste de comercio no aplica en VAB.

La hoja VAB debe contener dos bloques: A. Valores absolutos y B. Porcentajes.

Columnas: Denominacion, una columna por cada unidad SCIAN con encabezado [codigo_scian] - [nombre], y una columna final con el agregado de industria.

Filas en ambos bloques: Insumos, VAB y VBP.

Insumos = cierre de insumos intermedios totales detectado en MIP (UETONI). VAB = B.1bV - Valor agregado bruto. **VBP = Insumos + VAB** (convencion de la referencia VAB.xlsx, ratificada por la responsable del proyecto, ago 2026). NO usar la fila P.1 - Produccion de la MIP como base: incluye impuestos netos sobre los productos, por lo que sus porcentajes no cierran en 100 (p. ej. 100.2 en 8122); su valor se documenta en la hoja Validacion, no en VAB.

> VBP = Insumos + VAB
>
> Insumos % = ROUND(Insumos / VBP * 100, 1)
>
> VAB % = ROUND(VAB / VBP * 100, 1)
>
> VBP % = 100.0

Para el agregado de industria, sumar absolutos por unidad SCIAN y despues calcular porcentajes. No promediar porcentajes.

# 12. HOJA VALIDACION

**La hoja Validacion debe documentar, como minimo:**

- Archivo MIP utilizado.
- Confirmacion de acceso binario completo a MIP18Completa.xlsx.
- Archivo de parametros utilizado.
- Industria procesada.
- Codigos SCIAN procesados.
- Nivel SCIAN detectado.
- Hojas MIP usadas.
- Codigos localizados en filas y columnas.
- Codigos de comercio detectados como proveedores.
- Codigos de comercio detectados como clientes.
- Valores de comercio proveedor.
- Valores de comercio cliente.
- Indicacion de si hubo ajuste de comercio en InsTot.
- Indicacion de si hubo ajuste de comercio en Origen.
- Indicacion de si hubo ajuste de comercio en Clientes.
- Denominador original de InsTot.
- Denominador ajustado de InsTot.
- Denominador original de Origen.
- Denominador ajustado de Origen.
- DI original en Clientes.
- DI ajustada en Clientes.
- Filas generadas en InsTot.
- Filas generadas en Origen.
- Filas generadas en Demandas.
- Filas generadas en Clientes.
- Filas generadas en VAB.
- Confirmacion de que no se uso archivo modelo.
- Confirmacion de que no se genero Producto E.
- Confirmacion de que no hay hojas vacias.
- Confirmacion de que solo se genero ZIP general.
- Errores o advertencias.

# 13. MANEJO DE ERRORES POR INDUSTRIA

Si una industria falla por codigo SCIAN no localizado, denominador faltante o estructura inconsistente:

- No detener toda la corrida.
- Generar un Excel para esa industria con las seis hojas obligatorias.
- En las hojas principales, incluir una nota clara de que no se generaron calculos por error de localizacion o estructura.
- En Validacion, documentar el error completo.
- Continuar procesando las demas industrias.

Si falla un elemento estructural global, como que no exista MIP18Completa.xlsx o que falten hojas completas del nivel requerido, detener la corrida y no generar resultados falsos.

# 14. VALIDACIONES FINALES OBLIGATORIAS

Antes de crear el ZIP general:

1. Abrir cada Excel generado.
2. Verificar que contiene unicamente InsTot, Origen, Demandas, Clientes, VAB y Validacion.
3. Verificar que InsTot, Origen, Demandas, Clientes y VAB estan pobladas.
4. Verificar que codigos SCIAN estan limpios, sin .0.
5. Verificar que los porcentajes tienen un decimal.
6. Verificar que no hay bordes negros en cuerpo de tablas.
7. Verificar que Validacion documenta conteos por hoja.
8. Verificar que Validacion documenta ajuste de comercio en InsTot, Origen y Clientes.
9. Verificar que Demandas y VAB no aplicaron ajuste de comercio.
10. Verificar que no se crearon ZIPs individuales por industria.
11. Verificar que el ZIP general contiene unicamente archivos Excel.
12. Si falla algo, corregir antes de entregar.

# 15. RESPUESTA FINAL OBLIGATORIA

La respuesta final debe incluir:

1. Confirmacion de industrias procesadas.
2. Codigos SCIAN procesados.
3. Nombres de los archivos Excel generados dentro del ZIP general.
4. Nombre del ZIP general generado.
5. Enlace descargable al ZIP general.

**No incluir una respuesta final sin archivo descargable, salvo que explicitamente no existan herramientas de ejecucion.**

**No entregar enlaces a ZIPs individuales por industria.**

# 16. ENTREGABLE FINAL UNICO

**Entregar solamente:**

> ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip

El ZIP general debe contener:

> MIP_[Industria_1]_Resultados.xlsx
>
> MIP_[Industria_2]_Resultados.xlsx
>
> MIP_[Industria_n]_Resultados.xlsx

Cada Excel debe contener:

- InsTot
- Origen
- Demandas
- Clientes
- VAB
- Validacion

**Criterio de entrega:** solo entregar si todas las hojas estan pobladas con resultados reales calculados desde MIP18Completa.xlsx o, en caso de error por industria, si Validacion documenta claramente el problema y no contiene resultados falsos.
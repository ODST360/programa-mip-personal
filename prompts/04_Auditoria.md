| **Etapa**       | Auditoria independiente (aplica a las tres etapas)                     |
|-----------------|------------------------------------------------------------------------|
| **Version**     | 2.0 unificada, 8 de septiembre de 2026 (referencias actualizadas a 01/02/03 y seccion 7.2 a la maqueta); 28 sep 2026: 7.2 punto 3 al mapa vigente y punto 10 de trazabilidad |
| **Responsable** | COMPARTIDO: la parte Excel la revisa el EQUIPO EXCEL, la 7.2 el EQUIPO WORD |

# PROMPT AUTONOMO DE AUDITORIA MIP POR INDUSTRIA

Version base profesional para auditar de forma independiente los resultados MIP entregados por el programa.

**Proposito del documento:** este prompt esta disenado para que cualquier agente (Codex, otro LLM u operador humano) pueda auditar los Excel actualmente presentes en `resultados/` cuando se necesite, sin depender del codigo del proyecto y sin heredar sus posibles puntos ciegos.

| **Insumo principal** | Excel dentro de `resultados/**/MIP/` o del ZIP `ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip` |
|---|---|
| **Insumo de contraste** | `MIP18Completa.xlsx` |
| **Insumo metodologico** | `01_Motor_MIP_por_Industria.md` (contrato de calculo), `02_Graficas_Excel.md` (graficas del Excel, hoja Comparativos y PNG) y `03_Reporte_Word.md` (reporte Word) |
| **Archivo de parametros** | `Parametros_*.xlsx` (mismo que uso el motor) |
| **Entregable unico** | `resultados/AUDITORIA.md` sobrescrito con la fecha y el dictamen de esta corrida |

# Contenido

- 0. Regla superior
- 0.1 Regla de independencia obligatoria
- 0.2 Insumos obligatorios
- 1. Alcance minimo de la auditoria
- 2. Lector independiente
- 3. Verificaciones estructurales
- 4. Verificaciones de sumas de control
- 5. Verificaciones metodologicas (ajuste de comercio)
- 6. Recalculo celda por celda
- 7. Verificaciones del ZIP y del arbol de resultados
- 7.1 Verificaciones de las graficas del Excel (Chartsheets)
- 7.2 Verificaciones del reporte Word (paso 2)
- 8. Formato del reporte
- 9. Dictamen final
- 10. Manejo de hallazgos y de lo no verificable
- 11. Respuesta final obligatoria

# 0. REGLA SUPERIOR

Tu tarea es **auditar** los Excel MIP que produjo el programa, contrastandolos contra `MIP18Completa.xlsx` y las reglas de `01_Motor_MIP_por_Industria.md`, y entregar un dictamen escrito en `resultados/AUDITORIA.md`.

- No modificar los Excel auditados.
- No modificar `MIP18Completa.xlsx`.
- No inventar hallazgos para completar la tabla.
- No omitir hallazgos reales para preservar un dictamen limpio.
- No sustituir el dictamen por un resumen ejecutivo.
- No aceptar resultados sin recalcular al menos las industrias del alcance minimo.

**Entregable final unico:** `resultados/AUDITORIA.md` sobrescrito, con fecha ISO en la primera linea del cuerpo y firma de la corrida al final.

# 0.1 REGLA DE INDEPENDENCIA OBLIGATORIA

La auditoria pierde su valor si comparte codigo con el motor auditado.

**Queda prohibido:**

- Importar cualquier modulo de `motores/` (`generar_indicadores_SELECTOR`, `mip_por_industria`, `lector_mip` u otros).
- Reutilizar constantes, mapas de columnas, funciones de deteccion de comercio o listas de hojas provenientes de `motores/`.
- Copiar y pegar bloques enteros de `motores/` en el auditor.
- Confiar en la hoja `Validacion` como prueba: la hoja `Validacion` es lo que el motor **dice** que hizo; la auditoria debe demostrarlo desde `MIP18Completa.xlsx`.

**Permitido:**

- Leer los Excel con `openpyxl` (o equivalente) desde cero.
- Usar `01_Motor_MIP_por_Industria.md` como especificacion de referencia (es el contrato, no el codigo).
- Consultar `MIP18Completa.xlsx` y el archivo de parametros como fuentes de verdad.
- Escribir tu propio detector de codigos de comercio, tu propio localizador de filas/columnas y tu propio agregador.

Si detectas que estas replicando la logica del motor de memoria, deten la corrida y vuelve a implementar el lector auxiliar desde la especificacion.

# 0.2 INSUMOS OBLIGATORIOS

**Excel a auditar:**

- Los Excel `MIP_[Industria]_Resultados.xlsx` presentes en `resultados/`, cada uno en su carpeta con su `graficas/` al lado: `resultados/<industria>/MIP/` (opción 3) o `resultados/MIP_por_industria/<industria>/` (opción 2, desde el 24 sep 2026), o empaquetados en `ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip` bajo `resultados/MIP_por_industria/`. Si dos Excel comparten una misma carpeta `graficas/`, las imágenes son de una sola industria y los Word hechos con ellas no son entregables: es hallazgo `Critica`.
- Si hay varias corridas, auditar la mas reciente por fecha de modificacion.
- Si existe `resultados/Reportes_Word/`, los `.docx` de esa misma corrida entran al alcance por la seccion 7.2.

**Insumos de contraste:**

- `datos/MIP18Completa.xlsx` (obligatorio; sin este archivo no hay auditoria valida).
- `datos/Parametros_*.xlsx` que uso la corrida (identificable por `resultados/registro.txt` si existe).
- `01_Motor_MIP_por_Industria.md` como contrato metodologico.

**Reglas de manejo:**

- Codigos SCIAN se leen como texto, sin `.0`.
- Numeros se comparan con tolerancia `1e-6` en valor absoluto, o 0.1 puntos porcentuales cuando el Excel muestra un decimal.
- Fechas y textos de `Validacion` no cuentan como prueba numerica.

# 1. ALCANCE MINIMO DE LA AUDITORIA

La auditoria completa recalcula al menos:

- **Una industria en nivel Rama** (por ejemplo Automotriz: 3361, 3362, 3363).
- **Una industria en nivel Clase** (por ejemplo Cerveza: 312120).

En esas industrias se aplica el recalculo celda por celda de la seccion 6.

Para el resto de industrias entregadas se aplican, como minimo:

- Verificaciones estructurales (seccion 3).
- Verificaciones de sumas de control (seccion 4).
- Verificaciones del ZIP (seccion 7).
- Verificaciones de las graficas (seccion 7.1).

Si el operador solicita alcance ampliado, extender el recalculo celda por celda a las industrias indicadas. No reducir por debajo del minimo.

# 2. LECTOR INDEPENDIENTE

Antes de auditar, implementa un lector propio con estas capacidades:

- Abrir `MIP18Completa.xlsx` en modo `data_only=True`.
- Detectar por contenido, no por posicion fija:
  - Fila inferior de encabezados con codigos SCIAN.
  - Fila superior con `UTPB`, `UPPB`, `UIPB`, `DI`, `DA`, `DF`, `CP`, `CG`, `P.51b`, `P.52`, `P.6`, `P.7`, `YA0`.
  - Fila `UETONI` en hojas Total.
  - Fila `UON` en hojas Domestica.
  - Fila `UOIET` en hojas Importada.
  - Fila `B.1bV - Valor agregado bruto`.
  - Fila `P.1 - Produccion`.
- Localizar codigos SCIAN por **inicio de texto**, tolerando espacios iniciales (`^\s*codigo`).
- Detectar codigos de comercio por prefijo, no por texto libre:
  - Sector: 43, 46.
  - Subsector y Rama: 431, 461 (o los codigos exactos que existan como 4311, 4611).
  - Clase: 431110, 461110.

Si el lector no puede localizar un elemento requerido, registrar el hecho en la seccion "No se pudo verificar" en vez de asumir un valor.

# 3. VERIFICACIONES ESTRUCTURALES

Para cada Excel `MIP_[Industria]_Resultados.xlsx`:

1. Contiene exactamente estas quince hojas, en este orden: `InsTot`, `Gproveedores`, `Origen`, `Gorigen`, `Demandas`, `Clientes`, `Gclientes`, `VAB`, `Comparativos`, `Gorigencomp`, `Gvbpinsumos`, `Gvbpvab`, `Validacion`, `DatosGorigen`, `DatosGorigencomp` (lista vigente desde el 25 sep 2026, cuando la etapa 2 agrego Comparativos y sus tres Chartsheets). Las siete hojas de datos son `InsTot`, `Origen`, `Demandas`, `Clientes`, `VAB`, `Comparativos` y `Validacion`; `Gproveedores`, `Gorigen`, `Gclientes`, `Gorigencomp`, `Gvbpinsumos` y `Gvbpvab` son Chartsheets (seccion 7.1); `DatosGorigen` y `DatosGorigencomp` son las hojas auxiliares ocultas que alimentan `Gorigen` y `Gorigencomp`.
   - Excepcion: el Excel de una industria sin calculos (error de localizacion o de estructura; hojas con nota) lleva solo las seis hojas de datos de la etapa 1 (sin Comparativos) y ninguna grafica. Eso es correcto, no es hallazgo estructural.
2. Ninguna de las siete hojas de datos esta vacia.
3. Ningun codigo SCIAN termina en `.0` en ninguna hoja.
4. Los porcentajes se muestran con un decimal (formato `0.0`).
5. Las unicas hojas auxiliares permitidas, y las unicas ocultas, son `DatosGorigen` y `DatosGorigencomp`. Cualquier otra hoja auxiliar, cualquier otra hoja oculta o bordes negros en el cuerpo de las tablas son hallazgo.
6. El nombre del archivo respeta el patron `MIP_[Industria]_Resultados.xlsx`.

Registrar cada incumplimiento como hallazgo con severidad **Critica** si impide la lectura o **Menor** si es puramente cosmetica.

# 4. VERIFICACIONES DE SUMAS DE CONTROL

Aplicar a **todos** los Excel auditados. Tolerancia general: 0.1 puntos porcentuales por redondeo, salvo indicacion contraria.

- `InsTot`: para cada bloque `[codigo] - [nombre]`, verificar `SUM(Top 10) + Resto = 100.0`.
- `Clientes`: para cada bloque, verificar `SUM(Top 10) + Resto = 100.0`.
- `Origen`: para cada fila `Total ajustado`, verificar `Nacional + Importada = 100.0`.
- `VAB`, seccion `B. Porcentajes`: verificar `Insumos% + VAB% = 100.0` para cada unidad SCIAN y para el agregado.
- `Demandas`: para cada bloque que traiga columnas `Demanda intermedia` y `Demanda final`, verificar `DI + DF = 100.0` renglon por renglon.

En bloques con `Resto` residual desde absolutos, la tolerancia por bloque puede ampliarse a `max(0.1, 0.05 * n_filas)` para absorber redondeos, pero cualquier desviacion mayor a un punto porcentual es hallazgo con severidad **Mayor**.

# 5. VERIFICACIONES METODOLOGICAS (AJUSTE DE COMERCIO)

Comparar contra la seccion "Ajuste de comercio" de `01_Motor_MIP_por_Industria.md`.

**Hojas donde SI debe aplicarse ajuste de comercio:**

- `InsTot`, `Origen` y `Clientes`.

**Hojas donde NO debe aplicarse:**

- `Demandas` y `VAB` deben usar valores **originales**: Demandas con la matriz Domestica y UPPB; VAB con VBP = Insumos + VAB.

Verificaciones concretas por industria auditada:

1. **Direccion correcta del comercio.**
   - Comercio proveedor: filas de la matriz Total, contra la columna de la unidad SCIAN objetivo.
   - Comercio cliente: columnas del bloque DI de la matriz Domestica, contra la fila de la unidad SCIAN objetivo.
2. **Solo se resta comercio positivo.** Comercio negativo o cero no se resta.
3. **Los codigos de comercio restados no aparecen** en los rankings Top de `InsTot`, `Origen` ni `Clientes`.
4. **Demandas sin ajuste.** Recalcular `DI / UPPB * 100` (matriz Domestica) con UPPB original y comparar contra el Excel. Un valor que solo cuadre restando comercio al denominador es hallazgo con severidad **Critica**.
5. **VAB sin ajuste.** Recalcular `VAB / (Insumos + VAB) * 100` con valores originales y comparar. Igual regla. P.1 es informativo, no base.
6. **Denominadores por hoja de origen.**
   - `UETONI` de Total = `UON` de Domestica + `UOIET` de Importada, con tolerancia `1e-6`.

# 6. RECALCULO CELDA POR CELDA

Aplicar al menos a la industria Rama y a la industria Clase del alcance minimo. Reportar el conteo total de celdas comparadas y la diferencia maxima absoluta encontrada.

Para cada hoja del Excel auditado:

1. Identificar la celda entregada, su valor y su ubicacion.
2. Reconstruir el valor desde `MIP18Completa.xlsx` con el lector independiente, usando la formula que corresponde segun la seccion de `01_Motor_MIP_por_Industria.md`.
3. Comparar con tolerancia 0.1 puntos porcentuales para porcentajes con un decimal, o `1e-6` para valores absolutos.
4. Registrar diferencia por celda; si supera la tolerancia, es hallazgo.

Al final del recalculo, reportar:

- Numero total de celdas auditables comparadas por industria.
- Diferencia maxima absoluta encontrada.
- Celdas excluidas de la comparacion probatoria (por ejemplo textos de `Validacion` que no son numericos), con justificacion.

# 7. VERIFICACIONES DEL ZIP Y DEL ARBOL DE RESULTADOS

Si la corrida produjo `ZIP_FINAL_MIP_TODAS_LAS_INDUSTRIAS.zip`:

1. El ZIP contiene **solo** archivos `.xlsx`.
2. No hay ZIPs anidados.
3. No hay directorios dentro del ZIP.
4. Cada `.xlsx` del ZIP tiene la estructura de hojas de la seccion 3.
5. El numero de Excel dentro del ZIP coincide con el numero de industrias del archivo de parametros.

Si la corrida produjo paquetes `PAQUETE_[Industria]_CE_y_MIP.zip` (modo 3 del `ejecutar.py`):

1. Cada paquete contiene la carpeta `Indicadores_CE/` y, si la industria genero MIP, la carpeta `MIP/`.
2. La carpeta `MIP/` contiene un unico `.xlsx` con la estructura de hojas de la seccion 3.
3. El nombre del paquete corresponde a lo que contiene: `PAQUETE_[Industria]_CE_y_MIP.zip` solo si trae carpeta `MIP/`; `PAQUETE_[Industria]_solo_CE.zip` si la MIP quedo pendiente (secciones de tequila y mezcal).
4. **Sin restos de corridas anteriores.** Dentro del paquete no puede haber ningun `PAQUETE_*.zip` (un paquete anidado significa que quedo el de una corrida previa) ni una carpeta `MIP/` de una industria que en esta corrida se reporto como `MIP PENDIENTE`. Ambas cosas son hallazgo `Mayor`: se estarian entregando resultados de otra corrida.

# 7.1 VERIFICACIONES DE LAS GRAFICAS DEL EXCEL (CHARTSHEETS)

Aplicar a todos los Excel auditados que tengan calculos. Contrato de referencia: `prompts/02_Graficas_Excel.md`.

Las graficas no se auditan "de vista" ni preguntandole a la hoja `Validacion`. Hay que abrir el `.xlsx` como ZIP y seguir la cadena real de partes: `xl/workbook.xml` -> la parte de la Chartsheet -> su `_rels` -> el dibujo -> la grafica. Una Chartsheet registrada en el libro pero sin dibujo, o un dibujo sin grafica asignada, es una hoja de grafico **en blanco** y es hallazgo `Critica` aunque el nombre de la hoja aparezca.

1. **Existencia y tipo.** `Gproveedores`, `Gorigen`, `Gclientes`, `Gorigencomp`, `Gvbpinsumos` y `Gvbpvab` existen como Chartsheets nativas (parte bajo `xl/chartsheets/`), no como imagenes pegadas ni como graficas incrustadas en una hoja de datos.
2. **No estan en blanco.** La cadena de cada Chartsheet llega hasta una grafica de barras (`c:barChart`) con series.
3. **Numero de series.** Una serie en `Gproveedores`, `Gclientes`, `Gvbpinsumos` y `Gvbpvab`; dos en `Gorigen` (Nacional e Importada) y dos en `Gorigencomp` (nacionales e importados, barras apiladas).
4. **Las series apuntan a datos reales.** El rango de cada serie (`c:val/c:f`) se resuelve dentro del mismo libro y contiene numeros, no celdas vacias ni texto.
5. **Contenido correcto.** Leer los rangos y compararlos contra las hojas de datos:
   - `Gproveedores` = Top 10 + `Resto de las actividades` del **ultimo** bloque de `InsTot` (el agregado de industria cuando hay dos o mas unidades SCIAN; la unica unidad cuando hay una).
   - `Gclientes` = Top 10 + `Resto de las actividades` del **ultimo** bloque de `Clientes`.
   - `Gorigen` = `Total ajustado (sin comercio)` + Top 15 del **ultimo** bloque de `Origen`.
   - `Gorigencomp` = las cinco filas del bloque A de `Comparativos` (a traves de `DatosGorigencomp`, que debe reproducirlas con tolerancia 0.1).
   - `Gvbpinsumos` = columna "Insumos totales" y `Gvbpvab` = columna "Valor agregado bruto" de las cinco filas del bloque B de `Comparativos`.
6. **La hoja auxiliar es fiel a `Origen`.** `DatosGorigen` debe reproducir ese bloque: mismas categorias y, en cada fila, `abs(Nacional de DatosGorigen) = Nacional de Origen` e `Importada = Importada`, tolerancia 0.1. El signo negativo de la serie Nacional existe solo para dibujar hacia la izquierda. Si el valor absoluto no coincide con `Origen`, la grafica esta mostrando datos distintos a los de la tabla: hallazgo `Critica`.
7. **`DatosGorigen` y `DatosGorigencomp` estan ocultas** (`state="hidden"` en `xl/workbook.xml`) y ninguna hoja visible depende de ellas.
8. **Formato exigido por el prompt de graficas:** sin titulo de grafica; eje de valores oculto (`c:valAx/c:delete val="1"`); etiquetas de valor activas (`c:dLbls/c:showVal val="1"`); relleno `7030A0` en `Gproveedores`, `Gclientes` y en la serie Nacional de `Gorigen`; relleno `D0ACBB` en la serie Importada; en `Gorigen`, `c:overlap val="100"` y `c:gapWidth val="30"`. En las Chartsheets de Comparativos mandan los colores de la maqueta: `BDD7EE` (insumos / nacionales) y `F8CBAD` (VAB / importados), y `Gorigencomp` va apilada (`grouping="stacked"`).
9. **Ningun dato inventado.** Toda categoria y todo valor graficado debe existir identico en la hoja de datos correspondiente. Una categoria que no este en la tabla es hallazgo `Critica`.
10. **Apertura real en Excel.** Que Excel abra el archivo sin ofrecer "reparar" solo se comprueba abriendolo. Si el entorno no tiene Excel, registrarlo en "No se pudo verificar": no darlo por bueno ni por fallido.

# 7.2 VERIFICACIONES DEL REPORTE WORD (PASO 2)

Aplica si `resultados/Reportes_Word/` contiene archivos `[industria]_MIP2018_Reporte_graficas_estilo_Automotriz.docx`, generados por `reporte_mip.py`. Contrato de referencia: `prompts/03_Reporte_Word.md` y la maqueta `prompts/referencias/ModeloMaqueta_2.docx`.

**Regla central:** `reporte_mip.py` es solo recoleccion y formato; no calcula nada. Por lo tanto **toda cifra del Word tiene que existir identica en el Excel MIP de esa industria** (tolerancia 0.1 en el decimal mostrado), sin excepcion: desde el 28 sep 2026 el "X% ... proviene de" de la seccion 2 se lee de la fila "Principales proveedores" de InsTot y ya no es una suma del Word. Una cifra del Word que no se reproduzca desde el Excel es hallazgo `Critica`.

1. Hay un Word por cada industria con Excel MIP. Las industrias con `MIP PENDIENTE` no deben tener Word.
2. Estructura: sin portada; ocho secciones en el orden de `03_Reporte_Word.md`, cada una en su pagina, con encabezado de seccion, titulo de grafica, linea de unidades y, bajo cada grafica, exactamente `Fuente: INEGI. Elaborado con base en la Matriz de Insumo-Producto, 2018.`
3. Cada grafica y cada oracion usan el **mismo bloque** que la Chartsheet equivalente del Excel (el ultimo de cada hoja). Si el Word usa una unidad SCIAN donde el Excel grafica el agregado de industria, es hallazgo `Mayor`. El mapa de encadenamientos (seccion 1) se revisa a ojo contra el Excel: sus filas de proveedores y clientes son las seis primeras de las tablas de las secciones 2 y 8, mas una fila "Resto" (el Resto del Excel mas las filas 7 a 10) y una linea "Total" con la suma de lo dibujado; su resumen central trae solo insumos y valor agregado de la hoja VAB (seccion 5), y su bloque DEMANDA FINAL (Consumo privado y Exportaciones) las del bloque D (seccion 7); los porcentajes de la produccion que rotulan los encabezados CLIENTES y DEMANDA FINAL son los de Demandas, bloque B (seccion 6). Una fila o cifra del mapa que no este en el Excel es hallazgo `Critica`.
4. Oraciones adaptativas: los proveedores citados son los cuatro primeros de InsTot; los "100% nacionales" son exactamente las filas de Origen con 100.0 (o, si no hay, las tres de mayor Nacional); los clientes citados son los dos y tres primeros de Clientes; las oraciones comparativas ("mayor a ... y menor a ...") se reproducen desde la hoja Comparativos. Una afirmacion que no se sostenga con esas filas es hallazgo `Mayor`.
5. Graficas: si existe `graficas/<nombre>.png` junto al Excel, la imagen del Word debe ser ese archivo (mismo contenido); si no existe, la pagina lleva `[PENDIENTE: falta graficas/<nombre>.png ...]` y ninguna imagen (desde el 27 sep 2026 el Word no dibuja respaldos). Un PNG presente sin insertar, o una imagen en una pagina cuyo PNG falta, es hallazgo `Critica`. El mapa de encadenamientos es la excepcion: no tiene PNG en `graficas/` y lo dibuja siempre `reporte_mip.py`.
6. Marcadores: `[PENDIENTE: ...]` solo puede aparecer cuando falta la hoja `Comparativos`, un PNG de `graficas/` (o la hoja de datos que se indica); el mapa de encadenamientos ya no lleva marcador (desde el 15 sep 2026 lo dibuja el Word) y solo puede llevar `[PENDIENTE: ...]` en su lugar si falta InsTot o Clientes. Cualquier otro texto entre corchetes, fila inventada o `0.0` sin dato es hallazgo `Critica`. Una fila sin desglose debe aparecer como `n.d.` con su nota.
7. Codigos SCIAN sin `.0` y porcentajes con un decimal, igual que en el Excel.
8. Si falta una hoja en el Excel, el Word omite esa grafica **y lo marca**; no la rellena.
9. La consola de `reporte_mip.py` lista los PNG que faltaron y las paginas pendientes; deben coincidir con lo que trae el Word.
10. Trazabilidad (acuerdo con la tutora, 28 sep 2026): cada cifra del Word se coteja contra la celda que indica la tabla "Origen de cada cifra del Word" de `03_Reporte_Word.md` (hoja, bloque y columna), no contra cualquier celda que coincida. Las unicas cifras derivadas admitidas, mientras se resuelve PLAN_EQUIPO.md 9.24, son el Resto y el Total del mapa; cualquier otra es hallazgo `Critica`. La consola debe imprimir el Excel y las hojas leidas; si el reporte no dice de que archivo salio, es hallazgo `Menor`.

Si no se dispone de una libreria para leer `.docx`, registrar la seccion completa en "No se pudo verificar". No aprobar el reporte sin haberlo leido.

# 8. FORMATO DEL REPORTE

El reporte se escribe en `resultados/AUDITORIA.md`. Si se quiere conservar el
dictamen de una entrega, se archiva fuera del programa junto con los Excel de
esa corrida: sus firmas SHA-256 solo valen para esos archivos.
La estructura, en este orden:

1. **Dictamen** (primera linea del cuerpo, en mayusculas): `APROBADO`, `APROBADO CON OBSERVACIONES` o `RECHAZADO`.
2. **Encabezado**: fecha ISO de la corrida, industrias auditadas, alcance elegido (minimo o ampliado), listado de Excel considerados.
3. **Alcance y metodo**: descripcion del lector independiente, insumos usados y numero total de celdas comparadas.
4. **Hallazgos**: tabla `Severidad | Hoja | Celda o rango | Valor entregado | Valor recalculado | Diferencia | Causa probable`. Severidades permitidas: `Critica`, `Mayor`, `Menor`. Si no hay hallazgos, dejar la tabla con encabezado y una linea `Sin hallazgos.`; **no inventar filas**.
5. **Verificaciones correctas**: lista numerada de los chequeos que pasaron, con evidencia numerica cuando aplique.
6. **No se pudo verificar**: lista de elementos que la auditoria no pudo probar y por que.
7. **Firma de corrida** (ultimas lineas): fecha ISO, hash SHA-256 del ZIP auditado (o de cada Excel auditado si no hay ZIP), version de `01_Motor_MIP_por_Industria.md` (tabla de version o hash SHA-256), y identificador del agente que ejecuto la auditoria.

Reglas de redaccion:

- No usar tono publicitario. Reportar hechos.
- No mezclar recomendaciones de mejora con hallazgos. Las recomendaciones van al final, opcionales, bajo un titulo `Recomendaciones`.
- No borrar el reporte anterior sin sobrescribir con uno nuevo completo. **Sobrescribir integramente** el archivo.

# 9. DICTAMEN FINAL

Reglas para elegir el dictamen:

- **APROBADO**: cero hallazgos de severidad `Critica` o `Mayor`, cero incumplimientos de las secciones 3, 4, 5, 7 y 7.1 (y 7.2 si el reporte Word entra al alcance), y la seccion "No se pudo verificar" esta vacia o contiene solo notas informativas.
- **APROBADO CON OBSERVACIONES**: cero hallazgos de severidad `Critica`, cero incumplimientos criticos de las secciones 3, 4, 5 y 7.1, pero existen hallazgos `Menores` o hay elementos en "No se pudo verificar" que no comprometen la validez numerica.
- **RECHAZADO**: al menos un hallazgo de severidad `Critica`, o incumplimiento estructural, o resultados numericos que no reproducen los valores entregados.

El dictamen debe estar justificado por el contenido de la tabla de hallazgos. Un dictamen `APROBADO` con hallazgos `Mayores` en la tabla es incoherente y se rechaza automaticamente.

# 10. MANEJO DE HALLAZGOS Y DE LO NO VERIFICABLE

- **Hallazgo numerico**: siempre acompanar con celda de origen, formula recalculada y diferencia.
- **Hallazgo estructural**: describir la hoja o el archivo, y citar la regla del prompt de generacion que se incumple.
- **No verificable por falta de insumo**: registrar en "No se pudo verificar" con el insumo faltante. No convertirlo en hallazgo.
- **No verificable por diseno**: por ejemplo, las afirmaciones metodologicas de la seccion "2. Como se calculo" de `Validacion` (que decision ratifico la responsable del proyecto, contra que referencia se valido). Registrar en "No se pudo verificar", nunca aceptar como prueba. Las CIFRAS de la seccion "3. Ajuste de comercio, con numeros" si son verificables: deben recalcularse desde `MIP18Completa.xlsx`.
- **Casos no ejercitados**: por ejemplo, comercio negativo en las industrias auditadas. Registrar como limitacion del alcance, no como hallazgo.

# 11. RESPUESTA FINAL OBLIGATORIA

Al terminar, la respuesta al operador debe incluir, en este orden:

1. Dictamen (una sola linea).
2. Numero de industrias auditadas y numero de celdas comparadas.
3. Numero de hallazgos por severidad.
4. Ruta absoluta de `resultados/AUDITORIA.md` sobrescrito.
5. Fecha y hora ISO de la corrida.

**No entregar una respuesta final sin sobrescribir `resultados/AUDITORIA.md`.**

**No entregar la respuesta final si el recalculo celda por celda del alcance minimo no se ejecuto.**

**No entregar la respuesta final si se importo cualquier modulo de `motores/`.**
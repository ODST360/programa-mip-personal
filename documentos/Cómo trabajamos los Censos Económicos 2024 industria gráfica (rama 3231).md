# Cómo trabajamos los Censos Económicos 2024: industria gráfica (rama 3231)

Nov 27, 2026 · @Alejandro Acosta

## Para qué es esto

Esta es la guía para hacer las industrias que nos faltan con el mismo método que usamos en la industria gráfica. La sección «Paso a paso para una industria nueva» es la receta; el resto explica cada paso con la gráfica como ejemplo.

La industria gráfica en el SCIAN:

| Nivel | Código | Nombre |
| --- | --- | --- |
| Rama | 3231 | Impresión e industrias conexas |
| Clase | 323111 | Impresión de libros, periódicos y revistas |
| Clase | 323119 | Impresión de formas continuas y otros impresos |
| Clase | 323120 | Industrias conexas a la impresión |

El trabajo se hizo en dos etapas, cada una a pedido de alguien distinto:

1. **Etapa 1 (la pediste tú):** identificar qué bases de Censos sirven para la gráfica y por qué.
2. **Etapa 2 (la pidió la tutora):** un Excel con valores absolutos, fórmulas y una hoja de porcentajes listos para copiar y pegar en las gráficas de la presentación, como la de Lavanderías y tintorerías.

## Paso a paso para una industria nueva

Son 12 pasos: los primeros cinco ubican los datos, los siguientes cuatro arman el Excel y los últimos tres lo comprueban. El libro `IndustriaGrafica_3231_etapa2_final.xlsx` puede servir de molde: tiene las mismas hojas y fórmulas, y solo hay que cambiar las fuentes y los códigos.

**Ubicar los datos**

1. **Definir la industria en SCIAN:** su rama o ramas y sus clases. Confirmar con la tutora a qué nivel la quiere; en la plantilla, algunas industrias son una rama (Calzado, Cemento), otras una sola clase (Cerveza) y otras una suma de varias (Textil, Automotriz, Chocolate).
2. **Revisar si la industria ya está en `VariablesCE Requeridas_02NOV25.xlsx`.** Si está, sus cifras sirven para comparar al final. Si no, la hoja de Calzado es el formato que hay que llenar.
3. **Correr buscar\_industria.py con el código (o buscarlo a mano) en los 6 tabulados** (37, 31, 22, 80, 25 y 18) de la carpeta verificada, a nivel nacional. Anotar las filas de la rama y de cada clase.
4. **Anotar para cada tema hasta dónde llega:** ¿trae clase o solo rama? ¿Los 12 estratos o solo 4? Si aparece «Estratos Agrupados» o «99) Todos», es confidencialidad.
5. **Copiar esas filas sin cambios** a las hojas `Fuente_37`, `Fuente_31`, etc., con una columna que diga la fila de origen.

**Armar el Excel**

6. **Hojas Valores\_:** sumas con `SUMAR.SI.CONJUNTO` sobre las hojas Fuente, agrupando los 12 estratos en 6 (ver «Cómo planeamos el trabajo»).
7. **Hojas Porcentajes\_:** con los numeradores y denominadores de la tabla de «Cómo calculamos cada indicador».
8. **Plantilla y Plantilla\_Porcentajes:** en el formato de Calzado, solo con referencias a las hojas Valores\_, nunca cifras escritas.
9. **Marcar lo que falta** con `0`, `n.d.`, `n.p.` o `—` según la tabla de marcas, y agregar la fila «0 a 10» y las notas de texto donde un tema no se separa.

**Comprobar**

10. **Pasar las comprobaciones** de «Cómo validamos»: estratos = total, clases = rama, «no» + «sí» = total, temas contra el tabulado 37, 0 errores y 0 vacías.
11. **Generar la base limpia con generar\_base\_limpia.py, revisarla con armar\_variables\_ce.py, correr el motor (programa-mip) y comparar cifra por cifra** con el libro manual. Si la industria ya estaba en la plantilla, comparar también contra ella.
12. **Llenar la hoja Notas:** fuente, filas de origen, qué temas solo existen para la rama y qué se dejó como no disponible y por qué.

## Qué archivos usamos

Usamos seis tabulados de Censos Económicos 2024 (datos de 2023, nivel nacional), más la plantilla de la tutora como guía de qué columnas llenar. Todos salen de la carpeta de «archivos de censos correctos» que nos dio la tutora. Para otra industria los tabulados son los mismos; lo que cambia son las filas y el nivel que alcanza cada tema, así que esas dos columnas hay que volver a llenarlas.

| Archivo | Qué trae | Filas que usamos | Nivel que alcanza | Para qué lo usamos |
| --- | --- | --- | --- | --- |
| 37 `gennce24_02` (cuadro GENNCE24\_02) | Características principales por entidad, hasta clase y estrato de personal | 3882 a 3947 | Rama y las 3 clases, 12 estratos | Unidades, personal ocupado, mujeres y hombres, producción bruta, remuneraciones |
| 31 `forince24_01` (cuadro FORINCE24\_01) | Unidades formales e informales | 1627 a 1650 | Rama y clases, 4 estratos (0 a 10, 11 a 50, 51 a 250, 251 y más) | Unidades y personal informal, por sexo |
| 22 `discnce24_01` | Contratación de personal con discapacidad | 370 a 374 | Solo rama, 4 estratos | Discapacidad |
| 80 `ticsnce24_01` | Uso de tecnología digital | 381 a 385 | Solo rama, 4 estratos | TIC y tipos de tecnología |
| 25 `ecomnce24_02` | Ventas por internet | 369 a 373 | Solo rama, 4 estratos | Ventas e ingresos por internet |
| 18 `crednce24_01` | Financiamiento | 380 a 384 | Solo rama, 4 estratos | Financiamiento y sus fuentes |

Archivos de apoyo:

- **`VariablesCE Requeridas_02NOV25.xlsx`** (de la tutora): la plantilla con las industrias ya hechas (Calzado, Cemento, Cerveza, Textil, Automotriz, Chocolate, etc.). La hoja de Calzado es el formato que copiamos: 51 columnas por estrato.
- **`1_nconf_ce24.pdf`** (INEGI): explica el algoritmo de confidencialidad. Sirve para entender por qué algunas celdas vienen suprimidas o agrupadas.
- **`IndustriaGrafica_3231_etapa2_final.xlsx`**: nuestro libro manual, con todo lo anterior armado (ver la sección de planeación).

## Cómo identificamos los archivos

Fuimos de la plantilla hacia los tabulados: por cada columna que pide la tutora buscamos qué tabulado la publica y hasta qué nivel. Los pasos:

1. **Partir de la plantilla.** Listamos las columnas de la hoja de Calzado (unidades, personal, producción, informalidad, discapacidad, TIC, internet, financiamiento) y sus estratos.
2. **Buscar solo en la carpeta verificada de la tutora.** No agregamos archivos de fuera sin su autorización. Por ejemplo, el tabulado 36 no está en esa carpeta y no se usó.
3. **Revisar hasta qué nivel llega cada tabulado.** Para cada tema vimos si trae clase o solo rama, y qué estratos publica. Ahí salieron dos hallazgos clave:
   - Discapacidad, TIC, ventas por internet y financiamiento **solo existen para la rama 3231**, no por clase, ni en tabulados ni en datos abiertos.
   - Esos temas e informalidad solo vienen en 4 estratos. «Hasta 2», «3 a 5» y «6 a 10» vienen juntos en «0 a 10».
4. **Ubicar las filas exactas** de la rama y sus clases en cada tabulado y anotar el número de fila de origen.
5. **Copiar esas filas sin cambios** a una hoja `Fuente_XX` del libro (Fuente\_37, Fuente\_31, Fuente\_22, Fuente\_80, Fuente\_25, Fuente\_18), con una columna que dice de qué fila salió cada renglón.

Lo que descartamos y por qué:

| Archivo | Por qué no |
| --- | --- |
| Tabulados 58 y 59 (compras y ventas en el exterior) | La tutora confirmó que las cifras publicadas tienen un error; lo van a revisar |
| Tabulado 36 | No está en la carpeta verificada; no se agrega sin autorización |
| La fuente de los datos temáticos de Calzado | En Calzado esos datos vienen por clase y en 7 estratos, pero de otra fuente que no da esa información para la gráfica |

## Los programas del proceso, en orden

El trabajo pasa por cuatro programas. El primero elige los archivos, el segundo convierte el libro manual en la base que lee el motor, el tercero la revisa y el cuarto genera los reportes.

| Paso | Programa | Dónde está | Qué hace |
| --- | --- | --- | --- |
| 1. Identificar archivos | `analizar_bases_ce.py` (Alejandro) | En la carpeta local de Alejandro, **no en el repo** | Revisó los 96 tabulados de la carpeta de la tutora. Salió `inventario_excels.xlsx` y el informe `Bases_CE2024_industria_grafica.pdf` |
| 2. Base limpia | `generar_base_limpia.py` (Alejandro) | Repo programa-mip, rama `generador-base-limpia` (sin fusionar al 12 nov) | Lee la hoja `Plantilla_<código>` del libro manual y escribe `resultados/base_limpia/VariablesCE_<Industria>_<fecha>.xlsx` |
| 3. Revisar la base | `armar_variables_ce.py` (Lázaro) | Repo programa-mip | Arma la base por su cuenta y se compara con la del paso 2 |
| 4. Reportes | `ejecutar.py` (motor) | Repo programa-mip | Lee la base desde `datos/` y genera los Excel y el Word |

El estado de las ramas es del 12 de noviembre; puede haber cambiado después.

### Paso 2 a detalle: `generar_base_limpia.py`

No lee los tabulados del INEGI: lee el libro manual, que ya trae todo calculado y acomodado como la hoja de Calzado. Copia los valores que Excel guardó (no las fórmulas) y nunca escribe en `datos/` ni en el libro.

Cómo se corre, desde la raíz del repo:

```
python generar_base_limpia.py <ruta del libro> --industria <Clave>
python -m unittest pruebas.test_generar_base_limpia
```

Qué hace con cada caso:

- «Solo en 0 a 10», «Solo a nivel rama» y «No disponible» dejan la celda vacía. El cero real se escribe como 0.
- No copia el renglón «0 a 10» ni las columnas de control. Un estrato sin ninguna cifra no se escribe.
- Se detiene sin dejar archivo si encuentra otro texto, un error de Excel, un número escrito como texto, una fórmula sin valor calculado o un estrato desconocido o repetido.
- Al final vuelve a abrir la base, confirma que trae las mismas cifras, corre `validar_estructura` del motor e imprime el SHA-256 del libro, para que el revisor confirme que revisa el mismo.

Con la gráfica dio 354 cifras (48 ceros) y coincidió con la base de `armar_variables_ce.py` con 0 diferencias de valor.

Para usarlo con otra industria:

1. Un libro con una hoja `Plantilla_<código>` con el mismo acomodo: encabezados de Calzado, cada unidad empieza con su denominación y código («Rama 3231 …») en el renglón «Total de la actividad», estratos con las etiquetas de Calzado y solo los tres textos de faltantes.
2. Abrir y guardar el libro en Excel antes de correrlo, para que las fórmulas tengan valor calculado.
3. Dar la ruta del libro siempre (la búsqueda automática solo mira en `documentos/industria_grafica/`) y la clave con `--industria` (hasta 31 caracteres, sin `[ ] : * ? / \`).

Limitaciones conocidas:

- **Solo acepta códigos de 4 a 6 dígitos.** Industrias a nivel subsector o sector (Textil 313–315, Restaurantes 722, Mensajería 492, Construcción 23 y 236) no funcionan sin cambiar dos patrones del código.
- **Industrias con varias ramas sin una rectora** (como Automotriz, 3361 a 3363) no caben en una sola `Plantilla_<código>`. No se ha probado.
- Si la clave está en `motores/catalogo_industrias.py`, sus códigos deben coincidir con los de la plantilla.

## Programa para ubicar los archivos: `buscar_industria.py`

Este programa es nuevo (27 nov) y hace lo mismo que el paso 1 de la tabla anterior, mientras sale analizar\_bases\_ce.py de la carpeta local. Hace los pasos 3 y 4 de la receta por ti: le das la carpeta de la tutora y uno o varios códigos SCIAN, revisa todos los Excel y te dice cuáles traen la industria, en qué filas, hasta qué nivel y con qué estratos. Solo lee los archivos; no cambia nada.

Cómo correrlo (necesita Python con `openpyxl`, el mismo que usamos para el motor):

```
python buscar_industria.py
```

Te pregunta la carpeta y los códigos. También se puede escribir todo en una línea:

```
python buscar_industria.py "C:\ruta\carpeta_censos" 3162 316211 316212
```

Por defecto solo cuenta los renglones nacionales (entidad 00 EUM), que son los que usamos. Al terminar guarda un Excel `Reporte_SCIAN_<códigos>_<fecha>.xlsx` junto al programa, con cuatro hojas:

| Hoja | Qué trae |
| --- | --- |
| Resumen | Un renglón por archivo: si trae la industria (Sí / Solo más agregado / No), filas, niveles, clases, estratos, total y avisos |
| Detalle | Cada fila encontrada, con su código, estrato, denominación y primera cifra, para revisarla a mano |
| No\_leidos | Archivos que no pudo abrir (.xls, .csv o dañados): hay que guardarlos como .xlsx |
| Como\_leer | Qué significa cada columna |

Cómo leer los avisos de la columna Observaciones:

- **«Solo a nivel rama: no trae clases»:** el tema no existe por clase; en la plantilla va como «Solo a nivel rama».
- **«Solo 4 estratos»:** el tabulado agrupa en 0 a 10, 11 a 50, 51 a 250 y 251 y más. No se reparte entre los estratos chicos.
- **«Menos estratos que el resto»:** una clase tiene menos estratos que las demás. Hay que ver si es un cero real (no hay empresas de ese tamaño) o confidencialidad. Si en la misma clase aparece un renglón agrupado, es confidencial y va `n.d.`.
- **«Renglones agrupados por confidencialidad»:** el INEGI juntó estratos («Estratos Agrupados» o «99) Todos»). Esos datos no se estiman.
- **Total (1.ª cifra):** debe ser la misma en todos los tabulados que traen la industria. Si no coincide, algo está mal antes de empezar.

Lo probamos con los tabulados de la gráfica y da exactamente lo que encontramos a mano: los 6 tabulados, las 66 filas del 37, solo rama en 22, 80, 25 y 18, 4 estratos en el 31, la clase 323120 agrupada y el total de 20,075 en todos.

El programa solo dice dónde están los datos. Qué archivos se usan lo sigue decidiendo la carpeta verificada de la tutora y la plantilla de variables. Tampoco revisa si una cifra publicada está mal (como los tabulados 58 y 59).

## Cómo planeamos el trabajo

Primero hicimos todo a mano en Excel, con fórmulas visibles, y después lo generamos con el motor (programa-mip). El libro manual sirve de referencia para comprobar el motor. No esperamos respuesta de la tutora para empezar: la versión manual se podía hacer con lo que ya teníamos.

El libro manual se arma en capas. Cada capa solo lee de la anterior; no hay cifras escritas a mano:

1. **Fuente\_XX**: las filas del INEGI copiadas tal cual.
2. **Valores\_**: cada cifra es una suma con fórmula (`SUMAR.SI.CONJUNTO`) sobre la hoja Fuente. Aquí se agrupan los 12 estratos del INEGI en los 6 de la plantilla:
   - 11 a 50 = estratos 4 a 7
   - 51 a 250 = estratos 8 y 9
   - 251 y más = estratos 10 a 12
3. **Porcentajes\_**: cada valor entre el total de su bloque (rama o clase).
4. **Plantilla\_3231**: el mismo formato que la hoja de Calzado. Cada celda es una referencia a las hojas Valores\_ (las columnas BA y BB dicen de qué fila sale).
5. **Plantilla\_3231\_Porcentajes**: la misma plantilla en porcentajes, lista para copiar y pegar en las gráficas.
6. **Control\_estratos\_31 y Control\_estratos\_37**: hojas de comprobación.

Cuando a un tema le falta un nivel, se agrega una fila extra «0 a 10» debajo de cada bloque y una nota de texto («Solo en 0 a 10», «Solo a nivel rama», «No disponible»), en lugar de dejar la celda vacía o poner un cero.

## Cómo calculamos cada indicador

Cada porcentaje tiene un numerador y un denominador fijos. Lo que más confusión causó fue el denominador, así que va explícito.

| Indicador | Numerador | Denominador | Tabulado | ¿Suma 100? |
| --- | --- | --- | --- | --- |
| Estratos (unidades, personal, producción) | Valor del estrato | Total de su rama o clase | 37 | Sí (±0.1 por redondeo) |
| Personal por sexo | Mujeres (u hombres) | Personal ocupado total | 37 | Sí |
| Personal por sexo y estrato | Mujeres (u hombres) del estrato | Personal del mismo estrato | 37 | Sí, por renglón |
| Unidades informales | Unidades informales | Unidades de hasta 5 personas (Hasta 2 + 3 a 5) | 31 y 37 | No |
| Personal informal por sexo | Mujeres (u hombres) informales | Personal informal total | 31 | Sí |
| TIC, ventas por internet, financiamiento, discapacidad | Unidades que respondieron «sí» | Total de unidades del estrato | 80, 25, 18, 22 | No |
| Tipos de TIC | Unidades con cada tecnología | Unidades que usaron tecnología digital | 80 | No: una unidad puede tener varias |
| Fuentes de financiamiento | Unidades con cada fuente | Unidades que obtuvieron financiamiento | 18 | No: una unidad puede tener varias |
| Ingresos por internet | Ingresos de las unidades que vendieron por internet | Ingresos totales del estrato | 25 | No |

Ejemplo: 785 de 964 unidades pequeñas usaron tecnología digital = 81.4 %.

En la gráfica, unidades informales da **44.5 %** (7,627 ÷ 17,154). Comprobamos que ese es el método de las maquetas con tres industrias publicadas: Calzado (87.1 %), Lavanderías (69.8 %) y Cemento (79 %) salen igual con esa fórmula.

## Marcas para datos que faltan

Un dato que falta nunca se escribe como 0. La tutora aprobó estas marcas en la reunión del 13 de noviembre:

| Caso | Se escribe | Ejemplo en la gráfica |
| --- | --- | --- |
| Cero real | `0` | Clase 323111 no tiene unidades de 501 personas o más |
| Confidencial | `n.d.` | Clase 323120, estratos de 11 personas o más |
| Dato que solo se publica agregado | `n.p.` | Temas que solo existen para la rama, vistos por clase |
| Estrato sin unidades | `—` |  |
| Falta y no se sabe por qué | Celda vacía: el indicador no se publica |  |

El origen de estas reglas fue el **cero falso**: cuando al motor le faltaba un dato, escribía 0, y ese 0 se colaba en los indicadores y en las oraciones del Word. Por ejemplo, la tendencia de TIC salía «creciente» sin datos de las micro.

Los datos confidenciales (como la clase 323120) no se estiman ni se reparten entre estratos. El PDF `1_nconf_ce24.pdf` explica por qué: el INEGI suprime los renglones con 1 o 2 unidades y también otros «encubridores», para que no se puedan deducir por resta.

## Cómo validamos

Las 312 cifras del Excel que generó el motor el 17 de noviembre coinciden con el libro manual, que se hizo por separado con fórmulas sobre los tabulados. Además, el libro manual se revisa a sí mismo:

- **Estratos = total:** en la rama y en cada clase, la suma de los estratos da el total (diferencia 0).
- **Clases = rama:** las 3 clases suman la rama en las 6 variables del tabulado 37 y en informalidad (diferencia 0).
- **«No» + «sí» = total** en cada estrato de los temas de rama.
- **Tabulados entre sí:** el total de unidades y de personal de los temas de rama coincide con el tabulado 37.
- **Plantilla:** 0 celdas con error y 0 celdas vacías.
- **Método contra industrias ya publicadas:** con la misma fórmula reproducimos los porcentajes de informalidad de Calzado, Lavanderías y Cemento.

Totales de la rama 3231 contra los tabulados originales:

| Dato | Valor | Tabulado |
| --- | --- | --- |
| Unidades económicas | 20,075 | 31 y 37 |
| Personal ocupado | 130,048 | 37 |
| Mujeres / hombres | 52,630 / 77,418 | 37 |
| Unidades de Hasta 2 / 3 a 5 | 11,553 / 5,601 | 37 |
| Unidades informales | 7,627 | 31 |

Para los cambios al motor usamos «fotos»: se corre el motor con las 14 industrias, se guarda el contenido de cada celda, se hace el cambio, se vuelve a correr y se comparan las dos fotos celda por celda. Solo debe cambiar lo que se quería cambiar.

## Cuidados para la siguiente industria

- **No repartir lo que el INEGI agrupa.** Si un tema solo viene en «0 a 10», no se divide entre Hasta 2, 3 a 5 y 6 a 10. Si un estrato es confidencial, queda `n.d.`.
- **Toda la informalidad cae en «0 a 10».** Según la nota 2 del tabulado 31, una unidad informal tiene, entre otras condiciones, 5 personas o menos.
- **Revisar el denominador de informalidad antes de comparar.** En la lámina 19 de Lavanderías, la economía nacional (64.3 %) y Manufacturas (71.6 %) están sobre el total de unidades, pero la industria está sobre las de hasta 5 personas. Son bases distintas en la misma gráfica. En una nota anterior se propuso cambiar la gráfica a 38.0 % (sobre el total); la validación posterior confirmó que el método de las maquetas es 44.5 %.
- **«Ingresos por internet» no es lo vendido por internet.** Es el ingreso total de las unidades que sí vendieron por internet.
- **Tipos de TIC y fuentes de financiamiento no se suman entre sí:** una unidad puede tener varios.
- **Los tabulados 58 y 59 tienen un error publicado.** No usarlos hasta que la tutora diga.
- **Copiar la fuente sin tocarla y anotar la fila de origen.** Así cualquiera puede rastrear una cifra hasta el tabulado.

## Preguntas abiertas

Según las notas al 18 de noviembre, quedaban dos preguntas para la tutora:

- [ ] Hay 250 celdas con denominador 0 en estratos que sí tienen empresas (por ejemplo, ninguna obtuvo financiamiento). ¿Llevan `—` o se quedan vacías?
- [ ] Lámina 26 (personal informal por sexo): ¿reparto (35.4 % mujeres, 64.6 % hombres) o tasa? En Lavanderías los sectores suman 100, pero la industria no.

También queda pendiente que `n.d.` y `n.p.` vengan marcados desde la base, para que el motor los distinga de un vacío.

# Diseño: la industria en los estados y evoluciones históricas de los Censos

7 de diciembre de 2026 · Lázaro (EQUIPO WORD) · Pendiente 9.67 de `PLAN_EQUIPO.md`.
**Revisado por Alejandro el 9 dic 2026 (#150):** aprueba las reglas de la sección 4 con cuatro
observaciones, ya incorporadas (denominador cero, 4.2; los 11 estados, 3; DENUE, 6; renglones
ausentes, 2) y decide A-1 a A-3 (sección 7). Lo marcado como pregunta T sigue esperando a la
tutora.

## 1. Qué cubre

Secciones de la maqueta final de Calzado (`prompts/referencias/MaquetaCalzado26_VF.pdf`) que
hoy no tiene el programa y que salen de la misma fuente:

| Páginas | Sección | Contenido en la maqueta |
|---|---|---|
| 8 a 13 | La industria en los estados: producción bruta | Una oración y una tabla «Entidad federativa / %» por la industria y por cada clase |
| 14 a 19 | La industria en los estados: personal ocupado | Igual, con el personal ocupado |
| 44 a 46 | Número de unidades económicas | Una oración por la industria y por clase; gráfica de barras 2003, 2008, 2013, 2018, 2023 y 2025 |
| 78 | Mujeres frente a otros sectores | Una oración; gráfica de barras horizontales Mujeres/Hombres de cinco grupos |
| 79 a 81 | Evolución del personal según sexo | Una oración por la industria y por clase; gráfica de barras Hombres/Mujeres 2003 a 2023 |

Son 19 páginas. No cubre la p. 20 («Unidades económicas en los estados», solo dice «DENUE»)
ni el dato de 2025 de las pp. 44 a 46, que sale del DENUE (sección 6).

## 2. Fuente

**Conjunto de Datos Abiertos de los Censos Económicos del INEGI**, pestaña «Datos abiertos» de
https://www.inegi.org.mx/programas/ce/2024/. Un ZIP por entidad (y uno nacional) por censo;
los censos 2004 a 2019 vienen homologados al SCIAN 2023. Los baja
`herramientas/bajar_datos_abiertos_ce.py` (PR abierto, rama `herramienta-datos-abiertos-ce`),
con registro de dirección, fecha y SHA-256.

Archivos que usa este diseño (37):

- `conjunto_de_datos_ce_<entidad>_2024_csv.zip`, nacional y 32 entidades: estados (pp. 8 a 19)
  y p. 78.
- `conjunto_de_datos_ce_nac_<censo>_csv.zip`, censos 2004, 2009, 2014 y 2019: históricos.

Dentro de cada ZIP, la tabla `conjunto_de_datos/tr_ce_<entidad>_<censo>.csv` (las mismas
columnas en los cinco censos). Renglones que se leen:

| Columna | Valor | Significado |
|---|---|---|
| `E03` | vacío en el nacional; clave de entidad en los estatales | Entidad |
| `E04` | vacío | Total de la entidad (con valor = municipio; no se usa) |
| `ID_ESTRATO` | vacío | Suma de estratos (1 a 4 y 99 son estratos; no se usan aquí) |
| `CODIGO` | código SCIAN 2023 (`3162`, `316211`, `31-33`…) o `TOTAL DE SECTOR` | Actividad |

Variables: `UE` unidades económicas; `H001A` personal ocupado total; `H001B` hombres;
`H001C` mujeres; `A111A` producción bruta total (millones de pesos corrientes). Celda vacía en
una variable = el INEGI la suprimió por confidencialidad (nota de los metadatos: en renglones
con una o dos unidades solo se publica `UE`, y hay supresión complementaria).

**Renglones ausentes (observación de Alejandro, 9 dic).** La nota de confidencialidad de los
Datos Abiertos dice: «Se muestran todos los renglones existentes en cada cuadro, tanto los que
tienen problemas como los que no los tienen. En los renglones con una unidad económica, solo se
muestra el número de unidades, no se presentan datos.» (INEGI, *Datos abiertos. Censos
Económicos 2024*, nota «Confidencialidad de la información», p. 24 de
`datos_abiertosce2024.pdf`). O sea: un renglón confidencial **sí aparece**, con sus unidades y
las demás cifras en blanco («n.d.»); si una entidad **no tiene renglón** para un código, no
tiene unidades de esa actividad («—» o se omite, como la maqueta). Es distinto de los tabulados
de la tutora, donde un estrato ausente podía estar agrupado (decisión 3).

El año de los datos es el anterior al del censo: censo 2024 = 2023, 2019 = 2018, 2014 = 2013,
2009 = 2008, 2004 = 2003. Así lo escribe la maqueta.

## 3. Comprobación contra la maqueta de Calzado (7 dic 2026)

Con los archivos bajados el 7 dic, rama 3162 y sus cinco clases:

| Maqueta | Cálculo | Resultado |
|---|---|---|
| p. 44, gráfica: 4,911 · 7,398 · 7,309 · 8,996 · 9,123 unidades (2003 a 2023) | `UE` del nacional de cada censo | Iguales |
| p. 44, oraciones: unidades de 2003 de las cinco clases (3,399; 195; 190; 109; 1,018) | Igual | 5 de 5 iguales |
| p. 79, % de mujeres en 2003 y 2023 de la industria y las cinco clases | `H001C / H001A × 100` | 12 de 12 iguales; la gráfica (38.7, 38.8, 39.2, 38.8, 39.5) también |
| p. 78: economía total 43.2; manufacturas 39.5; comercios 48.1; servicios 45.0 | `H001C / H001A`, censo 2024 | Iguales; «servicios» solo cuadra con la suma de la sección 4.4 (inferencia) |
| p. 8: Guanajuato 83.2 % de la producción bruta; seis entidades, 97.6 % | `A111A` entidad / `A111A` nacional | Iguales, en el mismo orden |
| p. 14: Guanajuato 77.1 % del personal; seis entidades, 94.4 % | `H001A` entidad / `H001A` nacional | Iguales |

**Diferencia:** la maqueta trae cifra para **todos** los estados de sus tablas, y el INEGI
publica en blanco la producción bruta de la rama 3162 en **11**: Aguascalientes, Baja
California, Chiapas, Coahuila, Querétaro, Quintana Roo, San Luis Potosí, Tabasco, Tamaulipas,
Tlaxcala y Zacatecas. En las clases pasa lo mismo (12 o 13 estados por clase). Inferencia, por
confirmar con la tutora (T-1): sus tablas parecen venir de datos que no son públicos. Con lo público, esas celdas llevan «n.d.» (marcas aprobadas el 13
nov). Pregunta T-1.

## 4. Cálculos (etapa 1; el Word no calcula)

Cada cifra se escribe en el Excel con su origen (archivo, renglón y columna). Las cifras que el
programa deriva en lugar de leer van marcadas como tales.

### 4.1 Total de la industria y de cada unidad

- Industria con código rector (Calzado 3162, Cemento 3273, Construcción 23…): el renglón del
  rector.
- Industria sin rector (Automotriz, Chocolate y Confitería, Juguete, Química, Textil y
  Confección; Cerveza y Lavanderías tienen una sola unidad): **suma** de sus unidades
  (CIFRA DERIVADA). En una entidad, si alguna unidad viene en blanco, el total de la entidad es
  «n.d.»: no se suman partes.
- Las unidades del desglose (clases, ramas o subsectores del catálogo) se calculan igual, una
  tabla por unidad, como en la maqueta.

### 4.2 Estados (pp. 8 a 19)

- **Participación** de la entidad = variable de la entidad / variable nacional × 100, con
  `A111A` (producción bruta) y `H001A` (personal ocupado). El denominador es el renglón del
  **archivo nacional**, no la suma de entidades (que tiene celdas en blanco).
- **Denominador cero (decisión 5 de la tutora, «no se pone»):** celda vacía, sin marca. En
  esta sección casi no ocurre: el denominador es el total nacional (nunca 0 si la industria
  existe) o el personal de la unidad en un censo (`H001A`), que solo vale 0 si la unidad no
  tuvo personal; entonces el % de mujeres queda vacío y se avisa en Validacion.
- **Respuesta de la tutora a las preguntas 7 y 10 (16 dic 2026), que sustituye lo de abajo para
  la tabla y la oración:** la tabla lleva «Total nacional 100.0», las entidades con cifra publicada
  de 1 % o más (un decimal), de mayor a menor, y al final «Resto de las entidades federativas» =
  100 − suma de sus porcentajes (CIFRA DERIVADA), que junta las de menos de 1 % y las
  confidenciales: «la misma solución para dos problemas». Sin número fijo de entidades («yo nunca
  hice seis»); la oración dice cuántas son. Con una sola confidencial el «Resto» va «n.d.», haya o
  no publicadas abajo del corte: esas salen con su cifra en el Excel y la restarían (Alejandro, #176). El Excel conserva todas las entidades con la columna «En el Word». Ya no aplican la
  regla de certeza para la oración, el empate en el sexto lugar ni T-2, T-6 y T-9.
- **Tabla (hasta el 15 dic):** «Total nacional 100.0» y las entidades con unidades, de mayor a menor; las
  confidenciales al final con «n.d.». Una entidad sin renglón no tiene unidades de esa
  actividad y no aparece (la maqueta omite Baja California Sur en Calzado).
- **«Se concentró en seis entidades federativas… representaron el X%»:** el porcentaje es la
  suma de las seis primeras (CIFRA DERIVADA). Con estados confidenciales, el orden solo es
  seguro si lo que falta no alcanza al sexto lugar. **Regla de certeza** (CIFRA DERIVADA, solo
  interna): `resto = nacional − suma de las entidades publicadas` (lo que pesan juntas las
  confidenciales); si `resto < sexto valor publicado`, ninguna confidencial puede estar entre
  las seis y la oración se escribe. Si no, la oración no se puede afirmar con datos públicos.
- **Confidencialidad de la regla (revisión de Alejandro al #150, 11 dic; indispensable):**
  - El resto **nunca se escribe**, ni como cifra ni como porcentaje, en ningún Excel, Word,
    CSV ni mensaje de consola. Solo se usa dentro del programa para decidir si la oración de
    las seis entidades es segura. Los avisos dicen que hay entidades confidenciales y cuántas,
    nunca cuánto pesan.
  - **Con una sola entidad confidencial la regla no se aplica**: ese resto sería su cifra, y
    hasta la decisión de escribir o no la oración la acotaría. En ese caso la oración se trata
    como «no se puede afirmar» (mismo camino que cuando la regla dice «no»), con aviso sin cifras.
  - Lo que pidió la tutora el 11 dic (sección I-1 de `documentos/Preguntas_tutora_2026-11-24.md`):
    detectar que las entidades publicadas no suman el total nacional, reportarlo y dejar
    documentado cómo pedir el dato al área. El reporte dice qué variable y qué entidades vienen
    en blanco, sin la diferencia. Qué hacer con la oración cuando no se puede afirmar sigue
    siendo la pregunta T-2.
  Comprobación con Calzado: en los 6 casos donde la regla dice «seguro», la oración de la
  maqueta coincide exacta (producción de 3162, 316211 y 316213; personal de 3162, 316211 y
  316213); en los 6 donde dice «no se puede», la maqueta trae cifras que el INEGI publica en
  blanco (p. ej. la p. 12 cuenta a Querétaro; inferencia: datos no públicos, T-1). Pregunta T-2.
- **Resto negativo** (observación de Alejandro, 10 dic): si las entidades publicadas suman más
  que el total nacional, el resto sale negativo. Hasta el redondeo de las cifras publicadas
  (media unidad de su último decimal por entidad: 0.0005 millones de pesos en la producción;
  0 en unidades y personal, que son enteros) se toma como 0. Más allá de eso es una
  inconsistencia de los datos: la oración no se escribe, va [PENDIENTE] con el motivo y se
  pregunta a la tutora; nunca se toma como «seguro» solo porque un negativo sea menor que el
  sexto lugar.
- **Total nacional en cero o confidencial** (decisión 5 de la tutora): la tabla se escribe con
  las cifras absolutas de cada entidad y la columna de porcentaje vacía, sin «n.d.» en el
  porcentaje (el «n.d.» es solo para la cifra que el INEGI publica en blanco). Sin denominador
  no hay «seis entidades»: la oración va [PENDIENTE] con el motivo.
- **Decimales:** la maqueta usa uno para los grandes y hasta cuatro para los muy chicos (0.21,
  0.003, 0.0003), sin una regla visible. Pregunta T-4.

### 4.3 Unidades económicas 2003 a 2025 (pp. 44 a 46)

- Serie: `UE` del archivo nacional de cada censo (2003, 2008, 2013, 2018, 2023) y el dato de
  2025 del DENUE (sección 6).
- Oración: «El número de unidades económicas de <unidad> creció de X en 2003, a Y en 2025.» El
  verbo de la maqueta es «creció»; si una unidad bajó, la oración de la maqueta no aplica y se
  marca [PENDIENTE] para preguntar (regla de los textos del Word). La maqueta trae la anotación
  «ESTE SI ES COMBO» bajo las oraciones: pregunta T-5.

### 4.4 Mujeres (pp. 78 a 81)

- Participación = `H001C / H001A × 100`; hombres = `H001B / H001A × 100`. Por censo, de la
  industria y de cada unidad.
- p. 79: «De 2003 a 2023, la participación de las mujeres en el personal ocupado de <unidad>
  aumentó (disminuyó) de X% a Y por ciento.» El verbo sale de comparar las dos cifras ya
  redondeadas (CÁLCULO de la etapa 1, en la hoja de oraciones); si son iguales, [PENDIENTE].
- p. 78: cinco grupos del censo 2024. Economía total = `TOTAL DE SECTOR`; manufacturas =
  `31-33`; comercios = `43` + `46`; servicios = `48-49` + `51` a `56` + `61` + `62` + `71` +
  `72` + `81`. Esta última suma es una INFERENCIA: es la única combinación que da el 45.0 de la
  maqueta (sin transportes ni financieros da 48.3). Pregunta T-3.
- La oración de la p. 78 («fue similar a la de… y menor a…») necesita un criterio de
  «similar». Pregunta T-3.
- 15 dic 2026 (Alejandro, validado a mano contra las maquetas de Calzado y Cemento): la suma de
  servicios de arriba se queda porque reproduce la maqueta; NO es la agrupación «Servicios
  privados no financieros» del INEGI (48.3). La oración sigue la plantilla de las maquetas de
  Calzado y Cemento («fue mayor a la de … y menor a …»), sin «similar», comparando los %
  sin redondear (Calzado 39.51 > manufacturas 39.45); ver `motores/estados_ce.py`, GRUPOS_P78.

### 4.5 Rasgos que salen de la revisión de las 17 industrias

Revisión del 7 dic con los 37 archivos, todas las unidades del catálogo
(`motores/catalogo_industrias.py`):

- **Todas las unidades están** en el nacional de 2024, con cifras publicadas, y en los cuatro
  censos históricos, **salvo mezcal (312145)**, que no existe antes de 2024.
- **Clase dividida en el SCIAN 2023** (rasgo, no condición con nombre): en la serie homologada,
  la vieja 312142 (destiladas de agave) quedó en 312144: tequila tiene 779 unidades en 2018 y
  179 en 2023, porque antes incluía al mezcal (783 en 2023). Por eso:
  - Tequila y Mezcal como una industria (312144 + 312145, autorizado el 3 dic) sí tiene serie
    comparable (779 en 2018, 962 en 2023).
  - Tequila sola no tiene serie comparable, y mezcal no tiene historia. Se declara en el
    catálogo (no se puede detectar solo con los datos, porque 312144 sí tiene cifras viejas).
  - La integración de Tequila y Mezcal como una sola industria se mantiene para el final, como
    se acordó: aquí solo se registra que su serie sí sería comparable. Mientras, el motor usa
    las claves que tenga el catálogo.
- **Confidencialidad por industria** (producción bruta, total de la industria por entidad):

| Industria | Total | Estados con unidades | Estados «n.d.» |
|---|---|---|---|
| Cemento, Construcción, Gráfica, Lavanderías, Restaurantes, Textil y Confección, Mensajería, Autotransporte | rector o suma | 32 | 0 |
| Farmacéutica | 3254 | 30 | 6 |
| Hule | 3262 | 30 | 5 |
| Calzado | 3162 | 31 | 11 |
| Tequila | 312144 | 15 | 12 |
| Chocolate y Confitería | suma de 2 | 32 | 13 |
| Cerveza | 312120 | 29 | 17 |
| Mezcal | 312145 | 22 | 15 |
| Automotriz | suma de 3 | 31 | 18 |
| Juguete | suma de 2 | 32 | 20 |
| Química | suma de 15 | 32 | 31 |

  La versión del 7 dic traía una columna con lo que pesaban juntas las entidades
  confidenciales; se quitó el 11 dic por la regla de arriba (no se escribe en ningún lado).

  En Química, Juguete y Automotriz la tabla de estados quedaría casi toda en «n.d.» y la
  oración de las seis entidades no se podría afirmar. Pregunta T-6.
- Química, clase 325920: el censo 2014 no publica las mujeres (celda en blanco): su serie de
  la p. 79 tendría un hueco.
- La clase 325411 está en Química y en Farmacéutica (ya lo sabe el catálogo).

## 5. Propuesta de contrato

- **Etapa 1 (Lázaro, con revisión de las cifras de Alejandro; A-1, 9 dic):** un
  módulo nuevo `motores/estados_ce.py` que lee los ZIP sin descomprimirlos a disco y escribe
  `resultados/<Industria>/CE_Estados/CE_Estados_<Industria>_Resultados.xlsx` con:
  - `Estados_PB` y `Estados_PO`: un bloque por unidad (entidad, valor, %, marca);
  - `Hist_UE` y `Hist_Mujeres`: una fila por censo y unidad;
  - `Mujeres_Sectores`: los cinco grupos de la p. 78;
  - `Oraciones`: rótulo, valor y origen, como el Excel de series (5.7);
  - `Validacion`: archivos leídos con su SHA-256 (del registro de la herramienta), reglas
    aplicadas y avisos (confidenciales, regla de certeza, unidades sin historia), sin
    escribir nunca lo que pesan las confidenciales (sección 4.2).
- **Gráficas (etapa 2):** barras de las pp. 44 a 46 y 79 a 81 y barras horizontales de la p.
  78, en PNG, con el estilo de las demás.
- **Word (EQUIPO WORD):** páginas 8 a 19, 44 a 46 y 78 a 81 en `word/`, con los textos de la
  maqueta copiados palabra por palabra (regla del 24 nov). La maqueta trae erratas en las pp.
  15 y 18 («el Personal ocupado clase Personal ocupado de la clase…», «Estas entidades
  Guanajuato…» sin «fueron»): se usa el texto de las pp. 16, 17 y 19, que es el mismo sin la
  errata, o se pregunta (T-7).
- **Insumos (A-2, 9 dic):** los ZIP viven **fuera del repositorio**; la carpeta se indica con
  un parámetro (por omisión, la que usa `herramientas/bajar_datos_abiertos_ce.py`). Excel
  independiente, como el de series (A-3, 9 dic).

## 6. DENUE (dato de 2025 de las pp. 44 a 46 y p. 20)

El dato de 2025 es el número de establecimientos del DENUE con el código de la unidad. El DENUE
también se descarga sin registro (Descarga masiva del INEGI, un archivo por sector), pero no
se ha revisado todavía. Hasta entonces la gráfica llega a 2023 y la oración, que termina en
2025, queda [PENDIENTE]. La p. 20 solo dice «DENUE»: pregunta T-5.

**Comparabilidad (observación de Alejandro, 9 dic).** El DENUE no mide lo mismo que los
Censos: es un directorio de establecimientos activos a una fecha de corte, que se actualiza
por partes, mientras que el censo cuenta las unidades que operaron en el año de referencia con
su propio levantamiento. Por eso el salto de 2023 (censo) a 2025 (DENUE) mezcla dos fuentes y
no es una tasa de crecimiento. La maqueta los pone en la misma gráfica con la nota «El dato de
2025 se obtuvo del Directorio Estadístico Nacional de Unidades Económicas (DENUE)». Propuesta:
hacer lo mismo que la maqueta, con su nota, y preguntar a la tutora si lo quiere así (T-8).

## 7. Preguntas

**Para la tutora**

- T-1. Sus tablas de estados traen cifras que el INEGI publica en blanco por confidencialidad
  (11 estados en la producción de Calzado). ¿Las ponemos con «n.d.», o hay una fuente que
  podamos usar?
- T-2. Con datos públicos, «se concentró en seis entidades» solo se puede afirmar cuando lo
  confidencial no alcanza al sexto lugar (regla de la sección 4.2). Cuando no se puede, ¿se
  omite la oración, se escribe con las entidades publicadas y una nota, o se usa otra?
- T-3. En la p. 78, ¿«servicios» incluye transportes (48-49) y servicios financieros (52)? ¿Qué
  diferencia cuenta como «similar»? En las industrias que no son manufacturas, ¿contra qué
  grupo se compara?
- T-4. ¿Cuántos decimales en las tablas de estados?
- T-5. ¿Qué va en la p. 20 (DENUE)? ¿Qué quiere decir «ESTE SI ES COMBO» en la p. 44?
- T-6. En Química, Juguete y Automotriz, casi todos los estados son confidenciales. ¿Se
  presenta la sección con «n.d.», solo por clase, o se omite?
- T-7. Erratas de las pp. 15 y 18: ¿usamos la redacción de las pp. 16, 17 y 19?
- T-8. Las pp. 44 a 46 ponen en la misma gráfica los censos (2003 a 2023) y el DENUE (2025),
  que no se levantan igual. ¿Lo dejamos como en su maqueta, con la nota, o la gráfica llega a
  2023?
- T-9. Empates: al contar unidades económicas por estado es común que el sexto y el séptimo
  lugar tengan la misma cifra (p. ej. Cemento 327310: Nuevo León y Sinaloa). ¿Qué entidad va en
  «seis entidades», las dos, o se omite la oración? Hoy se omite.
- T-10. «Representaron el X %»: su maqueta de Cerveza25 (p. 20) suma los porcentajes ya
  redondeados (16.7 + 10.3 + 7.1 + 5.8 + 5.8 + 5.8 = 51.5); con las cifras da 51.3. ¿Cuál
  usamos? En Calzado las dos dan 97.6.

**Para Alejandro**

- A-1. RESUELTA (9 dic): Lázaro programa `motores/estados_ce.py`; Alejandro revisa las cifras.
- A-2. RESUELTA (9 dic): fuera del repositorio, con ruta configurable.
- A-3. RESUELTA (9 dic): Excel independiente, como el de series.

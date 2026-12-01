# Diseño: programa que arma el libro de Censos (9.60 a)

30 nov 2026 · Alejandro (EQUIPO EXCEL) · **Propuesta para la reunión del 1 dic con Lázaro; nada
implementado.**

El programa hace, para cualquier industria, el paso que se hizo a mano para Gráfica: arma el libro
con la hoja `Plantilla_<código>` a partir de los tabulados de los Censos Económicos 2024. Lo que
sigue ya existe: `generar_base_limpia.py` → `revisar_variables_ce.py` → `datos/` → `ejecutar.py`.

Se basa en: la guía `documentos/Cómo trabajamos los Censos Económicos 2024 industria gráfica (rama
3231).md`; `analizar_bases_ce.py` (carpeta local de Alejandro, con los códigos de 3231 fijos); el
libro `documentos/industria_grafica/IndustriaGrafica_3231_etapa2_final.xlsx`;
`generar_base_limpia.py` y `revisar_variables_ce.py`; la sección 6.4 del plan; los inventarios del
25 y 27 nov; y una revisión de los tabulados 37 y 12 para ver cómo vienen los niveles y estratos
de las industrias nuevas.

## 1. Nombre, ubicación y cómo se corre

| Pieza | Dónde | Qué hace |
|---|---|---|
| `generar_libro_ce.py` | raíz | Solo lee las opciones de la línea de comandos y presenta mensajes, como `generar_base_limpia.py` |
| `motores/tabulados_ce.py` | `motores/` | Lee los tabulados: identifica el cuadro, los encabezados, los renglones nacionales y las unidades por su etiqueta |
| `motores/libro_ce.py` | `motores/` | Arma las hojas Fuente, Valores, Porcentajes y Plantilla, el Origen y las comprobaciones |

La regla de la raíz (sección 3 del plan) lista solo los programas que se ejecutan; este es uno más
de la cadena de Censos. Al fusionarlo se agregan a esa lista `generar_libro_ce.py`,
`generar_base_limpia.py` y `revisar_variables_ce.py` (los dos últimos ya están en la raíz pero la
regla no los menciona).

```
python generar_libro_ce.py --industria quimica --tabulados "C:\INEGI\Industria_Grafica\archivos_censos"
→ resultados/libros_ce/Libro_CE_quimica_AAAA-MM-DD.xlsx
python generar_base_limpia.py <ese libro> --industria Quimica      (lo que ya existe)
```

## 2. Entradas

- `--industria`: la clave del catálogo (`motores/catalogo_industrias.py`). De ahí salen los
  códigos, los roles, el nombre y el tipo. No hay ningún código SCIAN escrito en el programa.
- `--tabulados`: la carpeta verificada de la tutora. Cada tabulado se reconoce por el ID de cuadro
  que trae dentro («Cuadro GENNCE24_02»), no por el nombre del archivo. Se guarda el SHA-256 de cada
  uno.
- Lo que sí va fijo en el código: los seis cuadros que se usan, los que se excluyen (58 y 59, con el
  error publicado que confirmó la tutora) y las frases que marcan un universo parcial. Son reglas
  metodológicas que valen para cualquier industria; cada una lleva su origen en un comentario.
- Encabezados: los de la hoja Calzado de `datos/VariablesCE Requeridas_02NOV25.xlsx`, que se abre
  solo para leer (la misma referencia que usa `generar_base_limpia.py`).
- Solo openpyxl. `analizar_bases_ce.py` usa pandas, que no está en `requirements.txt`; se porta sin
  pandas.

## 3. Salida

El mismo libro que se hizo para Gráfica, más dos hojas nuevas:

| Hoja | Contenido |
|---|---|
| `Fuente_37`, `_31`, `_22`, `_80`, `_25`, `_18` | Los renglones nacionales de la industria, copiados sin cambios, con una columna de fila de origen |
| `Valores_*` y `Porcentajes_*` | Las mismas siete parejas que en Gráfica |
| `Plantilla_<código>` y `Plantilla_<código>_Porcentajes` | El acomodo de Calzado, con el renglón extra «0 a 10» y los tres textos de faltantes |
| `Control_estratos_*` y `Notas` | Las comprobaciones y las notas, escritas por el programa |
| **`Origen`** (nueva) | Una fila por cada celda de datos de `Valores_*`, `Porcentajes_*`, `Plantilla_*` y `Plantilla_*_Porcentajes`: hoja y celda de destino, unidad SCIAN o agregado, estrato, variable, unidad de medida, valor o estado del dato, archivo, cuadro, SHA-256, hoja y todas las celdas fuente, y fórmula o regla exacta aplicada. Para porcentajes, identificar numerador y denominador con sus valores y referencias. |
| **`Pendientes`** (nueva) | Lo que el programa no decide y queda para una persona (punto 9 d) |

**Trazabilidad de Origen.** Las cifras derivadas conservan las referencias a todos sus insumos originales (por ejemplo `gennce24_02!F3890:F3893`), además de las referencias intermedias cuando corresponda. Para datos no disponibles se registra el motivo y la evidencia de la ausencia; no se inventan celdas fuente ni valores.

**Propuesta actualizada (1 dic): valores y fórmulas.** A partir de la observación del EQUIPO WORD,
la Plantilla que lee `generar_base_limpia.py` llevará valores numéricos y marcas de faltantes;
las hojas `Valores_*` y `Porcentajes_*` llevarán fórmulas visibles para auditoría.
openpyxl no calcula las fórmulas. El programa deberá obtener los valores de la Plantilla a partir
de los mismos datos y reglas que las fórmulas, sin leer sus resultados en caché ni exigir abrir
Excel para generar la base. La hoja Origen documentará las fuentes y la transformación aplicada.
Las pruebas deberán contrastar los valores de la Plantilla con las fórmulas recalculadas en Excel
en la revisión de auditoría. La hoja `Plantilla_*_Porcentajes` deberá tener valores comprobables
para la comparación con la referencia. Propuesta pendiente de confirmar entre ambos equipos.

## 4. Pasos internos

1. Leer la industria del catálogo y comprobar que coincide con la Planeación (punto 9).
2. Revisar la carpeta y localizar los seis cuadros. Si falta uno o hay uno repetido, el programa se
   detiene.
3. En cada tabulado, localizar por texto la columna de entidad, las de código, la de estrato y las
   variables (las rutas de encabezado de `analizar_bases_ce.py`). Solo se leen los renglones cuya
   entidad es «00 EUM».
4. Ubicar cada unidad por su etiqueta («Sector 23», «Subsector 484», «Rama 4841», «Clase 325110»,
   también «Sector 48-49») en la columna de su nivel. Nunca por un número suelto.
5. Clasificar los renglones de cada unidad: total, estratos de 12 o de 4, «Estratos Agrupados» o
   «99) Todos», y estrato ausente.
6. Copiar los renglones a la hoja Fuente.
7. Hojas Valores:
   - De 12 estratos a 6: 11 a 50 = estratos 4 a 7; 51 a 250 = 8 y 9; 251 y más = 10 a 12.
   - Un grupo cuyos componentes están todos publicados se suma.
   - Si falta algún componente y la unidad tiene renglón agrupado, el grupo queda «No disponible».
   - Si falta y no hay renglón agrupado, es cero real (como 323111 en 501 y más).
   - Nunca se resta el total menos los estratos visibles.
8. Determinar, para cada tema y cada unidad, el nivel más fino que se publica. De ahí salen «Solo a
   nivel rama» y «Solo en 0 a 10».
9. Hojas Porcentajes: con los numeradores y denominadores de la tabla «Cómo calculamos cada
   indicador» de la guía.
10. Plantilla: primero el bloque del rector (o el bloque «Suma de las N clases»), después las
    unidades en el orden del catálogo, cada una con Total, los 6 estratos y «0 a 10 (Hasta 2 + 3 a
    5 + 6 a 10)».
11. Comprobaciones. Si una falla, el programa se detiene sin escribir el libro.
    - Los estratos suman el total donde todos están publicados.
    - El desglose suma el rector donde no hay confidencialidad.
    - «No» + «sí» = total.
    - El total de unidades económicas de cada tema es igual al del tabulado 37.
    - Cero celdas con error, y ninguna celda vacía sin su motivo.
12. Escribir Notas, Origen y Pendientes, volver a abrir el libro para comprobarlo e imprimir su
    SHA-256.

Qué tabulado usa cada tema (las columnas se localizan por su encabezado; la letra solo sirve de
referencia):

| Tema (columnas de la Plantilla) | Cuadro | Archivo | Estratos |
|---|---|---|---|
| Unidades económicas, personal ocupado, producción bruta, remuneraciones, mujeres y hombres (D–G, I–J) | GENNCE24_02 | 37 | 12 |
| Informalidad: unidades, personal, mujeres y hombres (H, K–M) | FORINCE24_01 | 31 | 4 |
| Discapacidad (N–S) | DISCNCE24_01 | 22 | 4 |
| Tecnología digital y sus tipos (T–AD) | TICSNCE24_01 | 80 | 4 |
| Ventas e ingresos por internet (AE–AJ) | ECOMNCE24_02 | 25 | 4 |
| Financiamiento y sus fuentes (AK–AY) | CREDNCE24_01 | 18 | 4 |

## 5. Rasgos de las industrias

Todos se detectan en los datos o se leen del catálogo; ninguno es una condición con el nombre de la
industria.

| Rasgo | Cómo se maneja |
|---|---|
| **Sector o subsector** (23, 484, 492) | Se aceptan las etiquetas «Sector» y «Subsector» y los códigos de 2 a 3 dígitos (y «31-33», «48-49»). Hoy `generar_base_limpia.py` solo acepta códigos de 4 a 6 dígitos (`PATRON_HOJA_PLANTILLA` y `PATRON_CODIGO`); hay que ampliarlo (EQUIPO EXCEL) y revisar lo mismo en `revisar_variables_ce.py` (EQUIPO WORD). |
| **Industria «suma» sin rector** (Química, 15 clases) | Se arma igual que en la plantilla de la tutora: el primer bloque es «Suma de las 15 clases», como «Suma de las tres ramas» de Automotriz. Es una cifra derivada y queda documentada en Origen. Un estrato de la suma solo se calcula si las 15 clases lo publican; si no, queda «No disponible». La hoja no puede llamarse `Plantilla_<código>` porque no hay rector; habría que llamarla `Plantilla_quimica`, lo que también requiere cambiar `generar_base_limpia.py`. |
| | **Efecto en Química:** casi todos los estratos de la suma quedan «No disponible» por la confidencialidad de 325110 (en el tabulado 37 solo publica «De 1 001 y más» y «Estratos Agrupados»), 325411 y 325920; el Total de la industria sí sale completo, porque las 15 clases publican su total. |
| **Clases de dos versiones del SCIAN** (Tequila y Mezcal) | Regla del programa: cuando el catálogo usa una clase SCIAN 2018 que los Censos 2024 (SCIAN 2023) no publican, la unidad se arma con las clases SCIAN 2023 que la tabla comparativa del INEGI hace equivalentes exactamente. Para 312142 son 312144 + 312145 (Tabla comparativa I, p. 2: «p 1/2» y «p 2/2»; Tabla comparativa II, p. 20: sin marca «p»; bitácora del 30 nov, #140). La suma se documenta en Origen como cifra derivada. La correspondencia vale solo cuando es exacta; una parcial («p» del lado de la clase de 2023) va a Pendientes. La clave del catálogo (una industria integrada o dos) la decide 9.63. Nota: la Planeación dice que «los códigos 312144 y 312145 del SCIAN 2023 son referencias informativas y no se suman» y que se usa «exclusivamente la clase 312142»; aquí la suma de las dos reproduce exactamente 312142, que es la clase que pide la Planeación. Se confirma esa lectura el 1 dic, sin detener el diseño. |
| **Estratos agrupados** | Regla del paso 7. Reproduce 323120 («No disponible» en 11 a 50, 51 a 250 y 251 y más). Mensajería 4922 también trae «Estratos Agrupados». |
| **Temas solo por rama** | Se detecta por tema y por unidad (paso 8); no se supone de antemano. En Autotransporte los tabulados 80, 25, 18 y 22 sí traen 4841 y 4842 (inventario del 25 nov). En Química, decisión provisional del 30 nov: esos temas no se presentan para el total. Si un tema existe solo a nivel subsector o sector, el texto «Solo a nivel rama» no describe bien el caso, y el generador y el revisor solo aceptan tres textos. |
| **Código 23 y la clave 23 de Quintana Roo** | Dos defensas: (1) solo se leen los renglones con entidad «00 EUM», lo que quita todos los «23 Q. Roo»; (2) el código solo se reconoce con su etiqueta («Sector 23») en la columna de código. El choque del inventario venía de buscar el número suelto en todo el renglón. |
| **Universo parcial** (solo establecimientos grandes, o pequeños y medianos) | Se excluye con las frases de `analizar_bases_ce.py`. |
| **Una clase en dos industrias** (325411) | Cada industria se arma por separado (punto 9 c). |

## 6. Pruebas

1. **Referencia de Gráfica (la principal).** Correr con `--industria grafica` sobre la carpeta real
   y comparar `Plantilla_3231` y `Plantilla_3231_Porcentajes` celda por celda, emparejando por
   unidad, estrato y columna, contra `documentos/industria_grafica/IndustriaGrafica_3231_etapa2_final.xlsx`;
   también las hojas Valores. Números con la tolerancia del revisor (1e-12), textos idénticos; se
   excluyen las columnas de control (BA a BE). Esperado: 0 diferencias. Hay dos copias del libro:
   la del repo (SHA-256 `c512e0db…`) y `C:\INEGI\…\etapa2\IndustriaGrafica_3231_etapa2_final_NO_EDITAR.xlsx`
   (`37f8b6ce…`), que solo difieren en el título de B1; hay que fijar cuál es la referencia, por su
   SHA.
2. **De punta a punta.** Pasar el libro generado por `generar_base_limpia.py` y comparar la base
   celda por celda con `datos/VariablesCE_Grafica_2026-11-21.xlsx` (huella `42b39648d106`); además,
   `revisar_variables_ce.py` debe dar APROBADA.
3. Estas dos pruebas necesitan los tabulados, que están fuera del repo: la ruta se pasa como
   parámetro. Si no está, la prueba sale como OMITIDA y lo dice; no puede pasar sin correr.
4. **Casos sintéticos** (`pruebas/test_libro_ce.py`, tabulados mínimos marcados como SINTÉTICOS):
   - cero real frente a «Estratos Agrupados», y «99) Todos»;
   - tema solo por rama; tema solo en 4 estratos;
   - «Sector 23» con renglones «23 Q. Roo»; «Sector 48-49»;
   - industria suma con una clase confidencial; una clase en dos industrias;
   - clase SCIAN 2018 armada con sus equivalentes SCIAN 2023 exactos; equivalencia parcial → Pendientes;
   - universo parcial excluido;
   - errores: falta un cuadro; cuadro repetido; el total de unidades del 37 no coincide con el del
     31; un número escrito como texto;
   - algo que la Planeación no resuelve → Pendientes y código de salida 2.
5. **Catálogo contra Planeación** (punto 9 b).

## 7. Riesgos y lo que queda para decisión humana

| # | Tema | Quién decide |
|---|---|---|
| 1 | Valores o fórmulas en el libro (punto 3) | Alejandro, 1 dic |
| 2 | Nombre de la hoja y bloque «Suma» para industrias sin rector: cambia `generar_base_limpia.py` (EQUIPO EXCEL) y `revisar_variables_ce.py` (EQUIPO WORD, con acuerdo de Lázaro) | Alejandro y Lázaro, 1 dic |
| 3 | Texto para «solo a nivel subsector o sector» | Alejandro y Lázaro |
| 4 | Química: los temas por rama no se presentan para el total (decisión provisional del 30 nov) | Confirmar el 1 dic |
| 5 | Cortes de estrato fuera de la manufactura (pregunta A-4) | Tutora; mientras tanto se aplica 12 → 6 y se avisa en Pendientes |
| 6 | Las 250 celdas con denominador 0, y las marcas n.d./n.p. frente a los textos | Tutora (preguntas abiertas de la guía) |
| 7 | Clases que conservan su código pero cambian de contenido entre SCIAN 2018 y 2023 (236221 y 236222, 325310 y 325320, y algunas de Textil, según la tabla comparativa) | No afecta a este programa; sí a la comparación con la MIP 2018. Va como nota |

Otros riesgos:
- `revisar_variables_ce.py` compara la base contra un libro que ahora también sale de un programa,
  así que no comprueba que se haya leído bien el INEGI. La muestra contra el tabulado (sección 6.6)
  es indispensable.
- El tabulado 37 declara más de un millón de filas; leerlo en modo de solo lectura toma alrededor
  de un minuto. Se lee una vez por corrida.
- `buscar_industria.py`, que menciona la guía (27 nov), no está en el repo ni en las carpetas de
  trabajo; este programa lo reemplaza.

## 8. Estimación y orden (piloto de Química, 1 al 5 dic)

| Día | Trabajo | Condición para seguir |
|---|---|---|
| 1 dic | Reunión: decisiones 1 a 4. Prueba catálogo contra Planeación; lector de tabulados con sus casos sintéticos | Decisiones 1 a 4 tomadas |
| 2 dic | Hojas Fuente, Valores, Porcentajes y Plantilla para industrias con rector; Origen; comprobaciones | — |
| 3 dic | Prueba de Gráfica con 0 diferencias y prueba de punta a punta | No se empieza Química sin esto |
| 3 y 4 dic | Industria suma sin rector; cambios a `generar_base_limpia.py`; Lázaro ajusta `revisar_variables_ce.py` | — |
| 5 dic | Química de punta a punta; Lázaro revisa y hace la muestra contra el tabulado; bitácora | — |

Unas 4.5 jornadas. Si las decisiones no salen el 1 dic, Química se recorre una semana (condiciones
de la sección 6.6). El soporte para sector y subsector (Construcción, Autotransporte y Mensajería)
es alrededor de un día más, la semana del 8 dic.

## 9. La Planeación como regla base

El alcance de cada industria lo define la Planeación de la tutora
(`prompts/referencias/Planeacion_17_Industrias_2026-10-05.xlsx`, hoja `CatalogoPython`).

- **a) Industrias solo del catálogo, y el catálogo copia la Planeación.** Se agrega a cada entrada
  del catálogo `"planeacion": {"id": 12, "tipo": "suma"}`. Hace falta porque los nombres no se
  pueden emparejar con las claves: «Lavanderías y Tintorerías» es `lavanderias`, «Mensajería y
  Paquetería» es `mensajeria`, y Tequila y Mezcal hoy son dos claves.
- **b) Prueba `pruebas/test_catalogo_planeacion.py`.** Para cada industria con `incluir_calculo =
  SI` compara: los mismos códigos en el mismo orden; los roles («componente» en la Planeación
  equivale a sin rol en el catálogo); y el tipo («suma» equivale a sin rector). Comprueba también el
  SHA-256 de la copia de `prompts/referencias/`. Si falla, lista cada diferencia.
  - Las clases SCIAN 2018 de la Planeación se comparan a través de la correspondencia exacta de la
    tabla comparativa (312142 ↔ 312144 + 312145, con su página), no como diferencia.
  - Hoy quedarían dos diferencias: Cerveza y Lavanderías tienen rol rector en la Planeación y en el
    catálogo no (agregarlo cambia el texto y el agregado de Validacion; bitácora del 30 nov). Van en
    una lista `DIFERENCIAS_APROBADAS`, cada una con su motivo y su referencia en el plan. Cualquier
    otra diferencia falla, y también falla una diferencia aprobada que ya no exista, para que la
    lista no se quede vieja.
- **c) Una clase puede pertenecer a varias industrias.** Cada industria se arma por separado; no hay
  un mapa global de «a qué industria pertenece cada clase». La prueba comprueba que 325411 está en
  Química y en Farmacéutica, y que 325412 solo está en Farmacéutica (nota de la Planeación).
- **d) Lo que la Planeación no resuelve, el programa no lo decide.** Lo anota en la hoja Pendientes,
  escribe el libro sin esa parte y sale con código 2 (como el «REVISAR» del revisor). Si el
  problema impide armar la industria, no escribe el libro y sale con código 1.

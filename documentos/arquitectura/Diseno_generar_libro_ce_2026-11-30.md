# Diseño: programa que arma el libro de Censos (9.60 a)

30 nov 2026 · Alejandro (EQUIPO EXCEL) · **Diseño actualizado el 1 dic 2026 tras la revisión del EQUIPO WORD.**
El visto bueno al diseño general consta en un comentario del PR #141; la revisión formal,
la implementación y las pruebas de integración siguen pendientes.

El programa hace, para cualquier industria, el paso que se hizo a mano para Gráfica: arma el libro
con la hoja `Plantilla_<identificador>` a partir de los tabulados de los Censos Económicos 2024. Lo que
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
| `Plantilla_<identificador>` y `Plantilla_<identificador>_Porcentajes` | El acomodo de Calzado para manufactura: 6 estratos y el renglón extra «0 a 10». El identificador es el código del rector o la clave del catálogo si no hay rector. Fuera de la manufactura los cortes ya están decididos: los mismos 6 estratos (acuerdo del 2 dic, punto 7); solo queda pendiente el nombre de los tamaños en el Word (A-4). Las marcas definitivas siguen pendientes. |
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
   «99) Todos», y estrato ausente. Si falta el total de una unidad requerida, registrar el
   caso en Pendientes; no inventar el total ni tratarlo como cero. Aplicar el criterio de salida
   del punto 9 d según el impacto en la industria.
6. Copiar los renglones a la hoja Fuente.
7. Hojas Valores:
   - Para manufactura, de 12 estratos a 6: 11 a 50 = estratos 4 a 7; 51 a 250 = 8 y 9;
     251 y más = 10 a 12. Fuera de la manufactura se conservan los mismos 6 estratos, con los
     mismos cortes: los Censos usan los mismos cortes de personal ocupado en todos los sectores
     (comprobado en 23, 492 y 484) y la base conserva los mismos estratos; A-4 queda solo para
     el nombre de los tamaños en el Word. Acuerdo de Alejandro y Lázaro del 2 dic 2026
     (PLAN_EQUIPO.md, bitácora, anotación del 2 dic en la fila del 2026-12-01 del EQUIPO WORD,
     rama `revisor-sector-np`). Los temas publicados en cuatro estratos no se desagregan por
     estimación.
   - Sumar solo variables absolutas aditivas de grupos con componentes disponibles y
     compatibles; los porcentajes se calculan después, con los totales correspondientes.
   - Si falta algún componente y la unidad tiene renglón agrupado, el grupo queda «No disponible».
   - Un cero explícitamente publicado es cero real. Si un estrato no tiene renglón y la unidad
     no trae «Estratos Agrupados» ni «99) Todos», vale 0 solo si los estratos presentes suman
     el Total de la unidad en unidades económicas, personal ocupado y producción bruta total,
     con suma y Total redondeados los dos a 3 decimales (`round(suma, 3) == round(total, 3)`):
     el INEGI publica la producción en millones de pesos con 3 decimales y los conteos en
     enteros. Es la misma regla que las hojas Valores del generador (#151) y el estrato vacío
     de la base (#152). El 0 es una cifra derivada y su cuadre se registra en Origen. Si no
     cuadra, el estrato queda no disponible, con aviso (unidad, estratos y variable) y el
     motivo en Pendientes. Un grupo con algún componente no disponible no se suma parcialmente.
   - Nunca se resta el total menos los estratos visibles.
8. Determinar, para cada tema y cada unidad, el nivel y los estratos efectivamente publicados.
   Registrar el motivo de no disponibilidad sin atribuir valores de niveles superiores a sus
   componentes. Conservar las convenciones vigentes de Gráfica hasta acordar nuevas marcas.
9. Hojas Porcentajes: con los numeradores y denominadores de la tabla «Cómo calculamos cada
   indicador» de la guía. Si el denominador es cero, no calcular el porcentaje (tampoco 0/0);
   registrar el estado de porcentaje indefinido y su motivo en Origen y Pendientes. Si falta
   un insumo, conservar su estado de no disponibilidad. No escribir errores de división.
   La marca de presentación queda pendiente de F-3/A-8.
10. Plantilla: primero el bloque del rector (o el bloque «Suma de las N clases»), después las
    unidades en el orden del catálogo, cada una con Total y los estratos autorizados; en
    manufactura, los 6 estratos y «0 a 10 (Hasta 2 + 3 a 5 + 6 a 10)».
11. Comprobaciones. Si una falla, el programa se detiene sin escribir el libro.
    - Los estratos suman el total donde todos están publicados.
    - El desglose suma el rector solo cuando representa una partición exhaustiva y disjunta,
      con todos sus componentes disponibles.
    - «No» + «sí» = total cuando ambas cifras están disponibles y corresponden al mismo universo.
    - El total de unidades económicas de cada tema es igual al del tabulado 37 cuando se
      publica al mismo nivel y universo. Una comprobación no evaluable se registra con su motivo;
      no equivale a una prueba superada.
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
| **Sector o subsector** (23, 484, 492) | Admitir los niveles SCIAN de 2 a 6 dígitos y los sectores compuestos «31-33», «48-49» como texto, sin inferir el nivel por una búsqueda de números sueltos. Alcance de integración pendiente: `generar_base_limpia.py` (4 a 6 dígitos, verificado en `main` el 9 dic 2026: `PATRON_HOJA_PLANTILLA` y `PATRON_CODIGO` con `\d{4,6}`), `ejecutar.py` (revisar `codigos_por_nivel`, incluido Sector), motor CE y gráficas (EQUIPO EXCEL). DEPENDENCIA EQUIPO WORD: comprobar y adaptar `revisar_variables_ce.py` y lectores posteriores. Probar la cadena completa; no se presupone soporte actual. |
| **Industria «suma» sin rector** (Química, 15 clases) | Contrato propuesto: `Plantilla_<clave_catalogo>` y su pareja `_Porcentajes`; para Química, `Plantilla_quimica`. Primer bloque «Suma de las N clases», con N obtenido del catálogo (15 en Química); luego las clases en su orden (como el precedente «Suma de las tres ramas» de Automotriz). El agregado se identifica por separado de las unidades SCIAN y no se vuelve a sumar como componente. Sumar cada variable absoluta aditiva por estrato solo si todos sus componentes tienen valor disponible (incluido cero comprobado) y unidad y universo compatibles; si no, dejar el agregado no disponible. Calcular los porcentajes sobre los absolutos agregados, no sumar porcentajes. Registrar la suma en Origen. El enfoque de nombrar por clave tiene visto bueno de Lázaro; el contrato completo requiere confirmación de ambos equipos y pruebas del generador de base y del revisor. |
| | **Efecto en Química:** casi todos los estratos de la suma quedan no disponibles por confidencialidad de 325110 (tabulado 37: «De 1 001 y más» y «Estratos Agrupados»), 325411 y 325920. Según el inventario, las 15 clases publican su total en el tabulado 37; esto permite calcular los totales de las variables disponibles de ese cuadro, no implica cobertura de todos los temas. No completar faltantes con diferencias respecto del total. |
| **Clases de dos versiones del SCIAN** (Tequila y Mezcal) | La tabla comparativa identifica la correspondencia de 312142 (2018) con 312144 y 312145 (2023): Tabla comparativa I, p. 2 («p 1/2» y «p 2/2»), Tabla comparativa II, p. 20 (sin «p»); bitácora del 30 nov, #140. La equivalencia de clasificación no autoriza por sí sola la suma estadística. La Planeación dice que las dos claves nuevas son referencias informativas y no se suman. No construir ni publicar un agregado 312142 con estas clases hasta que la tutora resuelva F-1/9.63; registrar el caso en Pendientes. Si se autoriza, exigir cobertura exacta, no solapamiento, mismo universo y datos disponibles para cada suma, con trazabilidad. Las equivalencias parciales siguen pendientes. Esta decisión afecta a Tequila y Mezcal, no al piloto de Química ni a otras industrias. |
| **Estratos agrupados** | Regla del paso 7. Reproduce 323120 («No disponible» en 11 a 50, 51 a 250 y 251 y más). Mensajería 4922 también trae «Estratos Agrupados». |
| **Temas solo por rama** | Detectar por tema y unidad (paso 8). En Autotransporte los tabulados 80, 25, 18 y 22 sí traen 4841 y 4842 (inventario del 25 nov). Para Química, esos cuatro temas solo se publican por rama; no atribuir datos de ramas con clases ajenas ni presentar la cobertura parcial como total. Propuesta provisional: omitirlos del agregado hasta la respuesta de F-2. Para otros niveles, documentar el nivel real de publicación; Lázaro reporta aprobación de `n.p.`, pero falta precisar su alcance frente a los textos vigentes y A-8. |
| **Código 23 y la clave 23 de Quintana Roo** | Dos defensas: (1) solo se leen los renglones con entidad «00 EUM», lo que quita todos los «23 Q. Roo»; (2) el código solo se reconoce con su etiqueta («Sector 23») en la columna de código. El choque del inventario venía de buscar el número suelto en todo el renglón. |
| **Universo parcial** (solo establecimientos grandes, o pequeños y medianos) | Se excluye con las frases de `analizar_bases_ce.py`. |
| **Una clase en dos industrias** (325411) | Cada industria se arma por separado (punto 9 c). |

**Estados del dato (contrato lógico, no marcas definitivas):** distinguir valor disponible
(incluido cero comprobado), confidencialidad/agrupación, no publicación al nivel requerido,
porcentaje indefinido por denominador cero y ausencia sin causa comprobada. Registrar la causa
por separado del valor y no convertir ninguno de los cuatro últimos estados en cero. Las
marcas de presentación en Excel, gráficas y Word se acordarán en A-8/F-3 y se probará su
compatibilidad con los lectores. No cambiar las convenciones vigentes por una etiqueta no aprobada.

## 6. Pruebas

1. **Referencia de Gráfica (la principal).** Correr con `--industria grafica` sobre la carpeta real
   y comparar `Plantilla_3231` y `Plantilla_3231_Porcentajes` celda por celda, emparejando por
   unidad, estrato y columna, contra `documentos/industria_grafica/IndustriaGrafica_3231_etapa2_final.xlsx`;
   también las hojas Valores (comparar los resultados recalculados de las fórmulas en la
   revisión de auditoría, no leer cachés inexistentes). Las cifras absolutas, también al
   comparar lo que Excel recalcula contra lo que da Python, se comparan redondeadas a los
   decimales que publica el INEGI: 3 en millones de pesos (producción bruta total y
   remuneraciones) y enteros en unidades económicas, personal ocupado, mujeres y hombres.
   Motivo: en Construcción, subsector 237, «De 11 a 50», la producción bruta total da
   55 352.941 en Python y 55 352.941000000006 en Excel (una unidad en la última cifra binaria,
   por cómo acumula SUMAR.SI.CONJUNTO), y una tolerancia fija de 1e-12 no lo absorbe. Una
   diferencia en la última cifra publicada sí cuenta. Los porcentajes, que calcula el
   programa, se comparan de dos formas: el valor exacto, con la tolerancia del revisor
   (1e-12), y además el porcentaje publicado (un decimal, con el ROUND de Excel, mitad hacia
   arriba; 9.29), que debe ser idéntico entre Excel y Python.
   Textos idénticos; se excluyen las columnas de control (BA a BE). Esperado: 0 diferencias.
   Se propone fijar como
   referencia reproducible la copia versionada del repo (prefijo SHA-256 `c512e0db…`), no la
   copia local `C:\INEGI\…\etapa2\IndustriaGrafica_3231_etapa2_final_NO_EDITAR.xlsx`
   (`37f8b6ce…`). Registrar el SHA-256 completo y el commit de la copia elegida antes de ejecutar
   la prueba; confirmar la elección entre ambos equipos. Si una diferencia revela un criterio
   anterior no sustentado (por ejemplo, un cero inferido por ausencia), documentarla y resolverla
   con evidencia, sin forzar la cifra ni cambiar la referencia para obtener cero diferencias.
2. **De punta a punta.** Pasar el libro generado por `generar_base_limpia.py` y comparar la base
   celda por celda con `datos/VariablesCE_Grafica_2026-11-21.xlsx` (huella `42b39648d106`); además,
   `revisar_variables_ce.py` debe dar APROBADA.
3. Estas dos pruebas necesitan los tabulados, que están fuera del repo: la ruta se pasa como
   parámetro. Si no está, la prueba sale como OMITIDA y lo dice; no puede pasar sin correr.
4. **Casos sintéticos** (`pruebas/test_libro_ce.py`, tabulados mínimos marcados como SINTÉTICOS):
   - cero publicado; estrato ausente que cuadra con 3 decimales (incluido un caso que en float
     no cuadra, del tipo 48 083.823000000004) frente a uno que no cuadra por 0.001;
     «Estratos Agrupados» y «99) Todos»; comprobar que no se producen ceros ni sumas parciales
     a partir de componentes no disponibles;
   - tema solo por rama; tema solo en 4 estratos;
   - «Sector 23» con renglones «23 Q. Roo»; «Sector 48-49»; niveles de 2 a 6 dígitos y
     claves compuestas en toda la cadena;
   - industria suma con una clase confidencial; una clase en dos industrias; nombre de hoja y
     bloque agregado sin doble conteo, compatibles con el generador y el revisor;
   - equivalencia SCIAN exacta sin autorización de suma y equivalencia parcial → Pendientes;
     prueba de suma condicionada a autorización explícita;
   - denominador cero, insumo ausente y numerador cero con denominador positivo: estados distintos;
   - ausencia de total de la unidad y cortes distintos de los 6 estratos acordados: no producir
     agregados definitivos;
   - trazabilidad de varias fuentes, fórmula y unidad de medida hasta cada celda de destino;
   - universo parcial excluido;
   - errores: falta un cuadro; cuadro repetido; el total de unidades del 37 no coincide con el del
     31; un número escrito como texto;
   - algo que la Planeación no resuelve → Pendientes y código de salida 2.
5. **Catálogo contra Planeación** (punto 9 b).

## 7. Riesgos y lo que queda para decisión humana

| # | Tema | Quién decide |
|---|---|---|
| 1 | Valores en Plantilla; fórmulas en Valores y Porcentajes (punto 3) | Confirmación de ambos equipos de la propuesta del EQUIPO WORD |
| 2 | Nombre de hoja y bloque «Suma»; generador de base y revisor | Enfoque por clave con visto bueno de Lázaro; contrato completo y pruebas pendientes de ambos equipos |
| 3 | Texto o marca para no publicación a nivel requerido | Precisar alcance de `n.p.` reportado como aprobado por Lázaro; A-8 |
| 4 | Química: omisión provisional de cuatro temas del agregado (F-2) | Tutora |
| 5 | Nombre de los tamaños fuera de la manufactura (A-4) | Tutora; no bloquea la clasificación: los 6 estratos ya están acordados (2 dic, punto 7) |
| 6 | Porcentajes indefinidos y marcas de faltantes (A-8/F-3); recuento reportado de 250 celdas pendiente de evidencia reproducible | Tutora decide presentación; los equipos documentan el estado y comprueban el recuento |
| 7 | Clases que conservan su código pero cambian de contenido entre SCIAN 2018 y 2023 (236221 y 236222, 325310 y 325320, y algunas de Textil, según la tabla comparativa) | No afecta a este programa; sí a la comparación con la MIP 2018. Va como nota |
| 8 | Autorizar o no la suma de Tequila y Mezcal (F-1/9.63) | Tutora; bloquea solo esa decisión de la industria |
| 9 | Concepto de personal informal por sexo (F-4): composición del personal informal o tasa por sexo | Tutora; mantener la metodología vigente identificada, sin cambiar el denominador por inferencia |
| 10 | Referencia de Gráfica y SHA-256 completo (punto 6) | Confirmación y verificación de ambos equipos |

Otros riesgos:
- `revisar_variables_ce.py` compara la base contra un libro que ahora también sale de un programa,
  así que no comprueba que se haya leído bien el INEGI. La muestra contra el tabulado (sección 6.6)
  es indispensable.
- El tabulado 37 declara más de un millón de filas; leerlo en modo de solo lectura toma alrededor
  de un minuto. Se lee una vez por corrida.
- `buscar_industria.py`, que menciona la guía (27 nov), no está en el repo ni en las carpetas de
  trabajo; este programa lo reemplaza.

## 8. Orden de trabajo y condiciones del piloto

Las fechas las fija el calendario de PLAN_EQUIPO.md (§6.6, PR #139); este diseño no lleva
fechas propias. Aquí solo va el orden de las tareas y la condición para pasar a la siguiente.

| Orden | Trabajo | Condición para seguir |
|---|---|---|
| 1 | Cerrar observaciones al diseño; revisión del lector (#142) y del catálogo (#140) | Contratos técnicos documentados, pendientes humanos identificados |
| 2 | Consultas a la tutora (#144); avanzar en Fuente, Valores, Porcentajes, Plantilla, Origen y comprobaciones | No aplicar decisiones metodológicas sin autorización |
| 3 | Prueba de Gráfica y de punta a punta | Resolver diferencias con evidencia antes del piloto de Química |
| 4 | Industria sin rector; adaptar `generar_base_limpia.py`; DEPENDENCIA EQUIPO WORD: adaptar `revisar_variables_ce.py` | Contrato de intercambio confirmado y probado |
| 5 | Piloto de Química, revisión independiente de base y muestra contra tabulados; bitácora | Base aprobada antes de incorporarla manualmente a `datos/` |

Separar la revisión de la base (revisor independiente y muestra manual de total y al menos dos
estratos por tema cuando existan) de la revisión visual posterior del Word. Quien arma una
base no revisa su propia industria; acordar autor y revisor del piloto en §6.6, sin confundir
la autoría del generador con la de cada base. La revisión del Word no sustituye la de la base.
Si en la fecha que fije el calendario (§6.6) no se completa el piloto, informar a la tutora y
acordar el plan alternativo. Una decisión que solo afecte a Tequila y Mezcal no detiene el
piloto ni las demás tareas.
El soporte para Construcción, Autotransporte y Mensajería ya no depende de los cortes de A-4
(usan los mismos 6 estratos, acuerdo del 2 dic, punto 7); de A-4 solo depende el nombre de los
tamaños en el Word. Depende además de las pruebas de integración de niveles. No se da por
completado por el mero soporte del lector.

## 9. La Planeación como regla base

El alcance de cada industria lo define la Planeación de la tutora
(`prompts/referencias/Planeacion_17_Industrias_2026-10-05.xlsx`, hoja `CatalogoPython`).

- **a) Industrias solo del catálogo, y el catálogo copia la Planeación.** Se agrega a cada entrada
  del catálogo `"planeacion": {"id": 12, "tipo": "suma"}`. Hace falta porque los nombres no se
  pueden emparejar con las claves: «Lavanderías y Tintorerías» es `lavanderias`, «Mensajería y
  Paquetería» es `mensajeria`, y Tequila y Mezcal hoy son dos claves (depende de 9.63: si la
  tutora resuelve otra cosa, cambia).
- **b) Prueba `pruebas/test_catalogo_planeacion.py`.** Para cada industria con `incluir_calculo =
  SI` compara: los mismos códigos en el mismo orden; los roles («componente» en la Planeación
  equivale a sin rol en el catálogo); y el tipo («suma» equivale a sin rector). Comprueba también el
  SHA-256 de la copia de `prompts/referencias/`. Si falla, lista cada diferencia.
  - Las clases SCIAN 2018 de la Planeación se comparan a través de la correspondencia exacta de la
    tabla comparativa (312142 ↔ 312144 + 312145, con su página) para documentar la equivalencia
    de clasificación. No confundir esta comparación del catálogo (#140) con permiso para sumar
    datos CE; la agregación de Tequila y Mezcal queda condicionada a F-1/9.63.
  - Con el #140 (fusionado) la prueba trae tres diferencias aprobadas en
    `DIFERENCIAS_APROBADAS`, cada una con su motivo y su referencia en el plan:
    Cerveza (312120) y Lavanderías (8122) tienen rol rector en la Planeación y en el catálogo no
    (agregarlo cambia el texto y el agregado de la hoja Validacion del Excel MIP; bitácora del
    30 nov); y Tequila y Mezcal: la Planeación pide una industria con la clase 312142 (SCIAN
    2018), los Censos 2024 publican 312144 y 312145 (SCIAN 2023) y el catálogo las tiene como
    dos entradas (pendiente 9.63; tabla comparativa SCIAN, bitácora del 30 nov). Cualquier otra
    diferencia falla, y también falla una diferencia aprobada que ya no exista, para que la
    lista no se quede vieja.
- **c) Una clase puede pertenecer a varias industrias.** Cada industria se arma por separado; no hay
  un mapa global de «a qué industria pertenece cada clase». La prueba comprueba que 325411 está en
  Química y en Farmacéutica, y que 325412 solo está en Farmacéutica (nota de la Planeación).
- **d) Lo que la Planeación no resuelve, el programa no lo decide.** Lo anota en la hoja Pendientes,
  escribe el libro sin esa parte y sale con código 2 (como el «REVISAR» del revisor). Si el
  problema impide armar la industria, no escribe el libro y sale con código 1.

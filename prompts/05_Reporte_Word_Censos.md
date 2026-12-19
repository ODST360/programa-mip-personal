| **Etapa**       | Etapa 3, segundo capítulo del Word: Censos Económicos                    |
|-----------------|------------------------------------------------------------------------|
| **Versión**     | 0.12, 18 de diciembre de 2026 (validación de las maquetas del 9 dic, `documentos/Validacion_maquetas_vs_Word_2026-12-18.md`): las oraciones de las secciones 3 y 7 se copian palabra por palabra de las maquetas revisadas: «la tecnología más utilizada fueron los buscadores con el X por ciento» (antes «fue «Buscadores»»; con otra tecnología se conserva la forma anterior, pendiente T-3) y «la fuente principal de financiamiento fueron Bancos y Cajas de ahorro popular» (antes «las fuentes principales…»). Siguen sin copiarse, a la espera de la tutora, la oración y el título de los ingresos por internet (advertencia 1, T-2), la de discapacidad (T-4) y «se observa que… grandes» de tecnología por tamaño (T-5). 0.11, 24 de noviembre de 2026 (precisada el 27 nov con la revisión de Alejandro al #132): regla de los estratos que faltan en las oraciones por unidad de las secciones 2, 6, 10 y 11 (si los estratos presentes no suman las unidades del Total, la oración no se escribe; 323120 y Hule 326212; las de las secciones 3 y 7 usan solo el Total y se siguen escribiendo), sección "Galerías por unidad". 0.10, 4 de noviembre de 2026: repaso "la VF manda" de la prosa del capítulo (tabla de plantillas de la hoja `Oraciones` y "Oraciones por clase de lectura directa"): la oración de la industria empieza con "En {IND},"; pequeñas, medianas y grandes sin el rango y en orden de tamaño; la excepción de la tendencia en una segunda oración ("Sin embargo, …"); financiamiento con el sujeto primero; "en todos los estratos"; última cifra con "por ciento" en las secciones 8 y 12. Se conservan, por lo que mide cada indicador, la lectura de ingresos por internet (advertencia 1) y "establecimientos que contrataron personal con discapacidad". 0.9, 3 de noviembre de 2026: oraciones comparativas por unidad de las secciones 2, 3, 4, 6, 7, 10 y 11 (E20; ver "Secciones por clase"). 0.8, 2 de noviembre de 2026: secciones por clase según la maqueta VF (pp. 47 a 88): en la sección 1, una oración por unidad con la propuesta por unidad de la hoja `Oraciones` (rótulos con el código entre paréntesis, PR #89 del EQUIPO EXCEL); en las secciones 1 a 7, 10 y 11, la galería de gráficas o tablas por unidad (PR #89 a #91) y, mientras la etapa 1 no escriba sus oraciones comparativas por unidad, un solo [PENDIENTE] por sección; ver "Secciones por clase". También el 2 de noviembre: la gráfica de ventas por internet de la industria (fila 4) lleva la barra Total, como la maqueta VF p. 59 (commit de Alejandro y rama `ce-total-p59-solo`). 0.7, 23 de octubre de 2026, completada el 27 (0.7: la regla de ventas por internet de la hoja `Oraciones` pasa al promedio simple de los estratos, C7a del 22 oct 2026, PR #64, y `FACTOR_VENTAS` desaparece; oraciones por clase de lectura directa en las secciones 5, 8 y 12 según la maqueta VF de Calzado, tarea W-D Censos; ver "Oraciones por clase"). 0.6, 19 de octubre de 2026 (0.6: las ocho oraciones comparativas se leen de la hoja `Oraciones` del Excel 01 (E11, decisión C-9) y el Excel 01 trae además la hoja `Importancia_clases` (E13); criterios acordados por Lázaro y Alejandro el 19 oct 2026, POR REVISAR con la tutora, PLAN 9.43. 0.5: el capítulo ya está programado en `reporte_mip.py` siguiendo la estructura de abajo, sección "Cómo lo hace el programa"; corrige "diez PNG" a doce; 0.4 rehace la estructura según la maqueta de cemento y escribe lo que el Word necesita del Excel de Censos, propuesta de contrato C-6; abre C-9 y C-10; 0.3 registra las decisiones C-1 a C-5 y C-8, el alcance, lo que queda pendiente y las advertencias guardadas, a partir de la maqueta de cemento; 0.1 del 24 sep; 0.2 agrega el origen de cada indicador y corrige las oraciones de informalidad, tecnologías, financiamiento e ingresos por internet para que digan lo que el motor calcula). Sigue siendo BORRADOR hasta que la tutora y la responsable lo aprueben y el EQUIPO EXCEL acepte la petición C-6; lo que ya está programado se describe en "Cómo lo hace el programa" |
| **Programa**    | Función `capitulo_censos`, desde el 22 oct 2026 en el módulo `word/censos.py` (hasta el 1 nov 2026, `word_censos.py` en la raíz) que importa `reporte_mip.py` (tarea W-A; antes estaba dentro de `reporte_mip.py`; 29 sep 2026, rama `word-censos-capitulo`): el capítulo va en el mismo Word por industria, después de las ocho secciones de MIP (decisión C-3) |
| **Responsable** | EQUIPO WORD (PLAN_EQUIPO.md, sección 3)                                |

# Para qué es este documento

El capítulo de cadenas de valor (etapas 1 a 3, prompts 01 a 03) ya está resuelto: el
programa calcula la MIP, dibuja las gráficas y arma el Word por industria. En paralelo,
`ejecutar.py` genera desde hace meses **12 indicadores de Censos Económicos por
industria**, que hoy solo existen como archivos de Excel: nadie los ha llevado a un
documento.

Este borrador propone cómo hacerlo. No es un contrato todavía: es lo que el EQUIPO WORD
llevaría a la reunión para que la responsable apruebe, corrija o descarte. Todo lo que
requiere su decisión está en la última sección.

# De dónde sale la propuesta

**Antecedente.** Desde el 29 sep 2026 manda la maqueta de cemento (C-1): donde esta sección
diga otra cosa, vale la sección "Estructura según la maqueta". Se conserva para saber de
dónde venía la versión 0.1.

De dos lugares, no de la imaginación:

1. **`prompts/referencias/TextilConfPublicado.pdf`**, el estudio publicado por el INEGI
   "Conociendo la industria textil y de la confección" (Colección de estudios sectoriales
   y regionales, 2024). Su índice muestra que el capítulo "Cadenas de valor" (páginas 17
   a 24) es exactamente el que ya replicamos, y que **justo después vienen los capítulos
   hechos con Censos Económicos**: "Características de las unidades económicas" (25),
   "Tamaño de los establecimientos" (26), "Personal ocupado según sexo" (30) y
   "Capacitación" (32). Esas páginas son la maqueta natural de lo que falta.
2. **Los 12 Excel que el programa ya genera**, cuya estructura se revisó indicador por
   indicador para no proponer ninguna sección que no tenga datos detrás.

Tres patrones que se copian del documento publicado:

- **Pregunta de sí o no** (página 32, "¿Se dio capacitación al personal ocupado?"): barras
  apiladas al 100 % con dos series, "Sí" y "No", y el porcentaje dentro de cada tramo. Es
  la forma de todos nuestros indicadores de tecnología digital, ventas por internet,
  financiamiento y discapacidad.
- **Reparto por tamaño** (página 26): barras agrupadas con tres series —unidades
  económicas, personal ocupado y producción bruta— sobre los cuatro tamaños de
  establecimiento. Es exactamente nuestro indicador 01.
- **Composición por sexo** (página 30): barras apiladas al 100 %, mujeres y hombres.

Y tres detalles de forma que ahí cambian respecto a nuestro capítulo de MIP: el título de
la gráfica lleva las unidades **en paréntesis y en el renglón de abajo** ("(Porcentaje)"),
la fuente dice **"Fuente: INEGI. Censos Económicos, 2019."** en vez de la de la Matriz, y
la nota que define un concepto va con asterisco al pie de la página.

# Entrada y salida propuestas

- **Entrada**: la carpeta `Indicadores_CE/` de la industria, con sus 12 Excel. La genera
  `ejecutar.py` con las opciones 1 o 3, en `resultados/<Industria>/Indicadores_CE/`.
- **Salida**: el mismo Word por industria que ya genera `reporte_mip.py`, en `resultados/Reportes_Word/`, con el capítulo de Censos añadido (C-3).
- **Gráficas**: doce PNG del EQUIPO EXCEL en `Indicadores_CE/graficas/` (ver "Lo que el
  Word necesita del Excel de Censos").
- Los archivos se localizan por su **número de orden** (`01_`, `02_`, …), nunca por el
  nombre completo, porque el resto del nombre varía
  (`01_Estratos_Cerveza_COMPLETO_Formateado.xlsx`, `09_Por_sexo_Cerveza_ajustado_FINAL…`).
- Igual que el Word de MIP: el programa **no calcula nada**. Lee los porcentajes que ya
  están en los Excel y solo los presenta. Si un dato falta, se omite la oración y se avisa.

# Estructura según la maqueta (29 de septiembre de 2026)

Sustituye a la estructura de siete u ocho secciones de la versión 0.3, que se escribió
antes de tener la maqueta. Todo sale de `documentos/Maqueta Cemento26.docx`, capítulo
"Características de las unidades económicas" y la parte de "Personal ocupado" hecha con
Censos. Cifras de ejemplo: cemento, comprobadas contra los Excel CE el 29 sep 2026.

**Nivel de detalle.** La maqueta repite casi cada sección para la rama y para cada una de
sus cinco clases. Por ahora el Word hace solo el agregado de la industria: el primer bloque
de cada Excel, el que en la hoja `Rama_y_clases_detectadas` del indicador 01 lleva el
orden 1 ("Rama 3273 …", "Suma de las tres ramas", etc.). La repetición por clase espera la
decisión de la advertencia guardada 2 (P-7). Las gráficas de los indicadores 05, 09 y 12
sí muestran la rama y sus clases juntas, porque así están en la maqueta al nivel de la
industria.

**Forma de cada sección**, como en la maqueta: encabezado; párrafo; título de la gráfica
en negrita y centrado; las unidades entre paréntesis en el renglón de abajo; la gráfica o
tabla; la nota, si la hay; y la fuente "Fuente: INEGI. Censos Económicos (CE), 2024.".
`<industria>` es el nombre adaptativo que ya usa el capítulo de MIP (pendiente 9.8).

**Tipos de oración.** *Lectura*: la cifra se copia de una celda, sin tocarla. *Texto
fijo*: igual para todas las industrias. *Comparativa*: la maqueta compara estratos o
elige el mayor. El Word no puede hacerlo por el contrato del 28 sep 2026 (PLAN_EQUIPO.md,
5.4). Desde el 19 oct 2026 (decisión C-9, tareas E11 y W8) la comparación la hace la etapa
1 y la escribe en la hoja `Oraciones` del Excel 01, un campo por oración; el Word solo pone
el valor en la plantilla (ver "Oraciones comparativas: hoja Oraciones", abajo). Si la hoja
o el valor faltan, el Word escribe un marcador [PENDIENTE] y lo avisa en consola.

| # | Encabezado de la maqueta | Oración de la maqueta (cemento) | Tipo | Gráfica o tabla (indicador, hoja, PNG) |
|---|---|---|---|---|
| 0 | Número de unidades económicas | "creció de 4,847 en 2003, a 7,568 en 2025" | PENDIENTE, NO ahora | Serie de cinco Censos más el DENUE; no está en los Excel. La sección se omite y la consola lo avisa. |
| 1 | Tamaño según el personal ocupado | (a) Tabla de rangos: Micro hasta 10 personas, Pequeñas de 11 a 50, Medianas de 51 a 250, Grandes de 251 y más; nota "Acuerdo por el que se establece la estratificación de las micro, pequeñas y medianas empresas. Publicado por la Secretaría de Economía en el Diario Oficial de la Federación."; fuente "Secretaría de Economía. Diario Oficial de la Federación el 30 de junio de 2009." (b) "la producción bruta y el personal ocupado se concentran principalmente en las unidades económicas pequeñas, medianas y grandes" | (a) Texto fijo (ver C-10). (b) Comparativa, leída de la hoja Oraciones (E11) | Columnas agrupadas, tres series (unidades económicas, personal ocupado, producción bruta) sobre los seis estratos agrupados en cuatro tamaños, sin Total. "Unidades económicas de `<industria>`, por estrato de personal" / "(Porcentaje)". 01, `TablasCon100`. `ce01_tamano.png`. Desde el 2 nov 2026, además, una oración y una gráfica por unidad (ver "Sección 1 por clase") |
| 2 | ¿Quiénes utilizaron algún tipo de tecnología digital? | "conforme aumenta el tamaño de las unidades económicas se incrementa el uso de tecnologías digitales" | Comparativa, leída de la hoja Oraciones (E11) | Columnas, "Total de la actividad" y seis estratos. "Establecimientos que utilizaron algún tipo de tecnología digital en `<industria>`, por estrato de personal" / "(Porcentajes respecto al total de cada estrato)". 02, `Hoja1`. `ce02_tecnologia.png`. No se genera para las industrias en espera (9.13) |
| 3 | Tipo de tecnología digital utilizada | "la tecnología más utilizada fueron los buscadores con el 88.5 por ciento. En la tabla siguiente se observa el grado de utilización tecnológica según el tamaño del establecimiento." | Comparativa, leída de la hoja Oraciones (E11): elegir la más usada. La segunda oración es texto fijo | Tabla: tipos de tecnología por Total de la actividad y seis estratos, en el orden del Excel; nota "Los porcentajes no suman cien debido a respuestas múltiples.". "Tipo de tecnología digital utilizada en `<industria>`, por estrato de personal" / "(Porcentajes respecto a las unidades económicas que utilizaron tecnología digital en cada estrato)", no el de la maqueta (advertencia 4). 06, `Tablas`, primer bloque. `ce06_tipos_tecnologia.png` |
| 4 | ¿Quiénes realizaron ventas por internet? | "las unidades económicas pequeñas, medianas y grandes fueron las que realizaron más ventas por internet" | Comparativa, leída de la hoja Oraciones (E11) | Columnas, Total y seis estratos, como la maqueta VF de Calzado (p. 59, Total 3.9; desde el 2 nov 2026, rama de Alejandro `alejandro/ce-total-p59`: hasta entonces iba sin Total, como la maqueta anterior). "Establecimientos que realizaron ventas por internet de `<industria>`, por estrato de personal" / "(Porcentajes respecto al total de cada estrato)". 03, `Hoja1`. `ce03_ventas_internet.png` |
| 5 | Ingresos por las ventas en internet. El Word pone "Ingresos de las unidades económicas que venden por internet", por la advertencia 1 | La de la maqueta está mal leída (advertencia 1). Propuesta: "En `<industria>`, las unidades económicas que realizaron ventas por internet concentraron el 44.1 por ciento de los ingresos totales." | Lectura: fila `Total`, columna `%` | Columnas, Total y seis estratos. Título propuesto, por la misma advertencia: "Ingresos de las unidades económicas que realizaron ventas por internet respecto al total de los ingresos de `<industria>`, por estrato de personal" / "(Porcentajes respecto al total de cada estrato)". 08, `Tablas`. `ce08_ingresos_internet.png` |
| 6 | ¿Quiénes obtuvieron financiamiento? | "la proporción de establecimientos que obtuvieron financiamiento se incrementa conforme aumenta el tamaño de las unidades económicas, con excepción de las grandes que presentan un porcentaje menor a las medianas" | Comparativa, leída de la hoja Oraciones (E11) | Columnas, Total y seis estratos. "Establecimientos que obtuvieron financiamiento en `<industria>`, por estrato de personal" / "(Porcentaje)". 04, `Hoja1`. `ce04_financiamiento.png` |
| 7 | Fuentes de financiamiento | "la fuente principal de financiamiento fueron Bancos y Cajas de ahorro popular" | Comparativa, leída de la hoja Oraciones (E11): elegir las principales | Tabla: fuentes por Total de la actividad y seis estratos, en el orden del Excel; nota de respuestas múltiples. "Fuentes de financiamiento de `<industria>`, por estrato de personal" / "(Porcentajes respecto a las unidades económicas que obtuvieron financiamiento en cada estrato)", no el de la maqueta (advertencia 4). 07, `Tablas`, primer bloque. `ce07_fuentes_financiamiento.png` |
| 8 | Establecimientos que operan bajo un esquema informal | Texto fijo: "De acuerdo con la definición de los Censos Económicos, las unidades económicas que operan bajo un esquema de informalidad son aquellas [la maqueta dice "aquellos"; se corrige la concordancia] que tienen hasta 5 personas ocupadas y que cumplen las condiciones de informalidad que están mencionadas abajo." Después de la gráfica, la definición censal en siete viñetas, copiada de la maqueta | Texto fijo; sin cifra en el texto | Columnas, una por renglón de la hoja (el agregado y cada clase). "Establecimientos que operan bajo un esquema informal en `<industria>` (hasta 5 personas)" / "(Porcentaje)". 05, `Tabla`. `ce05_informales.png` |
| — | Personal ocupado: puestos de trabajo e índice | "se registraron 74,873 puestos de trabajo…" | PENDIENTE, NO ahora | Sistema de Cuentas Nacionales y EMIM, no Censos. Se omite |
| 9 | Personal ocupado según sexo | "La participación de las mujeres en el personal ocupado de `<industria>` fue de 12.3% y de los hombres 87.7 por ciento." | Lectura: renglón del agregado, columnas `Mujeres` y `Hombres` | Barras horizontales, mujeres y hombres, un par por renglón de la hoja, de mayor a menor % de mujeres (empate: el orden de la hoja); mujeres en naranja y hombres en azul, como la VF p. 77 (15 dic 2026; las de sexo por estrato no cambian). "Personal ocupado en `<industria>` según sexo" / "(Porcentaje)". 09, `Tablas`. `ce09_sexo.png` |
| — | Economía total y otros sectores; evolución por sexo 2003–2023 | "fue menor a la de los comercios…"; "aumentó de 8.2% a 12.3 por ciento" | PENDIENTE, NO ahora | Otros sectores y otros levantamientos. Se omiten |
| 10 | Personal ocupado por estratos, según sexo | "la proporción de mujeres en el personal ocupado fue menor a la de los hombres en todos los estratos de establecimientos" | Comparativa, leída de la hoja Oraciones (E11) | Columnas agrupadas, mujeres y hombres, Total y seis estratos. "Personal ocupado de `<industria>` según sexo por estrato de personal" / "(Porcentajes respecto al total de cada estrato)". 10, `Final`. `ce10_sexo_estrato.png` |
| 11 | Establecimientos que contrataron personal ocupado con discapacidad | "conforme aumenta el tamaño de las unidades económicas se incrementa la proporción de personal con discapacidad contratado" | Comparativa, leída de la hoja Oraciones (E11) | Columnas, Total y seis estratos. "Establecimientos de `<industria>` que contrataron personal ocupado con discapacidad, por estrato de personal" / "(Porcentajes respecto al total de cada estrato)". 11, `Final`. `ce11_discapacidad.png` |
| 12 | Personal ocupado que labora bajo un esquema informal, según sexo | Texto fijo: "De acuerdo con la definición de los Censos Económicos, este tipo de relación laboral se da en las unidades económicas con hasta 5 personas ocupadas que cumplen las condiciones de informalidad que están mencionadas abajo." Y la misma definición en siete viñetas | Texto fijo; sin cifra en el texto | Barras horizontales, hombres y mujeres, un par por bloque (el agregado y cada clase), del renglón "Total de la actividad", columnas "% Mujeres (del personal informal)" y "% Hombres (del personal informal)". "Personal ocupado que opera bajo un esquema informal en `<industria>` por sexo (hasta 5 personas)" / "(Porcentaje)". 12, `Final`. `ce12_informales_sexo.png` |

Lo que el Word lee de los Excel, entonces, son dos cifras por industria (secciones 5 y 9)
más los nueve campos de la hoja `Oraciones` (E11, abajo). Todo lo demás son gráficas y tablas en PNG
(PLAN_EQUIPO.md, 5.3: el aspecto es del EQUIPO EXCEL) y textos fijos.

Paginación: la maqueta pone cada sección con su gráfica en la misma página. Se verifica al
programar, con las reglas de composición del capítulo de MIP.

# Oraciones por clase de lectura directa (tarea W-D Censos, 23 oct 2026)

La maqueta VF de Calzado repite las secciones por clase. Las que solo LEEN una cifra por
unidad ya salen (`word_censos.py`); las comparativas por clase esperan los campos por clase
de la hoja `Oraciones` (E20) y las galerías de gráficas por clase esperan los PNG por clase.

| Sección | Oración por clase | Origen | Lector |
|---|---|---|---|
| 5 Ingresos por internet (maqueta p. 62) | Después de la de la industria, una por clase: "En la clase <código> <nombre>, las unidades económicas que realizaron ventas por internet concentraron el X% de los ingresos totales." | 08, hoja Tablas: cada bloque (título "Clase …"), renglón Total, columna % | `ingresos_internet_bloques_ce` |
| 8 Establecimientos informales (p. 74) | Nueva, antes del texto fijo: "En <industria>, las unidades económicas que operaron bajo un esquema informal fueron el X%, en la clase … Y%, … y en la clase … Z por ciento." (la última cifra con "por ciento", como la VF, 4 nov 2026) | 05, hoja Tabla: renglones Denominación y %, en el orden de la hoja (la industria primero) | `informales_ce` |
| 12 Personal informal según sexo (p. 89) | Nueva, antes del texto fijo: "En <industria>, las mujeres que laboraron bajo un esquema informal presentaron una proporción de X por ciento. En la clase … esta proporción fue de Y%, … y en la clase … fue de Z por ciento." (orden y cierre de la maqueta VF, 4 nov 2026; un subsector va con "el") | 12, hoja Final: renglón "Total de la actividad" de cada bloque, columna "% Mujeres (del personal informal)" | `informales_sexo_ce` |

Con una sola unidad (Cerveza) solo va la oración de la industria. Las cifras se copian tal
cual (un decimal). Comprobado el 23 oct 2026 con las seis industrias; Calzado reproduce la
maqueta: 43.9 (316211, p. 62); 87.1 y 82.6 … 92.1 (p. 74); 31.4 y 22.2 … 42.9 (p. 89). La
sección 9 (personal por sexo) no lleva oración por clase porque la maqueta tampoco (p. 77).

## Secciones por clase (maqueta VF pp. 47 a 88; 2 nov 2026)

### Sección 1: oración y gráfica por unidad (pp. 47 a 49)

Primera sección por clase con oración COMPARATIVA: la comparación la hace la etapa 1 y el Word
solo redacta. Desde el PR #89 (EQUIPO EXCEL, 2 nov 2026) la hoja `Oraciones` del Excel 01 trae,
debajo de la nota, la "Propuesta por unidad": cuatro rótulos por unidad con el código entre
paréntesis, para que no pisen los de la industria al leer la hoja como {rótulo: valor}
(formato adoptado por el EQUIPO WORD el 2 nov 2026; contrato en PLAN 5.6).

| Rótulo | Valor (Calzado, 316214) | Qué hace el Word |
|---|---|---|
| `Unidad (<código>)` | "la clase 316214 Fabricación de calzado de hule" | Sujeto de la oración y del título de la gráfica, tal cual ("del" si empieza con "el") |
| `Tamaños que concentran (<código>)` | "medianas" (varios: "medianas; grandes") | Se unen con comas e "y" |
| `Concentra también el personal ocupado (<código>)` | "sí" o "no" | "la producción bruta y el personal ocupado se concentran" o "la producción bruta se concentra"; otro valor: [PENDIENTE] |
| `Tamaños sin unidades económicas (<código>)` | "grandes" o "ninguno" | Si no es "ninguno", agrega "Esta clase de actividad no tiene unidades económicas <tamaños>." ("rama", "subsector" según la unidad; varios se unen con "ni") |

Oración (p. 47), después de la de la industria y antes de su gráfica: "En <Unidad>, <sujeto>
principalmente en las unidades económicas <tamaños>." Gráficas (pp. 48 y 49), en página nueva
después de la de la industria, una por unidad en el orden de la hoja: título "Unidades económicas
de <Unidad>, por estrato de personal" / "(Porcentaje)", el PNG `ce01_tamano_<código>.png` que el
EQUIPO EXCEL deja en `Indicadores_CE/graficas/` (4.2 pulgadas, hasta tres por página) y la fuente.
Si falta un PNG, [PENDIENTE] con su nombre. Si la hoja no trae la propuesta pero sí hay PNG por
unidad (Excel 01 anterior al 2 nov 2026), [PENDIENTE] que pide correr de nuevo el paso 1. Con
una sola unidad (Cerveza) no se agrega nada.

Origen de las cifras: el PNG por unidad dibuja el bloque de la unidad de `TablasCon100` del Excel
01 (unidades económicas, personal ocupado y producción bruta de cada estrato entre el total del
bloque); la etapa 1 omite un estrato cuyas unidades económicas absolutas son 0 (316214 y 316219 sin
"De 251 y más", como la maqueta). La regla de los tamaños que concentran (60 % acumulado de la
producción bruta; el personal se nombra si esos tamaños reúnen 50 %) es HIPÓTESIS del EQUIPO EXCEL
por confirmar con la tutora (9.43): reproduce cinco de las seis oraciones de la p. 47; en 316219 la
maqueta no nombra el personal y la regla sí. Comprobado el 2 nov 2026 con las seis industrias:
Calzado da las oraciones de 316211 a 316214 idénticas a la maqueta y los cinco títulos de las pp.
48 y 49; Automotriz (ramas), Cemento, Chocolate y TextilConfecc (subsectores) con su nivel;
Cerveza sin cambio.

### Galerías por unidad de las demás secciones (pp. 50 a 88)

Mismo patrón en cada sección: después de la gráfica (o tabla) de la industria, en página nueva,
una por unidad en el orden de la hoja `Oraciones`, con el título de la industria cambiando
`<industria>` por el valor de `Unidad (<código>)` ("en la clase …", "de la clase …", "del
subsector …"), sus mismas unidades de medida, su nota si la lleva y la fuente. El PNG es el de la
industria con `_<código>` (`motores/graficas_ce.py`, PR #89 a #91). Gráficas a 4.2 pulgadas
(hasta tres por página); tablas al ancho de la de la industria, una por página.

| Sección | Maqueta VF | PNG por unidad | Oraciones por unidad |
|---|---|---|---|
| 1 Tamaño | 47 a 49 | `ce01_tamano_<código>.png` | Sí (propuesta por unidad, arriba) |
| 2 Tecnología digital | 50 a 52 | `ce02_tecnologia_<código>.png` | Sí, comparativa (E20, 3 nov) |
| 3 Tipo de tecnología | 54 a 58 | `ce06_tipos_tecnologia_<código>.png` (tabla) | Sí, comparativa (E20, 3 nov) |
| 4 Ventas por internet | 60 y 61 | `ce03_ventas_internet_<código>.png` | Sí, comparativa (E20, 3 nov) |
| 5 Ingresos por internet | 62 a 64 | `ce08_ingresos_internet_<código>.png` | Sí, de lectura (W-D, 23 oct) |
| 6 Financiamiento | 65 a 67 | `ce04_financiamiento_<código>.png` | Sí, comparativa (E20, 3 nov) |
| 7 Fuentes de financiamiento | 69 a 73 | `ce07_fuentes_financiamiento_<código>.png` (tabla) | Sí, comparativa (E20, 3 nov) |
| 10 Personal por sexo y estrato | 83 a 85 | `ce10_sexo_estrato_<código>.png` | Sí, comparativa (E20, 3 nov) |
| 11 Discapacidad | 86 a 88 | `ce11_discapacidad_<código>.png` | Sí, comparativa (E20, 3 nov) |

Las oraciones por unidad de las secciones 2, 3, 4, 6, 7, 10 y 11 son COMPARATIVAS (tendencia,
mayor, principales): las decide la etapa 1, no el Word. Desde el 3 nov 2026 (E20, acuerdo del 3
nov: las escribe el EQUIPO WORD en `motores/generar_indicadores_SELECTOR.py` con revisión del
EQUIPO EXCEL) la hoja `Oraciones` trae, por unidad, los ocho rótulos de la industria con el código
entre paréntesis ("Tendencia uso de tecnología por tamaño (316211)", etc.), calculados con las
MISMAS reglas de la industria sobre el bloque de la unidad y sin sus estratos sin unidades
económicas (rasgo "estratos sin unidades", tutora 3 nov). Un estrato SIN RENGLÓN en la base solo
cuenta como «sin unidades» si los renglones presentes suman las unidades económicas del Total; si
no suman (323120: el INEGI agrupa por confidencialidad los estratos de 11 personas o más y la base
trae solo el Total y las micro, 376 de 400 unidades), o si el Total o un estrato presente no trae
sus unidades (Hule, 326212: el renglón «De 251 y más» viene vacío), la oración por unidad de las
secciones 2, 6, 10 y 11 no se escribe y el Word pone [PENDIENTE]: las tendencias de tecnología (2),
financiamiento (6) y discapacidad (11), por `_tendencia_unidad`, y la de sexo (10), por
`_menor_mujeres`, las dos con `_estratos_con_unidades` en `motores/generar_indicadores_SELECTOR.py`
(revisión de Alejandro al #108, 23 nov 2026, y al #132, 25 nov 2026). Las de las secciones 3 y 7
usan solo el Total de la unidad y se siguen escribiendo (en Hule, 326212: «Buscadores, 94.6 por
ciento»). Razón:
decir «en todos los estratos» comparando solo las micro sería falso; y un blanco no se rellena con
0 aunque la suma lo indique: se pide a la tutora que la base traiga 0 en todo el renglón (pregunta A-7 de
`documentos/Preguntas_tutora_2026-11-24.md`). El Word usa la plantilla de la industria
con la unidad como sujeto ("En la clase 316211 …, conforme aumenta…"): en las secciones 2, 4, 6, 10
y 11, todas después de la oración de la industria (VF pp. 50, 59, 65, 82 y 86); en las 3 y 7, cada
una en la página de la tabla de su unidad (VF pp. 54 a 58 y 69 a 73). Con un Excel 01 anterior que
no trae esos rótulos, cada sección lleva un solo [PENDIENTE] que pide correr el paso 1. Contra la
VF de Calzado (`pruebas/prueba_ce_oraciones_unidad_vf.py`): 29 de 31 oraciones comparables
iguales, 2 diferencias conocidas (316212 en financiamiento y discapacidad) y 9 variantes que la
regla de la industria no produce ("sobresale el estrato … con …%", tendencia en lugar de
estratos): fase 2, hipótesis para la tutora. Las 8 y 12 ya traen
sus oraciones de lectura por unidad y no llevan galería, porque la maqueta tampoco. Comprobado el 2
nov 2026 con las seis industrias: en Calzado las 40 imágenes por unidad entran (ninguna falta) y,
a la vista, la tabla de fuentes de financiamiento de 316219 trae las cifras de la p. 73. Los
títulos de la maqueta tienen variantes ("de la clase 316211 -", "Fuentes de financiamiento la
clase"); el Word usa siempre el título de la industria con la unidad.

Rasgo «clase que una fuente no publica» (tutora, 3 nov 2026; programado el 19 nov 2026): hay
temas que los Censos solo publican para el agregado de la industria (en la industria gráfica,
tecnología, tipos de tecnología, ventas por internet, ingresos por internet, financiamiento,
fuentes de financiamiento y discapacidad solo existen para la rama 3231). Su PNG por unidad no
existe (`graficas_ce.py` no dibuja una gráfica sin cifras) y el Word NO pone [PENDIENTE]: si el
bloque de la unidad en la hoja final del indicador (`Hoja1`, `Tablas` o `Final`) no trae
ninguna cifra publicada (ni número ni "—") y el del agregado sí, escribe la nota "Los Censos
Económicos no publican este tema para <unidad>: el INEGI lo publica solo para <agregado>." en
lugar de la gráfica y se salta las oraciones por unidad de ese tema. Si ninguna unidad trae el
tema, va una sola nota ("… no publican este tema por <nivel> …") sin páginas por unidad. Solo
se mira si la celda trae cifra; no se calcula nada (`word/censos.py`, `unidades_sin_cifra_ce`).
Las demás industrias no cambian: sus unidades traen todos los temas.

El rasgo es «el tema solo se publica por rama», no «la industria tiene rector» (15 dic 2026,
`unidades_sin_tema`). En una industria sin rector con clases de varias ramas (Química: 15 clases
de las ramas 3251, 3252, 3253, 3254, 3255 y 3259) el INEGI publica los tabulados 80, 25, 18 y 22
solo hasta rama, y ni las clases ni el bloque «Suma de las N clases» traen cifras de esos temas
(el bloque «Suma» no tiene título SCIAN, así que el primer bloque es una clase). Si ese primer
bloque es una de las unidades, todas son clases o subramas y ninguna trae cifras del tema, el
Word no escribe páginas por clase: pone una nota por rama (los cuatro primeros dígitos del código
de la clase, estructura del SCIAN), con la misma oración que la nota por unidad: "Los Censos
Económicos no publican este tema para <clases de la rama>: el INEGI lo publica solo para la rama
<código>." La etapa 1 todavía no escribe las cifras por rama de esos temas (aprobado el 9 dic como
rasgo declarado del libro CE, sin hacer); cuando lo haga, irán sus gráficas. La oración y la
gráfica de la industria siguen con [PENDIENTE] mientras el bloque «Suma» no traiga cifras (G-2).

# Lo que el Word necesita del Excel de Censos (propuesta de contrato, C-6)

Es la petición del EQUIPO WORD al EQUIPO EXCEL, el equivalente de las secciones 5.1 a 5.4
de PLAN_EQUIPO.md para los Excel CE. Las hojas las escribe
`motores/generar_indicadores_SELECTOR.py`; hoy nada garantiza que no cambien de forma.
Queda como propuesta hasta que Alejandro la acepte (tarea E4, pendiente 9.25).

## Oraciones comparativas: hoja `Oraciones` del Excel 01 (E11 y W8, 19 oct 2026)

Decisión C-9, opción (a): la etapa 1 (`motores/generar_indicadores_SELECTOR.py`, función
`hoja_oraciones`) escribe en el Excel 01 una hoja `Oraciones` con un campo por oración,
solo del agregado de la industria (bloque 1). Columnas: `Sección del Word`, `Rótulo`,
`Valor`, `Regla`, `Origen (indicador, hoja)`. El Word (`oraciones_ce` de `reporte_mip.py`)
localiza la fila de encabezados por los textos `Rótulo` y `Valor` y busca cada rótulo por
su texto EXACTO; nunca compara ni elige: pone el valor en la plantilla de la maqueta. Las
cifras que la regla compara son las MISMAS de la hoja final de ese indicador (un decimal),
así que cada oración se puede comprobar a mano en su tabla o gráfica. Celda `Valor` vacía
= la etapa 1 no pudo decidir (falta un estrato o un denominador es 0): el Word deja
[PENDIENTE] con el motivo. Contrato en PLAN_EQUIPO.md 5.6.

**Criterios acordados por Lázaro y Alejandro el 19 oct 2026; la regla de ventas por
internet cambió el 22 oct 2026 (C7a, PR #64, con la delegación de la tutora y la maqueta
VF, PLAN 9.43). Los umbrales son constantes del motor (`UMBRAL_CONCENTRACION`,
`N_FUENTES`) y se cambian en un solo lugar; `FACTOR_VENTAS` ya no existe.**

| Sección | Rótulo exacto | Regla (sobre los seis estratos del bloque 1) | Valor | Plantilla del Word |
|---|---|---|---|---|
| 1 | `Estratos que concentran producción y personal` | Estratos por % de producción bruta (01, TablasCon100), de mayor a menor, hasta que el acumulado de producción Y el de personal ocupado llegan a 50 % | Estratos separados por `; ` | "En {IND}, la producción bruta y el personal ocupado se concentran principalmente en las unidades económicas medianas y grandes." (4 nov 2026, maqueta VF p. 47) |
| 2 | `Tendencia uso de tecnología por tamaño` | Columna Sí del 02 (Hoja1), cada estrato contra el anterior de menor a mayor tamaño: `creciente` si ninguno baja; `decreciente` si ninguno sube; `creciente con excepción de <estrato>` si baja exactamente uno; `sin tendencia` en otro caso | Uno de esos cuatro textos | "En {IND}, conforme aumenta el tamaño de las unidades económicas se incrementa el uso de tecnologías digitales.[ Sin embargo, las grandes presentaron menor porcentaje que las del estrato anterior.]" / "…disminuye…" / "En {IND}, el uso de tecnologías digitales no muestra una tendencia definida según el tamaño de las unidades económicas." (4 nov 2026, maqueta VF pp. 50 y 65; "las del estrato anterior" porque el estrato con el que se comparó lo eligió la etapa 1 entre los que tienen unidades) |
| 3 | `Tecnología más utilizada` y `Tecnología más utilizada, porcentaje` | Fila mayor de la tabla del 06 en "Total de la actividad"; empate: la primera de la tabla. Nombre = texto antes de ":" (lo que sigue son ejemplos de marcas) | Nombre y % | "En {IND}, la tecnología más utilizada fue «Buscadores» con el 85.7 por ciento." + texto fijo "En la tabla siguiente…" |
| 4 | `Estratos con más ventas por internet` | Estratos del 03 (Hoja1) cuyo % de unidades con ventas por internet es estrictamente mayor que el promedio simple de los porcentajes de los estratos con dato (el Total de la industria no entra: es un promedio ponderado por unidades y lo dominan las micro, 3.9 en Calzado; el promedio simple compara contra el estrato típico, 14.15 en la rama 3162 de la maqueta VF, p. 59, y deja medianas 24.2 y grandes 43.4); `ninguno` si hay datos y ninguno lo supera | Estratos separados por `; ` o `ninguno` | "En {IND}, las unidades económicas pequeñas, medianas y grandes fueron las que realizaron más ventas por internet." / "En {IND}, ningún tamaño de unidad económica destacó sobre los demás en ventas por internet." (4 nov 2026, maqueta VF p. 59) |
| 6 | `Tendencia financiamiento por tamaño` | Igual que 2, sobre la columna Sí del 04 (Hoja1) | Como 2 | Como 2 con el sujeto primero, como la maqueta VF (p. 65): "En {IND}, la proporción de establecimientos que obtuvieron financiamiento se incrementa conforme aumenta el tamaño de las unidades económicas.[ Sin embargo, …]" |
| 7 | `Fuentes principales de financiamiento` | Las dos filas mayores de la tabla del 07 en "Total de la actividad" con % > 0; empate: orden de la tabla; `ninguna` si no hay | Nombres separados por `; ` | "En {IND}, las fuentes principales de financiamiento fueron Bancos y Cajas de ahorro popular." (una sola: "…la fuente principal… fue …"). La VF dice "la fuente principal de financiamiento fueron Bancos y Cajas de ahorro popular" (p. 68); el Word conserva la concordancia |
| 10 | `Estratos con menor participación de mujeres que de hombres` | Estratos del 10 (Final) donde Mujeres < Hombres: `todos` si son los seis, `ninguno` si no hay, si no la lista | `todos`, `ninguno` o estratos | "En {IND}, la proporción de mujeres en el personal ocupado fue menor a la de los hombres en todos los estratos." (4 nov 2026, maqueta VF p. 82) / "…no fue menor… en ningún estrato." / "…en los estratos de unidades medianas y grandes." (con uno solo, "en el estrato de unidades grandes") |
| 11 | `Tendencia discapacidad por tamaño` | Igual que 2, sobre la columna "Si contrataron…" del 11 (Final) | Como 2 | Como 2, con "la proporción de establecimientos que contrataron personal con discapacidad". La VF dice "la proporción de personal con discapacidad contratado" (p. 86), pero el indicador 11 cuenta establecimientos, no personas: el Word dice lo que mide el indicador |

Cómo nombra el Word cada estrato en la prosa (`ESTRATO_PROSA`): micro de hasta 2 / de 3 a
5 / de 6 a 10 personas; pequeñas; medianas; grandes. Desde el 4 nov 2026 (repaso "la VF
manda") pequeñas, medianas y grandes van sin el rango, como la maqueta VF ("medianas y
grandes", pp. 47, 59 y 65); las micro lo conservan porque son tres estratos con el mismo
nombre. Los estratos que eligió la etapa 1 se nombran en el orden de la tabla de rangos, de
menor a mayor tamaño, como la VF; ese orden no depende de ninguna cifra (en la sección 1 la
etapa 1 los entrega de mayor a menor producción, y el Word ya no conserva ese orden).

Toda oración comparativa de la industria empieza con "En {IND}," (4 nov 2026), como en la
maqueta VF y como las de cada unidad ("En la clase …,", E20).

Comprobado el 19 oct 2026 con las seis industrias de 02NOV25: las 8 oraciones salen en
todas (consola: "Oraciones comparativas leídas de la hoja Oraciones del Excel 01 (E11): 8
de 8") y ningún Word conserva un [PENDIENTE] de C-9. Calzado: grandes y medianas
concentran (75.2 % de la producción, 58.0 % del personal); tecnología creciente (3.8 →
92.1); buscadores 85.7; ventas por internet pequeñas, medianas y grandes (9.7, 24.2 y
43.4 contra un Total de 3.9); financiamiento creciente; Bancos (48.7) y Cajas de ahorro
popular (24.0); mujeres menor en los seis estratos; discapacidad creciente. Cemento
reproduce la excepción de la maqueta: financiamiento "con excepción de las unidades
grandes". Cerveza da "sin tendencia" en financiamiento.

## Hoja `Importancia_clases` del Excel 01 (E13, 19 oct 2026)

La tabla "Importancia de las clases que componen la industria" del "Prompt específico
para Hoja 3" de la tutora (pendiente 9.37, CSV-4 del prompt 06). La escribe
`hoja_importancia_clases` del motor en el Excel 01, solo si la industria tiene más de
una unidad: título general "Importancia de las clases/ramas/subsectores que componen la
industria", título de bloque = denominación del agregado, encabezados `Clase` (o `Rama`,
`Subsector`, `Unidad`), `Denominación`, `Unidades económicas`, `Producción bruta`,
`Personal ocupado`; una fila por unidad (bloques 2 en adelante), código SCIAN como texto.
Cifra = absoluto de la unidad entre el absoluto del renglón "Total de la actividad" del
bloque 1 por 100, un decimal (los absolutos son los de `Rama_y_clases_detectadas`:
Calzado 316211 = 3813/9123 = 41.8, 51092.2/68786.0 = 74.3, 74736/117425 = 63.6, idénticos
al ejemplo de la tutora). Una nota al pie dice la base. El Word no la usa; la exporta
`exportar_csv.py` (prompt 06, `ImportanciaClases_<Ind>.csv`).

## Hojas que se fijan como contrato

Revisadas sobre cemento el 29 sep 2026. Todas traen valores, no fórmulas, y un bloque por
unidad: primero el agregado de la industria y luego cada rama, clase o subsector.

| Ind. | Hoja | Qué trae | Lo usa |
|---|---|---|---|
| 01 | `TablasCon100` | Título del bloque; encabezados `Grupos, Estrato, Unidades económicas, Personal ocupado, Producción bruta`; fila `Total` en 100 y seis estratos | PNG 1 |
| 01 | `Rama_y_clases_detectadas` | `Orden, Denominación detectada, UE total, Personal total, Producción bruta total`; el orden 1 es el agregado | Word: nombre del agregado |
| 01 | `Oraciones` (E11, 19 oct 2026) | `Sección del Word, Rótulo, Valor, Regla, Origen (indicador, hoja)`; nueve rótulos exactos (ver "Oraciones comparativas") | Word: las ocho oraciones comparativas |
| 01 | `Importancia_clases` (E13, 19 oct 2026) | `Clase/Rama/Subsector, Denominación, Unidades económicas, Producción bruta, Personal ocupado`; una fila por unidad; solo si hay más de una | CSV `ImportanciaClases_<Ind>.csv` (prompt 06) |
| 02 | `Hoja1` | `Grupos, Estrato, Sí`; `Total` y seis estratos | PNG 2 |
| 03 | `Hoja1` | `Grupos, Estrato, %` | PNG 4 |
| 04 | `Hoja1` | `Grupos, Estrato, Sí` | PNG 6 |
| 05 | `Tabla` | `Denominación, %`; un renglón por unidad | PNG 8 |
| 06 | `Tablas` | Bloques lado a lado: tipo de tecnología, `Total de la actividad` y seis estratos; ordenados de mayor a menor | PNG 3 |
| 07 | `Tablas` | Igual que 06, con las fuentes de financiamiento | PNG 7 |
| 08 | `Tablas` | `Grupos, Grupos, %`; `Total` y seis estratos | Word: sección 5, fila `Total`. PNG 5 |
| 09 | `Tablas` | `Actividad económica, Hombres, Mujeres, Nivel`; un renglón por unidad: primero el agregado (Nivel "Agregado") y después las unidades en el orden de la base (desde el 17 nov 2026; antes, ordenados por participación) | Word: sección 9. PNG 9 |
| 10 | `Final` | `Grupos, Estrato, Mujeres, Hombres`; `Total de la actividad` y seis estratos | PNG 10 |
| 11 | `Final` | `Denominación, Grupos, Estrato, Si contrataron personal con discapacidad` | PNG 11 |
| 12 | `Final` | `Denominación, Estrato, % Mujeres (del personal informal), % Hombres (del personal informal)` y tres tasas; filas `Total de la actividad`, `Hasta 2`, `3 a 5`, `Hasta 5 (suma)` | PNG 12 |

El Word las lee por contenido (texto de encabezados, filas `Total` y estratos), nunca por
posición fija.

## Lo que se pide al EQUIPO EXCEL

1. **Doce PNG**, uno por indicador, en `resultados/<Industria>/Indicadores_CE/graficas/`, con los nombres de
   la tabla de estructura (`ce01_tamano.png` … `ce12_informales_sexo.png`) y los mismos
   requisitos de 5.3: fondo blanco, 200 ppp o más, sin título ni fuente dentro, al ancho
   del texto (19.05 cm). Aspecto: el de la maqueta, medido en sus imágenes: azul #156082 para una
   serie; en el 01, azul, naranja #E97132 y verde #196B24; en las de sexo, mujeres azul
   y hombres naranja; cifra sobre cada barra con un decimal. Si falta un dato, no se genera ese PNG y el Word pone
   "[PENDIENTE: falta graficas/<nombre>.png junto a los Excel CE]", como en MIP.
2. **Marcar el agregado en el 09.** (Desde el 17 nov 2026 el agregado va en el primer
   renglón y las unidades siguen en el orden de la base.) Antes la hoja estaba ordenada por
   participación y el agregado caía en cualquier renglón (segundo en cemento, tercero en Automotriz). Pedido:
   una columna `Nivel` con "Agregado" en ese renglón. Mientras no exista, el Word lo
   localiza por el texto exacto del orden 1 de `Rama_y_clases_detectadas` y avisa si no
   lo encuentra.
3. **No escribir `#DIV/0!` como dato.** Aparece como texto en 02, 03, 04, 06, 07, 08, 10 y
   11 de cemento (82 celdas, 65 de ellas en el 07) cuando un estrato no tiene unidades. Pedido: celda vacía, que el PNG
   muestra como "n.d.", igual que en el Excel MIP.
4. **Mismos rótulos de estrato en los 12 archivos.** El 08 escribe "Hasta 2 (Micros)",
   "11 a   50 (Pequeñas)" y "251 y más (Grandes empresas)", con el encabezado `Grupos`
   repetido; el 06 y el 07, "De 11 a   50" con tres espacios. Pedido: "Hasta 2", "3 a 5",
   "De 6 a 10", "De 11 a 50", "De 51 a 250", "De 251 y más", como en el 01.
5. **Campos para las oraciones comparativas.** HECHO el 19 oct 2026 (E11): hoja
   `Oraciones` del Excel 01, con los rótulos y reglas de "Oraciones comparativas".

# Cómo lo hace el programa (29 de septiembre de 2026)

`reporte_mip.py`, función `capitulo_censos` y sus lectores, justo después de la sección 8
de MIP. Sin cálculos: localiza, lee y presenta.

- **Carpeta.** Con la opción 3 de `ejecutar.py`, `Indicadores_CE/` es hermana de la carpeta
  `MIP/` del Excel (`resultados/<Industria>/`). Para un Excel de la opción 2 se busca
  `resultados/<Industria>/Indicadores_CE/` con el mismo nombre de industria. Si no hay
  carpeta, el capítulo es una sola página con su título y un [PENDIENTE], y la consola lo
  avisa. Hoy tienen carpeta las seis industrias de la base 02NOV25.
- **Agregado.** Indicador 01, hoja `Rama_y_clases_detectadas`, renglón con `Orden` 1,
  columna `Denominación detectada`. Con ese texto se localiza el bloque del 08 y el renglón
  del 09. Si el 09 trae una columna `Nivel` (petición 9.25, c), manda el renglón marcado
  "Agregado".
- **Cifras leídas.** Sección 5: 08, `Tablas`, bloque del agregado, renglón `Total`, columna
  `%`. Sección 9: 09, `Tablas`, renglón del agregado, columnas `Mujeres` y `Hombres`. Un
  decimal. Si la celda falta o no es un número (por ejemplo, `#DIV/0!`), la oración no se
  escribe, va un [PENDIENTE] con el motivo y la consola lo dice.
- **Gráficas temporales (20 oct 2026).** Si `Indicadores_CE/graficas/` no existe al correr el
  Word (porque una corrida anterior la borró), se redibuja con `graficas_ce.generar_graficas_ce`
  a partir de los 12 Excel, la misma función del paso 1 (PNG idénticos, huella SHA-256 en
  consola); al guardar el Word con sus doce gráficas, la carpeta se borra. Detalle en el
  prompt 03, "PNG temporales".
- **Gráficas.** `Indicadores_CE/graficas/<nombre>.png`, a 6.0" de ancho las gráficas y a
  7.5" las tablas 06 y 07. Si falta, [PENDIENTE: falta graficas/<nombre>.png junto a los
  Excel CE] y no se escribe la fuente ni la nota de esa gráfica.
- **Oraciones comparativas.** Desde el 19 oct 2026 (W8): `oraciones_ce` lee la hoja
  `Oraciones` del Excel 01 y la función interna `oracion` pone cada valor en su plantilla
  (`estratos_prosa` y `oracion_tendencia` solo unen textos). Si falta la hoja, un valor o el
  valor no es uno de los previstos, va [PENDIENTE: …; motivo] y la consola lo cuenta. En la
  sección 3, el texto fijo "En la tabla siguiente…" va detrás.
- **Forma.** Títulos de capítulo ("Características de las unidades económicas" y "Personal
  ocupado") a 14 pt en negrita; encabezados de sección a 12 pt en negrita, como en la
  maqueta de cemento. Una sección por página. Tabla de rangos como tabla del Word, no como
  imagen. Notas y fuentes a 10 pt, centradas.
- **Consola.** Punto 10 del resumen: carpeta, Excel y hojas leídos (incluida "01
  (Oraciones)"), secciones, PNG que faltan, oraciones leídas de la hoja Oraciones (n de 8),
  oraciones que quedaron en [PENDIENTE] y secciones que no entran por ahora.
- **Comprobado el 29 sep 2026** con las seis industrias: las cifras de las secciones 5 y 9
  son idénticas a las de su Excel; el capítulo de MIP no cambió; con PNG sintéticos de
  prueba (fuera de `resultados/`), las doce gráficas entran y las páginas 1, 3, 8, 9 y 12
  caben. Hoy cada Word lleva 20 marcadores en el capítulo: 12 PNG que faltan y 8
  oraciones comparativas.

# Origen de cada indicador

Acuerdo con la tutora (28 sep 2026): cada cifra se rastrea hasta la base y cada decisión
se justifica por su sentido económico. Cadena: `datos/VariablesCE Requeridas_02NOV25.xlsx`
(una hoja por industria; fila 3 de encabezados; una fila "Total de la actividad" por rama,
clase o suma, seguida de los seis estratos) → `motores/generar_indicadores_SELECTOR.py`
(EQUIPO EXCEL) → los 12 Excel de `Indicadores_CE/` → el Word. El motor escribe los
porcentajes como FÓRMULAS en las hojas de cálculo (Calc, BaseCalc…) y como VALORES en
las hojas finales (TablasCon100, Hoja1, Tabla, Tablas, Final), que son las que leería el
Word. Revisado sobre el código y la base el 28 sep 2026.

| Ind. | Numerador (columna de la base) | Denominador | Pregunta económica |
|---|---|---|---|
| 01 | UE (D), personal ocupado (E) y producción bruta (F, millones de pesos) de cada estrato | El mismo total de la actividad | ¿La producción se concentra en pocos establecimientos grandes? |
| 02 | UE que usaron tecnología digital (T) | Total de UE (D) | Grado de adopción digital |
| 03 | UE que vendieron por internet (AG) | Total de UE (D; hoy igual a AE, el universo propio de la pregunta) | Acceso al comercio electrónico |
| 04 | UE que obtuvieron financiamiento (AL) | Total de UE (D) | Acceso al crédito |
| 05 | UE informales (H), solo estratos Hasta 2 y 3 a 5; si el INEGI no publica la informalidad por estrato, la del Total de la actividad (rasgo «informalidad solo en el total», cifra derivada, 17 nov 2026) | UE de esos dos estratos (D) | Informalidad de las micro de hasta 5 personas |
| 06 | UE por tipo de tecnología (V a AD) | UE que sí usaron tecnología (T) | Qué tecnologías usan las que sí adoptan; respuesta múltiple |
| 07 | UE por fuente (AM a AY) | UE que sí obtuvieron financiamiento (AL) | Con quién se financian; respuesta múltiple |
| 08 | Ingresos de las UE que vendieron por internet (AJ) | Ingresos totales (AH) | Peso económico de las unidades que ya venden en línea |
| 09 | Hombres (J) y mujeres (I) | Personal ocupado (E), fila Total | Composición por sexo del empleo |
| 10 | Hombres (J) y mujeres (I) por estrato | Personal ocupado (E) del estrato | En qué tamaños se concentra el empleo femenino |
| 11 | UE que contrataron personal con discapacidad (P) | UE del bloque de discapacidad (N; hoy igual a D) | Inclusión laboral |
| 12 | Personal informal: mujeres (L), hombres (M), total (K) | Personal informal (K), o personal por sexo (I, J) o total (E) según la tasa | Quién trabaja en la informalidad y con qué intensidad |

Estratos y tamaños: los seis estratos de la base son de personal ocupado por unidad
económica (Hasta 2, 3 a 5, 6 a 10, 11 a 50, 51 a 250, 251 y más) y el motor los agrupa en
micro (hasta 10), pequeñas (11 a 50), medianas (51 a 250) y grandes (251 y más). Son los
cortes de la manufactura; para comercio y servicios (Restaurantes, Lavanderías) la
estratificación oficial (DOF, 30 jun 2009) usa otros cortes y combina personal con
ventas. Hay que decirlo en la nota al pie o decidir otra agrupación (C-4).

Micros en "0 a 10" (rasgo «micro solo en 0 a 10», PLAN_EQUIPO.md 9.52 i; aprobación verbal
de la tutora en la reunión del 13 nov 2026, tomada como opción A y sujeta a ajuste, bitácora
del 15 nov; implementado el 17 nov 2026): algunos tabulados de los Censos 2024 (80, 25, 18 y 22)
publican las micro juntas, sin separar Hasta 2, 3 a 5 y 6 a 10. Si la base trae el renglón
"0 a 10" (la escribe `generar_base_limpia.py` solo con esas cifras más las unidades
económicas, D, que son la suma de las micro del tabulado 37), en los indicadores 02, 03, 04,
06, 07, 08 y 11 cuyo numerador no tiene cifra en ninguna micro la tabla presenta "0 a 10"
(Micros) en lugar de los tres estratos micro, con el mismo numerador y denominador de la
tabla de arriba. Razón económica: es la cifra que el INEGI sí publica; con ella el Total se
reconstruye (0 a 10 + 11 a 50 + 51 a 250 + 251 y más = Total, lo comprueba `verificar_ce`) y
la comparación por tamaño no pierde a las micro. 01, 05, 09, 10 y 12 no cambian. En la prosa
el Word lo nombra "micro (de hasta 10 personas)".

Informalidad solo en el total (rasgo «informalidad solo en el total», PLAN_EQUIPO.md 9.52 j;
aprobación verbal de la tutora en la reunión del 13 nov 2026, tomada como opción A y sujeta a
ajuste, bitácora del 15 nov; implementado el 17 nov 2026): si Hasta 2 y 3 a 5 no traen ninguna cifra
de informalidad y el Total de la actividad sí (tabulado 31 de la industria gráfica), los
informales de "Hasta 5" en el 05 y en el renglón "Hasta 5 (suma)" del 12 son los del Total:
los Censos solo cuentan como informales a unidades de hasta 5 personas, así que todos los
informales están ahí. Es una cifra derivada por definición censal (la celda de la hoja de
cálculo apunta al Total); el denominador sigue siendo Hasta 2 + 3 a 5 (tabulado 37). Se
avisa en la verificación y en la hoja Fuente. Las demás industrias, con la informalidad por
estrato, no cambian.

Supuestos del motor que el texto debe respetar o que hay que decidir:
- Las hojas finales y las de cálculo usan la misma regla de ROUND de Excel (mitad hacia
  arriba; PLAN_EQUIPO.md 9.29, 22 oct 2026): coinciden también cuando la cifra termina
  en 5, como en la maqueta VF de Calzado. El Word lee las finales.
- La fila Total de TablasCon100 lleva 100 escrito; los estratos redondeados pueden no
  sumar exactamente 100.
- El año del levantamiento no está en la base ni en el código (C-5).

# Diseño editorial

Se hereda del capítulo de MIP para que los dos documentos se vean como uno solo: carta
vertical, márgenes de 0.5 pulgadas, Arial 12, interlineado sencillo, párrafos justificados,
encabezados de 14 puntos en negrita, cada sección en su página, y las reglas de
composición que ya se aplicaron el 24 de septiembre de 2026 (título, gráfica y fuente
nunca se separan de página).

Las dos diferencias con el capítulo de MIP las resuelve la maqueta (C-1 y C-5): unidades
entre paréntesis en el renglón de abajo del título, y la línea "Fuente: INEGI. Censos
Económicos (CE), 2024.".

# Textos

Las mismas reglas del prompt 03: frases condicionales según los datos, máximo tres cifras
por frase, un decimal, sin causalidad ni opiniones, nada inventado y las definiciones
fijas copiadas igual para todas las industrias. Nada de archivos de texto por industria.

Las oraciones comparativas de la maqueta ("conforme aumenta el tamaño…", "la más
utilizada fue…", "las pequeñas, medianas y grandes fueron las que…") no las decide el
Word: esperan C-9. Las definiciones de informalidad y la tabla de rangos de tamaño son
texto fijo, copiado de la maqueta.

# Advertencias que hay que tener presentes

- Hoy **solo seis industrias tienen indicadores de Censos**: Automotriz, Calzado, Cemento,
  Cerveza, Chocolate y TextilConfecc. Las otras seis (Juguete, Tequila, Mezcal,
  Lavanderías, Hule y Restaurantes) están en espera de la base corregida, por el pendiente
  9.13 de PLAN_EQUIPO.md.
- Por ese mismo pendiente, el indicador **02_Uso_de_TICs** quedó bajo sospecha para las
  seis industrias en espera, porque en su base las columnas "Sí" y "No" traen el mismo
  número. La sección 2 de la estructura no debería generarse para ellas hasta que llegue
  la base corregida.
- Observación menor del mismo pendiente: en la base vigente, hoja Cerveza, la columna
  "No realizaron ventas por internet" viene vacía en las siete filas.
- La base en espera trae más problemas, vistos el 28 sep 2026 y anotados en PLAN_EQUIPO.md
  (9.13): las columnas de ventas por internet Sí/No parecen invertidas (Lavanderías: 38 654
  de 38 859 unidades "sí vendieron"), los ingresos de las que no venden por internet son
  casi cero, y la producción bruta y los ingresos parecen venir en miles de pesos aunque
  el encabezado dice millones. Afectan a los indicadores 01, 03 y 08 de esas industrias.
- El estudio publicado tiene capítulos que **nuestros datos no cubren**: puestos de
  trabajo y remuneraciones salen del Sistema de Cuentas Nacionales, no de los Censos
  Económicos. No se proponen aquí y no se deben inventar.

# Decisiones tomadas (29 de septiembre de 2026)

Las tomó el dueño del repositorio (EQUIPO WORD) con la información de la responsable del
proyecto. Cambian lo que dice este borrador en tres puntos y dejan abiertos los demás.

| Pendiente | Decisión | Qué cambia en este documento |
|---|---|---|
| **C-1. ¿Hay maqueta?** | **Sí hay maqueta.** Llegó el mismo día: `documentos/Maqueta Cemento26.docx` ("Conociendo la industria del cemento"). | Es el documento completo del que el capítulo de Censos es una parte (ver "Alcance" abajo). Manda sobre este borrador en estructura, orden, textos y aspecto, igual que `ModeloMaqueta_2.docx` mandó en el capítulo de MIP. Su ancho de texto es 19.05 cm, el mismo del Word actual. |
| **C-2. ¿Qué indicadores entran?** | **Entran los 12.** | Ninguno sale del capítulo. El orden y el reparto en secciones de este borrador quedan sujetos a la maqueta (C-1). |
| **C-3. ¿Documento aparte o un solo Word?** | **Un solo Word por industria**: el capítulo de Censos va en el mismo documento que el de cadenas de valor. | El programa es `reporte_mip.py`, no uno nuevo; la salida sigue siendo un archivo por industria en `resultados/Reportes_Word/`, y la pregunta de cómo se llamaría un segundo archivo desaparece. El orden entre capítulos lo fija la maqueta; en el estudio publicado, Censos va después de cadenas de valor. |
| **C-4. ¿Tamaños o estratos?** | **Los dos a la vez**, como la gráfica de la maqueta: los seis estratos (Hasta 2, 3 a 5, De 6 a 10, De 11 a 50, De 51 a 250, De 251 y más) agrupados bajo micro, pequeñas, medianas y grandes. | Es exactamente la forma de la hoja `TablasCon100` del indicador 01 (columnas `Grupos` y `Estrato`). |
| **C-5. Año y línea de fuente** | **Censos Económicos 2024.** Línea de fuente: "Fuente: INEGI. Censos Económicos (CE), 2024." | Comprobado sobre cemento: las cifras de los Excel CE son idénticas a las de la maqueta (estrato "Hasta 2": 41.1 % de las unidades, 7.0 % del personal, 0.6 % de la producción; mujeres 12.3 % y hombres 87.7 %). La base `VariablesCE Requeridas_02NOV25.xlsx` es, por tanto, del levantamiento 2024. |
| **C-8. Informalidad** | **Se presenta como lo que es**: unidades con hasta 5 personas ocupadas, con la definición censal completa, como en la maqueta. | La oración y el título dicen "(hasta 5 personas)"; nunca "de la industria". |

## Alcance (29 de septiembre de 2026)

La maqueta de cemento trae unos diez capítulos: introducción, delimitación, producción y
PIB, la industria en los estados, cadenas de valor, características de las unidades
económicas (Censos), personal ocupado, remuneraciones, precios al productor, comercio
exterior y clasificadores. **La maqueta se va a ir generando poco a poco.** El capítulo de
cadenas de valor ya existe (prompt 03); **el siguiente es el de Censos**, con los 12
indicadores que el programa ya calcula. Los demás capítulos usan fuentes que el programa no
tiene y no entran por ahora.

Orden del capítulo de Censos en la maqueta: tamaño según el personal ocupado (01); uso de
tecnología digital (02) y tipo de tecnología (06); ventas por internet (03) e ingresos de
las unidades que venden por internet (08); financiamiento (04) y sus fuentes (07);
establecimientos informales, hasta 5 personas (05); personal ocupado según sexo (09) y por
estrato (10); contratación de personal con discapacidad (11); y personal informal según sexo,
hasta 5 personas (12).

## Pendiente, NO ahora

Lo que la maqueta pide y los 12 Excel no traen, porque necesita más de un levantamiento u
otras fuentes, queda fuera del capítulo hasta que se decida lo contrario:

- Evolución del número de unidades económicas 2003–2025 (Censos 2004 a 2024 más el DENUE),
  de la industria y de cada clase.
- Participación de las mujeres comparada con la economía total, los comercios, los servicios
  y las manufacturas; y su evolución 2003–2023.
- Puestos de trabajo, índices de personal ocupado y remuneraciones medias.

## Advertencias guardadas para comentar más adelante

No se actúa sobre ellas ahora; se llevan a la responsable (y a Alejandro la tercera) cuando
toque:

1. **Indicador 08 mal leído en la maqueta.** La maqueta dice "la participación de las ventas
   por Internet en el total de los ingresos fue de 44.1 %". El indicador 08 mide los
   ingresos TOTALES de las unidades que venden por internet, no lo que vendieron por
   internet. El título de su gráfica tiene el mismo problema. La oración y el título del
   Word no pueden copiar esa frase (ver la sección 5 de la estructura).
2. **Desglose por clase SCIAN.** La maqueta repite gráficas y oraciones para cada clase
   (proveedores, clientes, tecnología, ventas por internet…), tanto en Censos como en cadenas
   de valor. Es el pendiente P-7 del prompt 03 y cambiaría también el capítulo de MIP. Los
   datos por clase ya existen en los Excel (un bloque por clase además del agregado).
3. **Un error escrito como dato en los Excel CE.** En cemento aparece el texto `#DIV/0!`
   en 82 celdas de los indicadores 02, 03, 04, 06, 07, 08, 10 y 11 cuando un estrato de una clase no tiene
   unidades (sobre todo 327399 "De 251 y más" y, en el 07, casi toda la clase 327310). Se
   pide al EQUIPO EXCEL que no escriba un error como valor (punto 3 de la petición, E4).
4. **Unidades de las tablas 06 y 07 en la maqueta.** Dicen "(Porcentajes respecto al
   total de cada estrato)", pero la base del 06 son las unidades que sí usaron tecnología
   y la del 07 las que sí obtuvieron financiamiento. Propuesta: "(Porcentajes respecto a
   las unidades económicas que usaron tecnología digital en cada estrato)" y su
   equivalente para financiamiento.

Siguen abiertos C-6 (contrato de hojas con el EQUIPO EXCEL, ya con propuesta), C-7
(auditoría) y C-10 (rangos de tamaño fuera de la manufactura). C-9 quedó programado el 19
oct 2026 y espera la revisión de la tutora a los criterios (PLAN 9.43).

# Pendientes por decidir en equipo (24 de septiembre de 2026)

- **C-1. ¿Hay maqueta?** DECIDIDO el 29 sep 2026: sí, `documentos/Maqueta Cemento26.docx` (ver arriba). Pregunta original: con el MIP, la responsable entregó `ModeloMaqueta_2.docx` y de ahí
  salió todo. ¿Existe una maqueta equivalente para el capítulo de Censos, o se trabaja
  sobre las páginas 25 a 32 del estudio publicado?
- **C-2. Qué indicadores entran y en qué orden.** DECIDIDO el 29 sep 2026: entran los 12; el orden, según la maqueta. Pregunta original: este borrador propone los 12 repartidos
  en siete secciones. ¿Entran todos? ¿Sobra alguno? ¿Falta algo que el programa no calcula?
- **C-3. ¿Documento aparte o un solo Word?** DECIDIDO el 29 sep 2026: un solo Word. Pregunta original: en el estudio publicado, el capítulo de
  cadenas de valor va antes que el de Censos. Si se unen, este capítulo iría después del
  actual; si no, sería un segundo archivo por industria. Y en ese caso, cómo se llama.
- **C-4. Tamaños o estratos.** DECIDIDO el 29 sep 2026 por la maqueta: los dos a la vez (ver arriba). Pregunta original: El estudio publicado usa cuatro tamaños (micro, pequeñas,
  medianas y grandes); nuestros Excel traen seis estratos agrupados en esos cuatro.
  ¿Se presentan los cuatro grupos, los seis estratos, o ambos?
- **C-5. Año y línea de fuente.** DECIDIDO el 29 sep 2026: Censos Económicos 2024 (ver arriba). Pregunta original: Confirmar con qué levantamiento de los Censos Económicos
  corresponden los datos y, por lo tanto, qué dice exactamente la línea de fuente.
- **C-6. Contrato con el EQUIPO EXCEL.** Propuesta escrita el 29 sep 2026 en "Lo que el
  Word necesita del Excel de Censos" (9.25 del plan); falta que la acepte Alejandro. Pregunta
  original: las hojas de la tabla de anclajes hoy no son un compromiso. Si este capítulo se aprueba, hay que fijarlas en PLAN_EQUIPO.md como se hizo
  con las seis hojas del Excel MIP.
- **C-7. Auditoría.** Si el capítulo se aprueba, el prompt 04 necesita una sección
  equivalente a la 7.2 para comprobar que toda cifra del Word de Censos existe idéntica en
  su Excel.
- **C-8. Informalidad.** DECIDIDO el 29 sep 2026 por la maqueta: hasta 5 personas, con la definición censal (ver arriba). Pregunta original: ¿Se presenta como lo que es (micro de hasta 5 personas) o se pide
  a la tutora una base con informalidad para todos los estratos? No se puede decir "de la
  industria" con los datos de hoy.
- **C-9. Oraciones comparativas** (29 sep 2026). DECIDIDO el 3 oct 2026 (Lázaro y Alejandro): las escribe la etapa 1, un campo por oración, con reglas y umbrales acordados con la responsable; el Word solo las lee (PLAN_EQUIPO.md 6.2, tareas E11 y W8). PROGRAMADO el 19 oct 2026 con la opción (a) y los criterios de la sección "Oraciones comparativas: hoja Oraciones"; queda que la tutora revise esos criterios (PLAN 9.43). Ocho oraciones de la maqueta comparan
  estratos o eligen el mayor (secciones 1, 2, 3, 4, 6, 7, 10 y 11 de la estructura). Por
  el contrato del 28 sep el Word no compara. Opciones: (a) el EQUIPO EXCEL escribe un campo
  por oración con una regla acordada con la responsable (por ejemplo, "más utilizada" = la
  primera fila de 06; "conforme aumenta el tamaño" = cada estrato mayor o igual que el
  anterior), como en 5.4; (b) las escribe una persona después de generar el Word, y el
  Word deja el marcador; (c) se cambian por oraciones de lectura con cifras fijas (por
  ejemplo, micro frente a grandes). Mientras no se decida, el Word pone [PENDIENTE].
- **C-10. Rangos de tamaño fuera de la manufactura** (29 sep 2026). La tabla de rangos de
  la maqueta (micro hasta 10 personas, pequeñas de 11 a 50, medianas de 51 a 250, grandes
  de 251 y más) es la de la industria. Para comercio y servicios (Restaurantes,
  Lavanderías) el acuerdo del DOF de 2009 usa otros cortes. ¿Se muestra la misma tabla
  para todas, se ajusta por sector o se omite en esas industrias?
  **Resuelta (respuesta de la tutora a la pregunta 4, 16 dic 2026):** en servicios, el estrato
  agrupado de 51 a 250 se llama «Medianas», como en la industria. Es lo que ya hacía el programa
  (tabla de rangos, gráficas y oraciones); no cambia nada.

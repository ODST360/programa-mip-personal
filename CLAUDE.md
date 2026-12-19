# Instrucciones permanentes para la IA que trabaje en este repositorio

Aplica a cualquier asistente (Claude Code, Copilot, ChatGPT u otro). Léelo completo
antes de tocar un archivo. Base: COPILOT.md de la tutora (8 sep 2026), adaptado al
programa real.

## Qué es el programa

Dos pasos, sin configuración:

    python3 ejecutar.py      indicadores de Censos Económicos + Excel MIP por industria
    python3 reporte_mip.py   reporte Word por industria a partir de esos Excel
    python3 exportar_csv.py  (opcional) CSV para la maqueta: tablas del Word y hojas del Excel

PRIORIDAD ACTUAL (5 nov 2026, PLAN_EQUIPO.md sección 6.4 y 9.52): integrar la industria
gráfica (SCIAN 3231) con los tabulados de los Censos 2024 de la tutora. Alejandro elige las
bases y agrega 3231 a Parametros y al catálogo. Acuerdo del 12 nov 2026 (sección 6.4): Alejandro
ARMA la base limpia de variables requeridas con `generar_base_limpia.py` y Lázaro la REVISA con
`revisar_variables_ce.py` (antes `armar_variables_ce.py`; clasifica cada celda contra el libro con
texto y da un veredicto APROBADA, REVISAR o NO USAR; no modifica nada). Ningún programa escribe en `datos/`.
La maqueta final queda en pausa.

ENCARGO DE LA TUTORA (acuerdo del 18 nov 2026, PLAN_EQUIPO.md sección 6.5 y 9.54 a 9.57):
primero estabilizar `main` (orden de fusión en 9.54); después auditoría cruzada y un documento
de arquitectura propio por persona, hecho de forma crítica y con evidencia, siguiendo
`documentos/arquitectura/GUIA_documento_arquitectura.md`. Si te piden ese documento, no leas
el de la otra persona ni copies el de la tutora.

Paso 1b en construcción (acuerdo del 22 oct 2026, PLAN_EQUIPO.md sección 6.3):
`python3 ejecutar_series.py` (nombre decidido el 3 nov 2026; no `series_inegi.py`, que al
importar chocaría con `motores/series_inegi.py`), series del INEGI (PIB trimestral SCNM,
EMIM, INPC, INPP) por industria, leídas por IQY sin token desde `datos/series/`, con copia CSV fechada y Excel
`Series_<Industria>_Resultados.xlsx` que el Word lee como tercer insumo. Su contrato será
`prompts/07_Series_INEGI.md` (por escribir) y la sección 5.7 del plan. Base: la maqueta
final `prompts/referencias/MaquetaCalzado26_VF.pdf` y `documentos/Maqueta_Calzado_y_plan_2026-10-22.md`.

Tres etapas lógicas: 1) cálculo MIP (`ejecutar.py`, `motores/`), 2) gráficas en el
Excel (`motores/mip_por_industria.py`), 3) Word (`reporte_mip.py`). La etapa 1 es la
ÚNICA que calcula. Las etapas 2 y 3 leen resultados y solo presentan: no recalculan,
no normalizan, no corrigen cifras. Contrato confirmado el 28 sep 2026: el Word no hace
NINGÚN cálculo (ni sumas, ni restos, ni rankings, ni comparaciones entre celdas); lo
que necesite, la etapa 1 lo escribe en el Excel (PLAN_EQUIPO.md, 5.4).

## Archivos rectores (en este orden si se contradicen)

1. `prompts/01_Motor_MIP_por_Industria.md` — contrato metodológico.
2. `prompts/02_Graficas_Excel.md` — Chartsheets, hoja Comparativos y PNG para el Word.
3. `prompts/03_Reporte_Word.md` — el Word según la maqueta de la responsable.
4. `prompts/04_Auditoria.md` — cómo se audita todo lo anterior.
5. `prompts/06_Exportacion_CSV.md` — CSV para la maqueta (formato de la tutora, 15 oct
   2026): `exportar_csv.py` reutiliza los lectores de `reporte_mip.py` y no calcula nada.
6. `PLAN_EQUIPO.md` — reparto de trabajo, contratos entre equipos, pendientes. La
   sección 6.3 (22 oct 2026) es el plan vigente para las series del INEGI y la maqueta
   final; `prompts/07_Series_INEGI.md` será su contrato cuando exista.
7. `prompts/referencias/ModeloMaqueta_2.docx` — referencia visual del Word.

Cada prompt termina con "Pendientes por decidir en equipo". No los resuelvas por tu
cuenta: son decisiones de las personas.

## Trabajo en equipo (PLAN_EQUIPO.md, secciones 2 a 4)

DESDE EL 18 DIC 2026 (PLAN_EQUIPO.md, sección 6.7): Lázaro terminó su servicio social y Alejandro
queda a cargo de TODO el programa, Excel y Word. Mientras trabaje solo, esto manda sobre lo que
dicen las viñetas de abajo:

- No hay «otro equipo»: puede editar cualquier archivo. La división EXCEL/WORD sigue sirviendo para
  saber dónde vive cada cosa y qué contrato toca un cambio (qué lee el Word de qué hoja), no para
  pedir permiso.
- No hay revisión cruzada obligatoria ni «Approve» de otra persona. No le pidas a tu usuario que
  espere la aprobación de alguien que ya no está.
- Sigue valiendo: ramas cortas y Pull Request (deja la historia y permite deshacer), «Create a merge
  commit», anotar en la bitácora del plan, y TODO lo de «Antes de dar algo por terminado». Sin un
  segundo par de ojos, las pruebas y la corrida con todas las industrias son la única revisión: no
  se saltan.
- Cuando entre otra persona al proyecto, se restablece la revisión cruzada con la regla de fusión
  de abajo y se anota en la sección 6.7 del plan quién revisa a quién.
- Empieza por `documentos/Traspaso_Word_2026-12.md` (qué recibes del Word) y por los pendientes
  9.68 a 9.73 del plan.

Lo que sigue es el acuerdo que rigió hasta el 18 dic 2026; se conserva porque explica por qué el
programa está repartido así y vuelve a aplicar cuando haya dos personas.

- EQUIPO EXCEL es dueño de `ejecutar.py`, `motores/`, `datos/`, prompts 01 y 02.
- EQUIPO WORD es dueño de `reporte_mip.py` y de la carpeta `word/` con sus módulos
  (`lectores`, `formato`, `censos`, `clases`, `inicio`, `series`; en la raíz como `word_*.py` hasta el 1 nov 2026), del prompt 03 y de `exportar_csv.py` con el
  prompt 06 (solo lee los Excel; si cambian hojas finales o campos solo-Word, se avisa).
- `LEEME.txt`, `README.md`, `requirements.txt`, `empaquetar.py`, `consola.py`,
  `PLAN_EQUIPO.md` y el prompt 04 son compartidos: se editan avisando y anotando en la
  bitácora del plan. `consola.py` solo presenta mensajes (colores, símbolos, avance,
  resumen); los textos de cálculo y verificación los escribe cada programa.
- Pregunta a tu usuario de qué equipo es y no edites archivos del otro equipo. Si
  necesitas algo de ese lado, anótalo como pendiente en PLAN_EQUIPO.md.
- Contrato confirmado el 28 sep 2026: Alejandro (EQUIPO EXCEL) hace los pasos de Excel y
  Lázaro (EQUIPO WORD) el Word. Lo que le toca hacer a cada uno está en PLAN_EQUIPO.md,
  sección 6.1 (tareas E1 a E6 y W1 a W5); empieza por ahí.
- Acuerdo del 22 oct 2026 (sección 6.3 del plan): las series del INEGI se reparten por
  fuente, Alejandro el núcleo y la familia SCNM, Lázaro la familia mensual (EMIM, INPC,
  INPP) en `motores/series_mensuales.py` con acuerdo previo y revisión de Alejandro. Desde
  el 2 nov 2026 Lázaro también tiene S1 y S2 (PIB trimestral) en `motores/series_pib.py`,
  en las mismas condiciones; a Alejandro le quedan S3, S7 y S8. Las
  series se obtienen por IQY, sin token; nunca claves ni direcciones escritas en el código.
- `main` recibe cambios por Pull Request desde ramas cortas.
- Acuerdo del 3 nov 2026 (PLAN_EQUIPO.md, sección 3 y bitácora): Lázaro (EQUIPO WORD) escribe,
  en dos archivos del EQUIPO EXCEL y con revisión de Alejandro en el PR, las gráficas
  `s01_pib_trimestral.png` y `s02_participacion.png` en `motores/graficas_series.py` y las
  oraciones por unidad de Censos (E20) en `motores/generar_indicadores_SELECTOR.py`. Mientras
  esos PR estén abiertos, el EQUIPO EXCEL no edita esos dos archivos sin avisar antes; lo demás
  de ellos sigue siendo suyo.
- Regla de fusión (acuerdo Lázaro–Alejandro del 3 nov 2026): un PR que solo toca archivos del
  equipo que lo abre, más archivos compartidos (bitácora, `CLAUDE.md`, `LEEME.txt`…), lo
  fusiona su dueño y le avisa al otro; un PR que toca archivos del otro equipo (por ejemplo,
  `motores/` o `datos/` desde el EQUIPO WORD) necesita la aprobación ("Approve") del otro antes
  de fusionarse. Desde el 24 nov 2026 los PR del EQUIPO WORD esperan además la revisión de
  Alejandro antes de fusionarse, aunque solo toquen archivos del Word, porque él hereda el Word
  (PLAN_EQUIPO.md 6.5 y bitácora); nada va directo a `main`. Siempre "Create a merge commit";
  en los PR apilados se borra la rama del PR fusionado (o se cambia la base a `main`) antes de
  fusionar el siguiente.

## Reglas de desarrollo

- Códigos SCIAN siempre como texto; quitar únicamente un sufijo `.0`.
- Detección dinámica de hojas, encabezados, filas, columnas y bloques. Nunca rangos
  ni posiciones fijas. Aceptar nombres de hoja con o sin acento ("Doméstica").
- No modificar nunca nada de `datos/` ni de `prompts/referencias/`.
- Los resultados van solo a `resultados/` (está en .gitignore; nunca se versionan).
- Nunca inventar, estimar ni rellenar cifras. Si falta un dato, se omite y se avisa
  en consola y en el documento; el Word usa marcadores resaltados solo en los casos
  que define el prompt 03.
- Reglas por rasgo (aprobadas por la tutora el 3 nov 2026): un caso nuevo de una industria
  se resuelve como un RASGO que se detecta en los datos o se declara en el catálogo
  (`motores/catalogo_industrias.py`), nunca con una condición con el nombre de la industria,
  para que otra industria con el mismo rasgo lo reutilice. Ejemplos: una sola clase (no hay
  páginas por clase), estratos sin unidades económicas (se omiten), clase que una fuente no
  publica (se explica en una nota).
- Participaciones y pesos (cálculos verticales; tutora, 3 nov 2026): siempre a precios
  corrientes y valor agregado contra valor agregado (la industria entre manufacturas o
  entre el total de las actividades). Nunca dividir entre el PIB total a precios de mercado,
  que incluye los impuestos a los productos netos de subsidios.
- TEXTOS DEL WORD (tutora, 24 nov 2026: «no dejen que la IA invente los textos»): cada oración
  del Word se copia palabra por palabra de la maqueta de la tutora; solo cambian el nombre de la
  industria, las cifras y las actividades que se leen del Excel. Las frases que en la maqueta solo
  valen para una industria las escribe la tutora en `word/textos_industria.py`; si una industria
  no las trae, la oración se omite. Ninguna IA redacta, completa ni "mejora" texto del Word. Si
  los datos no encajan en una oración de la maqueta, se marca [PENDIENTE] y se pregunta a la
  tutora (`documentos/Preguntas_tutora_2026-11-24.md`). Prueba: `pruebas/prueba_word_maqueta_mip.py`.
- Mensajes, errores y comentarios en español, pensados para quien no programa.
- Nada de `TODO`, `pass`, pseudocódigo ni funciones vacías en el código entregado.
- Sin dependencias nuevas fuera de `requirements.txt` (openpyxl, python-docx,
  matplotlib) salvo acuerdo del equipo. Python 3.8 o superior.

## Origen de los datos y justificación económica (tutora, 28 sep 2026)

El programa tiene que poder demostrar que funciona. El análisis económico va primero y
el código se subordina a él.

- Toda cifra se rastrea hasta la base del INEGI: archivo, hoja, fila o columna, fórmula
  (numerador y denominador) y unidad. Cada etapa lo deja escrito donde vive:
  - Etapa 1 (MIP): `prompts/01`, comentarios de `motores/` y la hoja Validacion.
  - Etapa 1 (Censos): `prompts/05`, sección "Origen de cada indicador", y los comentarios
    de `generar_indicadores_SELECTOR.py`.
  - Etapa 3 (Word): `prompts/03`, sección "Origen de cada cifra del Word", y los
    comentarios de `reporte_mip.py`.
  - Mapa completo de la cadena: sección 11 de PLAN_EQUIPO.md.
- Cada decisión metodológica (qué base, qué denominador, qué se excluye, qué gráfica)
  lleva su razón económica, no solo "así venía en la referencia".
- Una cifra que el programa derive en lugar de leer (una suma, un resto, un umbral) se
  señala en el código y en el prompt de su etapa.
- Código nuevo sin su origen documentado no se da por terminado. Si el origen está en
  archivos del otro equipo, se pide en PLAN_EQUIPO.md y no se adivina.

## Antes de dar algo por terminado

- Correr la etapa que cambiaste con TODAS las industrias de `datos/` y confirmar que
  no hay errores: `python3 ejecutar.py` (opción 3, Enter) o `python3 reporte_mip.py`
  (Enter = todas).
- Excel: abrir el archivo (o inspeccionar el XML) y comprobar que las Chartsheets no
  están en blanco y apuntan a los rangos correctos; la hoja Validacion debe describir
  la corrida.
- Word: toda cifra debe existir idéntica en el Excel MIP de esa industria. Revisar
  que cada sección quepa en su página y que la fuente vaya bajo cada gráfica.
- Si cambiaste un contrato (hojas, nombres de PNG, anclajes que lee el Word), anotarlo
  en la bitácora de PLAN_EQUIPO.md y en el prompt correspondiente.
- Datos sintéticos solo para pruebas locales, identificados como tales, nunca en
  `resultados/` ni presentados como resultados reales.

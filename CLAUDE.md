# Instrucciones permanentes para la IA que trabaje en este repositorio

Aplica a cualquier asistente (Claude Code, Copilot, ChatGPT u otro). Léelo completo
antes de tocar un archivo. Base: COPILOT.md de la tutora (8 sep 2026), adaptado al
programa real.

## Qué es el programa

Dos pasos, sin configuración:

    python3 ejecutar.py      indicadores de Censos Económicos + Excel MIP por industria
    python3 reporte_mip.py   reporte Word por industria a partir de esos Excel

Tres etapas lógicas: 1) cálculo MIP (`ejecutar.py`, `motores/`), 2) gráficas en el
Excel (`motores/mip_por_industria.py`), 3) Word (`reporte_mip.py`). La etapa 1 es la
ÚNICA que calcula. Las etapas 2 y 3 leen resultados y solo presentan: no recalculan,
no normalizan, no corrigen cifras.

## Archivos rectores (en este orden si se contradicen)

1. `prompts/01_Motor_MIP_por_Industria.md` — contrato metodológico.
2. `prompts/02_Graficas_Excel.md` — Chartsheets, hoja Comparativos y PNG para el Word.
3. `prompts/03_Reporte_Word.md` — el Word según la maqueta de la responsable.
4. `prompts/04_Auditoria.md` — cómo se audita todo lo anterior.
5. `PLAN_EQUIPO.md` — reparto de trabajo, contratos entre equipos, pendientes.
6. `prompts/referencias/ModeloMaqueta_2.docx` — referencia visual del Word.

Cada prompt termina con "Pendientes por decidir en equipo". No los resuelvas por tu
cuenta: son decisiones de las personas.

## Trabajo en equipo (PLAN_EQUIPO.md, secciones 2 a 4)

- EQUIPO EXCEL es dueño de `ejecutar.py`, `motores/`, `datos/`, prompts 01 y 02.
- EQUIPO WORD es dueño de `reporte_mip.py` y del prompt 03.
- `LEEME.txt`, `README.md`, `requirements.txt`, `empaquetar.py`, `PLAN_EQUIPO.md` y
  el prompt 04 son compartidos: se editan avisando y anotando en la bitácora del plan.
- Pregunta a tu usuario de qué equipo es y no edites archivos del otro equipo. Si
  necesitas algo de ese lado, anótalo como pendiente en PLAN_EQUIPO.md.
- `main` recibe cambios por Pull Request desde ramas cortas.

## Reglas de desarrollo

- Códigos SCIAN siempre como texto; quitar únicamente un sufijo `.0`.
- Detección dinámica de hojas, encabezados, filas, columnas y bloques. Nunca rangos
  ni posiciones fijas. Aceptar nombres de hoja con o sin acento ("Doméstica").
- No modificar nunca nada de `datos/` ni de `prompts/referencias/`.
- Los resultados van solo a `resultados/` (está en .gitignore; nunca se versionan).
- Nunca inventar, estimar ni rellenar cifras. Si falta un dato, se omite y se avisa
  en consola y en el documento; el Word usa marcadores resaltados solo en los casos
  que define el prompt 03.
- Mensajes, errores y comentarios en español, pensados para quien no programa.
- Nada de `TODO`, `pass`, pseudocódigo ni funciones vacías en el código entregado.
- Sin dependencias nuevas fuera de `requirements.txt` (openpyxl, python-docx,
  matplotlib) salvo acuerdo del equipo. Python 3.8 o superior.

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

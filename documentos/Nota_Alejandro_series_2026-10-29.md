# Nota para Alejandro: qué falta para integrar las series a `main`

29 de octubre de 2026 · De Lázaro (EQUIPO WORD) para Alejandro (EQUIPO EXCEL) y su asistente.
Contexto obligatorio antes de tocar código: `CLAUDE.md`, `PLAN_EQUIPO.md` sección 6.3
(decisión del 29 oct, "Decisiones tomadas"), `prompts/07_Series_INEGI.md` y
`documentos/Exploracion_fuentes_series_2026-10-28.md`.

## 1. Lo decidido hoy (no se vuelve a discutir)

- **Vía híbrida.** IQY automático sin token en el Banco de Indicadores y en la herramienta de
  índices de precios; XLSX manual mensual del tabulado de la EMIM (periodo completo, un
  archivo para todas las industrias, no acumulado); SAIC por censo. Sin API, token ni registro.
- **Archivos comunes por fuente, recorte por catálogo.** Cada descarga trae todas las ramas y
  clases de 31-33 y vive en `datos/series/comunes/`; el programa recorta por industria con
  `motores/catalogo_industrias.py`. Ningún código SCIAN, nombre de industria ni nombre de
  archivo de una industria se escribe en el código.
- **Reparto.** Alejandro: núcleo, familia SCNM (S1, S2, S3, S7, S8), `series_inegi.py` de la
  raíz que recorre las industrias, contrato 5.7 y `motores/graficas_series.py`. Lázaro:
  `motores/series_mensuales.py` (S4, S5, S6, S9, S10, con la deflactación) sobre tu núcleo y
  con tu revisión, y todas las páginas del Word. Si prefieres llevar tú S4 y S5 porque ya los
  tienes, se cambia el reparto en el plan; solo hay que decirlo.

## 2. Estado de tus cuatro ramas (revisadas y probadas el 29 oct)

| Rama | Qué trae | Estado | Problema para fusionar |
|---|---|---|---|
| `borrador/s-b-nucleo` | Núcleo `motores/series_inegi.py` (IQY del Banco, copias CSV, respaldo sin internet, repetidas por nombre+unidad+valores), catálogo de claves, IQY de S3 y S7-S8, prompt 07 v0.3, `pruebas/prueba_series_inegi.py` | Probado: los 5 IQY de Calzado responden; sin internet usa copias | Solo bitácora del PLAN. Avisa "(fila vacía)" en todas las series: conviene saltar en silencio la fila final vacía del INEGI. Regenerar las copias CSV de S3 y S4_S5_S6 con la regla nueva |
| `alejandro/emim-xlsx-fuente` | `motores/lector_emim_xlsx.py` con la MISMA salida que `obtener_serie`, comparador IQY vs tabulado, 11 pruebas | Probado: 11/11; tabulado = IQY mes a mes en personal y volumen | Solo bitácora. Contiene al núcleo |
| `alejandro/series-emim-calzado` | `series_inegi.py` raíz, OTRO `motores/series_inegi.py` (escritor de Excel), OTRO `motores/lector_emim_xlsx.py`, `motores/series_mensuales.py`, `motores/graficas_series.py`, 11 pruebas | Probado: genera `Series_Calzado_Resultados.xlsx` (S4, S5, Oraciones, Validacion) y dos PNG; variaciones correctas | Ver sección 3: choca con las dos ramas anteriores y tiene Calzado escrito en el código |
| `alejandro/c3-origen` | Top 15 sin Resto en Origen, Top 10 por clase | Fusiona limpio; el Word ya tolera que no haya fila Resto | Ninguno. Abrir el PR |

Ramas que ya se pueden borrar: `alejandro/ca1-clase-destaca` (superada por el PR #70),
`alejandro/s-a-iqy-catalogo` (contenida en el núcleo).

## 3. Qué cambiar en `series-emim-calzado` para que entre a `main`

1. **Un solo `motores/series_inegi.py`: el núcleo.** El escritor de Excel que hoy lleva ese
   nombre pasa a otro módulo, por ejemplo `motores/excel_series.py`. Conflicto directo con
   `borrador/s-b-nucleo`.
2. **Un solo `motores/lector_emim_xlsx.py`.** Conservar el de `emim-xlsx-fuente` (devuelve la
   misma estructura que el núcleo, que es lo que permite que una serie venga de IQY o de XLSX
   sin que el resto lo note) y adaptar el escritor a esa salida. Hoy la rama trae otra versión
   con 530 líneas cambiadas.
3. **Sin Calzado en el código.** Quitar `CODIGOS_BASE`, `CODIGOS_CLASE`, `DESCRIPCIONES`,
   `NOMBRE_ARCHIVO = "Series_Calzado_Resultados.xlsx"` y `resultados/Calzado`. Los códigos
   y nombres salen del catálogo (`catalogo_industrias.py`) y de los encabezados de la fuente;
   el archivo es `Series_<Industria>_Resultados.xlsx` en `resultados/<Industria>/Series/`;
   `series_inegi.py` recorre las industrias del catálogo como `ejecutar.py`.
4. **Rótulos de `Oraciones` del contrato**, no "código 3162". Son los del prompt 07 y de la
   tabla del prompt 03 v2.11 ("Capítulo de Producción…"): por serie, `Variación anual volumen
   EMIM, industria`, `Variación anual volumen EMIM, clase <código>`, `Variación anual volumen
   EMIM, manufacturas` y `Periodo EMIM` (texto ya redactado: "agosto de 2026"); igual para
   personal y remuneraciones. El Word lee esos rótulos y no calcula ni redacta periodos.
5. **Clases no publicadas** (316219 en la EMIM): no se inventan; van listadas en Validacion con
   la causa y no aparecen en Oraciones ni en la gráfica (P-23 del prompt 03).
6. **Avisos legibles.** "S4_EMIM_volumen, SCIAN 3162: AVISO." no dice nada; que diga qué
   pasó (por ejemplo "4 meses del encabezado sin dato publicado: 2026/09 a 2026/12").
7. **Contrato 5.7 en el plan** antes de que el Word lo lea (pendiente 9.46): hojas, columnas,
   rótulos de Oraciones, filas de Validacion y nombres de PNG. La propuesta está en el prompt
   07 ("Especificación del Excel de series") y los rótulos por página en el prompt 03 v2.11.

## 4. Orden de fusión propuesto

1. `borrador/s-b-nucleo` (con las copias CSV regeneradas y la fila vacía en silencio).
2. `alejandro/emim-xlsx-fuente`.
3. `alejandro/series-emim-calzado` reescrita sobre las dos anteriores según la sección 3.
4. `alejandro/c3-origen`.
5. `word-exploracion-fuentes` de Lázaro (documento de exploración, decisión del 29 oct en el
   PLAN, `pruebas/lector_precios_iqy.py` con la misma salida que `obtener_serie` para los IQY
   de índices de precios, prompt 03 v2.11). Fusiona limpio; solo bitácora si entra después.
   El lector de precios se mueve a `motores/` cuando tú lo decidas; está listo para eso.

Cada fusión con `ejecutar.py` opción 3 y `reporte_mip.py` con las seis industrias sin errores,
como dice `CLAUDE.md`.

## 5. Lo que necesita el EQUIPO WORD de ti para avanzar

- El núcleo en `main` (para escribir `series_mensuales.py` encima, o revisar el tuyo).
- El contrato 5.7 con los rótulos de la sección 3.4 (para programar las once páginas del
  Word: 4 a 7, 75, 76, 90 a 95).
- El pastel `demanda_ab` de `graficas_png.py` al bloque A (pendiente desde el 23 oct; hoy el
  texto dice 16.4 / 83.6 y el pastel 16.5 / 83.5).

## 6. Lo que el EQUIPO WORD ya dejó listo

- Formato del IQY de índices de precios y lector con la salida del núcleo:
  `pruebas/lector_precios_iqy.py`, `pruebas/prueba_iqy_precios.py`,
  `datos/series/calzado/S10_inpp_3162_base2025.iqy` con copia CSV.
- Qué lee el Word de cada página y con qué rótulos: prompt 03 v2.11, sección "Capítulo de
  Producción, personal, remuneraciones y precios".
- Preguntas que siguen para la tutora: fórmula de remuneraciones en pesos (p. 91), base del
  INPP (julio 2025 vs julio 2019), genérico del INPC por industria, clases no publicadas.

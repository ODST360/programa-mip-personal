# Nota para Alejandro (y su IA): estado al 30 de octubre de 2026 y qué sigue en series

Escrita por Lázaro (EQUIPO WORD) al cierre de la reunión del 30 oct. Complementa, no
sustituye, `documentos/Nota_Alejandro_series_2026-10-29.md` (los siete cambios para la rama
`series-emim-calzado` siguen vigentes). Todo lo de aquí ya está en `PLAN_EQUIPO.md`
(pendiente 9.48 y la DECISIÓN DEL 30 OCT en 6.3, rama `plan-reunion-30-oct`, PR por fusionar).

## 1. Qué entró a `main` hoy

| PR | Rama | Qué es | Estado |
|---|---|---|---|
| #77 | `alejandro/nucleo-fila-vacia` | Núcleo `motores/series_inegi.py` (S-B) con el arreglo de `_Tablas`: la "(fila vacía)" era el espaciador de la maquetación del INEGI. 12 pruebas en `pruebas/test_series_inegi.py`. | FUSIONADO. Lázaro lo probó con el IQY común del PIB (117 series, 1980 a 2026/02) y con `S7_S8` de Calzado: sin avisos, copias correctas. |
| #78 | `alejandro/pastel-demanda-bloque-a` | El pastel `demanda_ab` de `graficas_png.py` lee el bloque A de Demandas, las mismas celdas que el Word. | FUSIONADO. Comprobado en las seis industrias: misma fila que `word_lectores.parse_demandas` (Calzado 16.4 / 83.6, Cerveza 9.7 / 90.3, Cemento 96.2 / 3.8, Automotriz 12.5 / 87.5, Chocolate 10.7 / 89.3, Textil 33.3 / 66.7). Cierra el pedido del 23 oct. |
| #79 | `word-tarjeta-insumos` | Tarjeta de instrucciones para la base que falta: `datos/series/comunes/INSTRUCCIONES.md` + `consola.tarjeta_insumo`. Enganchada en `pruebas/recorte_por_catalogo.py`. | FUSIONADO. `consola.py` es compartido; anotado en bitácora. |

Observación menor del #77, no bloquea: en el resumen de consola de `prueba_series_inegi.py`
las dos series de puestos de 3162 salen con el mismo nombre ("3162 Fabricación de calzado |
Número de unidades"), porque `describir_encabezado` toma solo el último tramo. El encabezado
completo sí las distingue (remunerados dependientes frente a no dependientes). Si Validacion
va a mostrar nombres cortos, conviene incluir el tramo anterior cuando dos series coincidan.

## 2. Ramas tuyas que siguen abiertas

| Rama | Contra `main` | Qué hacer |
|---|---|---|
| `alejandro/emim-xlsx-fuente` | LIMPIA (1 commit) | Fusionar. Lee los XLSX comunes `datos/series/comunes/EMIM_*.xlsx` tal cual (encabezado detectado por texto). |
| `alejandro/series-emim-calzado` | CONFLICTO add/add en `motores/series_inegi.py` | Reescribir sobre el núcleo (sección 3). |
| `alejandro/c3-origen` | LIMPIA (1 commit del 23 oct) | Fusionar o cerrar; decidirlo. |
| `alejandro/9-43-ventas`, `ca-clase-que-destaca`, `ca1-clase-destaca`, `s-a-iqy-catalogo`, `nucleo-fila-vacia`, `pastel-demanda-bloque-a`, `borrador/s-b-nucleo`, `series-periodos-con-marca` | Ya en `main` o superadas | Borrar en GitHub. |

## 3. Reescritura de `series-emim-calzado` (resumen de la nota del 29 oct)

1. Un solo `motores/series_inegi.py`: el núcleo que ya está en `main`. El escritor del Excel
   `Series_<Industria>_Resultados.xlsx` va en otro módulo (propuesto `motores/excel_series.py`).
2. Un solo lector EMIM: el de `emim-xlsx-fuente` (`motores/lector_emim_xlsx.py`), que lee los
   XLSX comunes; no otro `lector_emim_xlsx.py` ni el IQY de EMIM por industria.
3. Sin Calzado en el código: nada de `CODIGOS_BASE = ("31-33", "3162")` ni
   `NOMBRE_ARCHIVO = "Series_Calzado_Resultados.xlsx"`. Industria y códigos salen de
   `catalogo_industrias.obtener(clave)`; el recorte de los archivos comunes está probado en
   `pruebas/recorte_por_catalogo.py` para las 18 industrias (sirve de guía, no de módulo).
4. Rótulos de `Oraciones` exactamente como los del prompt 03 v2.11 (tabla del capítulo
   "Producción, personal, remuneraciones y precios"): "Variación anual PIB, último trimestre",
   "Periodo PIB", "Participación en manufacturas, último trimestre", "Lugar en el ranking",
   "Número de ramas", "Variación anual volumen EMIM, industria / clase <código> / manufacturas",
   "Periodo EMIM", "Puestos de trabajo, último año", "Remuneración media mensual, último año",
   "Variación anual INPC genérico / general", "Nombre del genérico", "Periodo precios",
   "Índice INPP general, último mes", "Base INPP". El Word no calcula nada: lo que necesite
   (variación, participación, ranking) lo escribe la etapa 1.
5. Clases que la EMIM o el INPP no publican: se omiten y se registran en Validacion con la
   razón ("la EMIM no publica 316219"); nunca se rellenan.
6. Avisos legibles por `consola.py` (ya está `tarjeta_insumo` para cuando falte un IQY o un
   XLSX de `datos/series/comunes/`: una línea, `con.tarjeta_insumo(nombre, ruta_md, carpeta)`).
7. Antes de que el Word lea: contrato 5.7 en `PLAN_EQUIPO.md` (pendiente 9.46) con nombre de
   cada hoja, columnas, rótulos de Oraciones y filas de Validacion.

Regla nueva del lector de precios (sección 9 del documento de exploración): un IQY de la
herramienta de índices de precios solo debe traer series de UNA estructura del árbol; si mezcla
dos, el servidor devuelve vacías las que siguen a la primera ajena. El lector de Lázaro
(`pruebas/lector_precios_iqy.py`, misma salida que `obtener_serie`) ya avisa por serie vacía.

## 4. Decisión del 30 oct: el genérico del INPC vive en el catálogo (tarea tuya, 9.48 j)

Acordado en la reunión: el índice de precios al consumidor que representa a cada industria se
guarda en `motores/catalogo_industrias.py`, no en `series_mensuales.py` ni en una hoja aparte.
Contrato del campo, en cada entrada de `CATALOGO`:

```python
"calzado": {
    "nombre_editorial": "la industria del calzado",
    "codigos": [ {"codigo": "3162", "rol": "rector"}, ... ],
    "inpc": {"nombre": "38 Calzado", "tipo": "agrupación"},
},
"cerveza": {
    ...,
    "inpc": {"nombre": "108 Cerveza", "tipo": "genérico"},
},
"cemento": {
    ...,
    "inpc": None,   # el consumidor no compra cemento: página 92 con el INPC general y nota
},
```

- `nombre` es el texto TAL COMO LO ESCRIBE EL INEGI en la herramienta de índices de precios
  (número y nombre del genérico o de la agrupación). Solo el nombre, no la clave: la clave viaja
  en el IQY común `datos/series/comunes/S9_inpc_*.iqy` y el lector empareja por ese texto
  (regla de no claves en el código).
- `tipo` es "agrupación" o "genérico".
- `None` para cemento, construcción, autotransporte, mensajería y mezcal (salvo que la tutora
  diga otra cosa, por ejemplo "106 Otros licores" para mezcal).
- Si una industria necesita varias agrupaciones (textil: 29 a 37), `inpc` puede ser una lista
  de diccionarios; cada una va en su renglón. No se promedian índices.
- La tabla propuesta para las 18 industrias está en la sección 8 de
  `documentos/Exploracion_fuentes_series_2026-10-28.md`. La valida la tutora (prompt 03, P-21);
  mientras, se usa tal cual.

Lo que hace Lázaro con eso: vuelve a bajar el IQY común del INPC con las series de las 18
industrias (hoy solo trae general + Calzado) y lee el campo desde `series_mensuales.py`.

## 5. Orden de fusión acordado

1. `alejandro/emim-xlsx-fuente` (limpia).
2. `alejandro/series-emim-calzado` reescrita sobre el núcleo + campo `inpc` en el catálogo +
   contrato 5.7.
3. `motores/series_mensuales.py` de Lázaro (EMIM, INPC, INPP, deflactación; PR revisado por ti).
4. Páginas del Word (prompt 03 v2.11) cuando exista el 5.7.

## 6. Qué puede hacer tu IA sin preguntar

- Partir de `main` (73f3069 o posterior), no de `borrador/s-b-nucleo`.
- Correr `python3 -m unittest pruebas.test_series_inegi` y
  `python3 pruebas/prueba_series_inegi.py datos/series/calzado --copias /tmp/copias` para ver
  la salida del núcleo; `python3 pruebas/recorte_por_catalogo.py` para ver el recorte por
  industria con los archivos comunes.
- Leer `prompts/07_Series_INEGI.md` v0.4 (tuyo) y el capítulo nuevo de `prompts/03_Reporte_Word.md`
  v2.11 (rótulos que el Word espera).
- No tocar `reporte_mip.py`, `word_*.py`, `exportar_csv.py` ni `pruebas/lector_precios_iqy.py`
  (EQUIPO WORD); si necesita algo de ahí, lo anota en `PLAN_EQUIPO.md`.

## 7. Pendientes con la tutora (9.45), con evidencia ya reunida

1. Fórmula de la remuneración media de la página 91 (ninguna construcción la reproduce;
   sección 10 del documento de exploración).
2. Variante del INPP general (133.8 / 1.3 % frente a 133.6 / 1.1 % de la maqueta).
3. Nombre del genérico del INPC por industria (tabla de la sección 8).
4. Qué hacer con las clases que la EMIM y el INPP no publican.

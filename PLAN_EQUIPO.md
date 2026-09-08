# PLAN_EQUIPO.md — Equipo MIP 2018 (provisional)

Fecha: 8 de septiembre de 2026. Estado: BORRADOR para acordar entre los dos equipos.
Este archivo es el acuerdo de trabajo. Si usas una IA (Claude, ChatGPT, Copilot…),
pégale este archivo completo al inicio de la sesión y dile a qué equipo perteneces.

## 1. Objetivo

Que el reporte Word de cada industria quede como la maqueta de la responsable del
proyecto: `MEJORAR MAQUETA/ModeloMaqueta_2.docx` (ejemplo: industria de la cerveza).
La maqueta es un capítulo narrativo estilo publicación INEGI: encabezados, párrafos de
análisis, una gráfica o tabla por bloque, notas al pie y una fuente bajo cada gráfica.

El flujo del programa no cambia:

    Paso 1  python3 ejecutar.py    ->  Excel MIP por industria      (EQUIPO EXCEL)
    Paso 2  python3 reporte_mip.py ->  Word por industria           (EQUIPO WORD)

El Word NO calcula nada: solo lee el Excel MIP y da formato. Por eso el punto de
encuentro entre los dos equipos es el Excel MIP (sección 5, "Contrato de datos").

## 2. Equipos y regla de oro

| Equipo       | Personas                     | Responsable de                                  |
|--------------|------------------------------|-------------------------------------------------|
| EQUIPO EXCEL | [nombre del compañero] + su IA | Todo lo que sea Excel: cálculos, hojas, gráficas |
| EQUIPO WORD  | Lázaro + Claude              | Todo lo que sea Word: estructura, textos, armado |

Regla de oro: cada equipo edita SOLO sus archivos (sección 3). Si necesita algo del
otro lado, lo pide anotándolo en la sección 9 (Pendientes) o en la 10 (Bitácora),
no lo hace por su cuenta.

## 3. Reparto de archivos

| Archivo / carpeta                                             | Dueño        |
|---------------------------------------------------------------|--------------|
| `ejecutar.py`, `motores/` (los tres módulos)                   | EQUIPO EXCEL |
| `datos/`, `prompts/PROMPT_graficas_excel.docx`, `prompts/PROMPT_MIP_POR_INDUSTRIA.md` | EQUIPO EXCEL |
| `reporte_mip.py` y cualquier módulo nuevo que use solo el Word | EQUIPO WORD  |
| `prompts/Prompt_Reporte_Graficas_MIP_Estilo_Automotriz.docx`   | EQUIPO WORD  |
| `textos_industrias/` (nueva, párrafos por industria; sección 7) | EQUIPO WORD |
| `LEEME.txt`, `README.md`, `requirements.txt`, `empaquetar.py`  | COMPARTIDOS: se editan al final y avisando |
| `PLAN_EQUIPO.md` (este archivo)                                | COMPARTIDO: cualquiera lo edita, siempre anotando en la Bitácora |
| `MEJORAR MAQUETA/`                                             | Referencia de la responsable. No se modifica. |

## 4. Ramas y forma de trabajo en git

- `main`: solo recibe cambios por Pull Request. Nadie hace commit directo a `main`.
- EQUIPO EXCEL trabaja en la rama `excel-maqueta` (ya existe `Modificar-gráficos` en
  el remoto y puede usarse esa, aún no tiene commits).
- EQUIPO WORD trabaja en la rama `word-maqueta`.
- Antes de abrir el PR, cada equipo trae `main` a su rama y corre su paso completo
  (paso 1 o paso 2) con TODAS las industrias para comprobar que nada se rompió.
- Los archivos COMPARTIDOS (LEEME, README) se tocan en un PR aparte al final, uno a
  la vez, para no generar conflictos.
- Nota sobre `.gitignore`: hoy ignora `*.xlsx`, `*.zip`, `resultados/` y los Word
  generados. El `Componentes_VBP_Cerv.xlsx` de la maqueta NO se sube al repo por esa
  regla; si se quiere versionar, hay que agregar una excepción (pendiente 9.1).

## 5. Contrato de datos (lo que el Word lee del Excel MIP)

### 5.1 Hojas de datos que NO deben cambiar de forma

El Word localiza los datos por estos anclajes. El EQUIPO EXCEL puede cambiar formato
visual (colores, anchos, negritas) y las Chartsheets sin límite, pero si mueve
alguno de estos anclajes el Word deja de leer y hay que anotarlo en la Bitácora.

| Hoja       | Anclaje que usa el Word                                                                                                   |
|------------|---------------------------------------------------------------------------------------------------------------------------|
| `InsTot`   | Columna B: fila "Total" y fila que empieza con "Resto de las actividades". Entre ellas, col A = código SCIAN, col B = concepto, col C = %. Título del bloque dos filas arriba de "Total" en col A. Se usa el ÚLTIMO bloque de la hoja. |
| `Origen`   | Columna B: fila que empieza con "Total ajustado". Desde ahí hasta la primera fila vacía: col A código, col B concepto, col C total, col D "Nacional %", col E "Importada %". |
| `Demandas` | Títulos de bloque en col A que contengan "Con FBKF ... utilización" y "Composición simplificada". La fila siguiente son encabezados con los textos exactos "Demanda intermedia", "Demanda final", "Consumo Privado", "Exportaciones". Se toma la ÚLTIMA fila con texto en col A del bloque (el agregado de industria). |
| `Clientes` | Columna A: fila que empieza con "DI - Demanda intermedia" y fila "Resto de las actividades". Entre ellas: col A = "código - denominación", col B = %. Último bloque de la hoja. |
| `VAB`      | Títulos en col A "A. ... absolutos" y "B. ... porcentajes"; debajo, filas "Insumos", "VAB", "VBP". Se toma la última columna numérica de cada fila. |

### 5.2 Hoja NUEVA `Comparativos` (la produce EQUIPO EXCEL, la lee EQUIPO WORD)

La maqueta tiene dos gráficas que hoy no existen en ningún Excel del programa:
el comparativo de origen de insumos y el comparativo de componentes del VBP, ambos
contra cuatro agregados de la economía. El archivo `MEJORAR MAQUETA/Componentes_VBP_Cerv.xlsx`
es el ejemplo del segundo bloque. Propuesta de hoja, dentro de cada
`MIP_<industria>_Resultados.xlsx`:

    A1  Comparativos — Insumos por origen y componentes del VBP (industria vs agregados)

    A3  A. Origen de los insumos (porcentaje de los insumos totales)
    A4  Concepto                     | B4 Insumos nacionales | C4 Insumos importados
    A5  Industrias manufactureras    | 51.3                  | 48.7
    A6  Economía nacional            | 61.8                  | 38.2
    A7  <nombre de la industria>     | 67.2                  | 32.8
    A8  Servicios                    | 77.4                  | 22.6
    A9  Comercios                    | 74.2                  | 25.8

    A11 B. Componentes del valor de la producción (porcentaje del VBP)
    A12 Concepto                     | B12 Insumos totales   | C12 Valor agregado bruto
    A13 Industrias manufactureras    | 69.7                  | 30.3
    A14 Economía nacional            | 45.1                  | 54.9
    A15 <nombre de la industria>     | 44.8                  | 55.2
    A16 Servicios                    | 28.1                  | 71.9
    A17 Comercios                    | 21.6                  | 78.4

Reglas:
- Los valores de ejemplo son los de la maqueta de cerveza; sirven para probar.
- Porcentajes con un decimal; cada fila suma 100.0. Orden de filas fijo.
- `<nombre de la industria>` = el mismo texto que usa el último bloque de `InsTot`.
- Si un agregado no se puede calcular, la celda se deja VACÍA, nunca 0.
- Qué sectores SCIAN forman "Industrias manufactureras", "Servicios", "Comercios" y
  "Economía nacional" lo decide y documenta EQUIPO EXCEL en la hoja `Validacion`.
- Mientras la hoja no exista, el Word omite esas dos páginas con un aviso. Nadie se
  bloquea.

### 5.3 Gráficas: cómo llegan del Excel al Word

Acuerdo: el ASPECTO de todas las gráficas y tablas es del EQUIPO EXCEL (en la maqueta,
proveedores, origen y clientes son tablas pegadas desde Excel; el resto son gráficas
de Excel). Un gráfico que vive dentro del Excel no pasa solo al Word: alguien tiene
que convertirlo en imagen. Propuesta:

- EQUIPO EXCEL deja, junto a cada `MIP_<industria>_Resultados.xlsx`, una carpeta
  `graficas/` con archivos PNG de nombre fijo:

  | Archivo                            | Contenido (bloque de la maqueta)                                |
  |------------------------------------|-----------------------------------------------------------------|
  | `proveedores.png`                  | Tabla Clase SCIAN / Concepto / % (Total + Top 10 + Resto)        |
  | `origen.png`                       | Tabla Clase SCIAN / Concepto / Total / Nal / Imp                  |
  | `origen_comparativo.png`           | Barras apiladas horizontales, 5 agregados (hoja Comparativos A)  |
  | `vbp_insumos.png`                  | Columnas "Insumos totales", 5 agregados (hoja Comparativos B)    |
  | `vbp_vab.png`                      | Columnas "Valor agregado bruto", 5 agregados (hoja Comparativos B)|
  | `demanda_intermedia_final.png`     | Pastel DI vs DF                                                  |
  | `demanda_final_componentes.png`    | Pastel Consumo privado vs Exportaciones                          |
  | `clientes.png`                     | Tabla Clase SCIAN / Actividad / % (Total + Top N + Resto)        |

- Requisitos de las imágenes: PNG, fondo blanco, 200 ppp o más, SIN título ni fuente
  dentro de la imagen (el Word pone el título, la línea "Porcentaje" y la fuente).
- Cómo se exportan (Excel por automatización, captura, matplotlib u otro) lo decide
  EQUIPO EXCEL.
- Regla en el Word: si el PNG existe, se inserta tal cual; si no existe, el Word usa
  provisionalmente su dibujo actual (matplotlib) y lo marca con una nota "gráfica
  provisional". Así el EQUIPO WORD puede probar todo el documento desde hoy.
- Alternativa si exportar PNG resulta difícil: EQUIPO EXCEL entrega la especificación
  exacta (tipo de gráfica, colores, tipografía) y EQUIPO WORD la dibuja. Se decide en
  el pendiente 9.2.

## 6. Tareas de cada equipo

EQUIPO EXCEL
1. Chartsheets y tablas con el aspecto de la maqueta.
2. Cálculo de los agregados y hoja `Comparativos` (5.2).
3. Exportación de las imágenes `graficas/` (5.3) o decisión de la alternativa.
4. No mover los anclajes de 5.1.
5. Entregar un Excel de prueba de Cerveza con todo lo anterior para que el Word se
   pruebe contra la maqueta real.

EQUIPO WORD
1. Reescribir la estructura del documento como la maqueta: sin portada, encabezados
   de sección, párrafos justificados, notas al pie, márgenes 0.5", título centrado con
   "Porcentaje" en renglón aparte y fuente "Fuente: INEGI. Elaborado con base en la
   Matriz de Insumo-Producto, 2018." bajo cada gráfica. Mismo orden de bloques que la
   maqueta.
2. Textos: plantillas llenadas con datos, oraciones comparativas calculadas, y
   párrafos por industria desde `textos_industrias/` (sección 7).
3. Lector de la hoja `Comparativos` con omisión y aviso si no existe.
4. Inserción de los PNG de `graficas/` con el respaldo provisional.
5. Marcador de texto en lugar del mapa de encadenamientos (sección 8).
6. Prueba con las 10 industrias que ya tienen Excel MIP; comparación contra la
   maqueta de cerveza.
7. Actualizar LEEME/README al final (PR aparte).

## 7. Textos del Word: qué se automatiza y qué no

En la maqueta hay tres tipos de párrafo:

- Tipo A, numéricos: se llenan solos con los datos del Excel. Ejemplo: "El 67.7% del
  total de insumos ... proviene de: Fabricación de envases..., Elaboración de malta y
  Cultivo de cebada grano" (suma de los cuatro primeros proveedores). "De los insumos
  totales..., el 67.2% fueron de origen nacional y el 32.8% importados. Destacan por
  ser 100% nacionales: ..." (filas de Origen con 100.0).
- Tipo B, comparativos: se calculan cuando exista la hoja `Comparativos`. Ejemplo: "La
  participación de los insumos nacionales ... fue mayor al que generaron la economía
  nacional y las industrias manufactureras y menor a los servicios y los comercios".
- Tipo C, cualitativos: hablan de la industria con conocimiento del negocio, no de
  cifras. Ejemplo: "este consumo corresponde a la compra de cerveza a través de los
  canales de venta de botella cerrada, como tiendas de abarrotes y de conveniencia";
  "la cerveza se utiliza en actividades como el de bares y restaurantes". Ningún
  programa puede escribir eso para calzado, cemento o lavanderías.

Propuesta para el tipo C: una carpeta `textos_industrias/` con un archivo por
industria (por ejemplo `cerveza.txt`) que trae, con una etiqueta por línea, los
huecos que la maqueta necesita:

    NOMBRE_INDUSTRIA=la industria de la cerveza
    NOMBRE_CORTO=cerveza
    ADJETIVO=cervecera                (para "Industria cervecera"; opcional)
    USO_DEMANDA_INTERMEDIA=el de bares y restaurantes, donde forma parte del proceso productivo
    CONSUMO_PRIVADO=la compra de cerveza a través de los canales de venta de botella cerrada, como tiendas de abarrotes y de conveniencia
    CLIENTES_DESCRIPCION=el consumo de cerveza en servicios como bares y restaurantes, donde se incorpora como parte de la oferta al consumidor

Si el archivo de una industria no existe o le falta una etiqueta, el Word escribe una
oración genérica sin el ejemplo y deja el hueco marcado en amarillo con
"[REDACTAR]" para que la responsable lo complete. Los textos fijos de la maqueta
(definiciones de MIP, de valor agregado, de demanda intermedia y final) se copian
tal cual, iguales para todas las industrias.

## 8. Fuera de alcance por ahora

- Mapa de encadenamientos (ilustración de la primera página de la maqueta). El Word
  deja en su lugar el título "Mapa de encadenamientos de la industria" y un texto
  marcado: "[Aquí va el mapa de encadenamientos de la industria]". Se decidirá
  después si se hace un esquema o lo elabora la responsable.

## 9. Pendientes por decidir

- [x] 9.1 RESUELTO (2026-09-08): `MEJORAR MAQUETA/` se versiona completa; se agregó la excepción `!MEJORAR MAQUETA/*.xlsx` al .gitignore.
- [ ] 9.2 Gráficas al Word: PNG exportados por EQUIPO EXCEL (opción A) o especificación para que dibuje EQUIPO WORD (opción B).
- [ ] 9.3 Definición de los agregados "Industrias manufactureras", "Servicios", "Comercios", "Economía nacional" (sectores SCIAN) — EQUIPO EXCEL.
- [ ] 9.4 Clientes: la maqueta muestra Top 14 + Resto (3.7); el programa hoy da Top 10 + Resto. ¿Cuál se queda? — EQUIPO EXCEL decide, EQUIPO WORD lee lo que venga.
- [ ] 9.5 Origen: la maqueta muestra Total + Top 10 y llama "Total" a lo que el programa llama "Total ajustado (sin comercio)". ¿Se cambia el rótulo o la nota? — EQUIPO EXCEL.
- [ ] 9.6 Preguntar a la responsable: en la maqueta, el mapa dice Consumo privado 43.8 % y Exportaciones 56.3 %, pero el texto y la gráfica dicen 41.7 % y 58.3 %. Y la nota de demanda final termina con "SUGIERO REPENSAR ESTO".
- [ ] 9.7 Nombre definitivo de la rama del EQUIPO EXCEL (`Modificar-gráficos` o `excel-maqueta`).
- [ ] 9.8 Quién redacta los textos tipo C de cada industria (sección 7).

## 10. Bitácora de cambios al acuerdo

| Fecha      | Equipo | Cambio                                   |
|------------|--------|------------------------------------------|
| 2026-09-08 | WORD   | Primera versión del plan (borrador).     |
| 2026-09-08 | WORD   | Se sube la maqueta de referencia (docx + xlsx); 9.1 resuelto. |

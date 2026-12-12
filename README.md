# Censos Económicos + MIP — INEGI

Genera, por industria, los 12 indicadores de los Censos Económicos (CE), el
Excel de resultados de la Matriz Insumo-Producto (6 hojas de datos —InsTot,
Origen, Demandas, Clientes, VAB, Validación—, 3 hojas de gráfica nativas
—Gproveedores, Gorigen, Gclientes— y una hoja auxiliar oculta) y el reporte
Word con las gráficas de cadenas de valor.

> **¿Solo quieres correrlo?** Empieza por `LEEME.txt` (guía rápida en texto
> plano) o por `documentos/Manual_de_Uso_y_Replicacion.docx` (referencia
> completa). Este README documenta las decisiones metodológicas y la auditoría.

## Cómo se usa

```
python3 -m pip install -r requirements.txt   # una sola vez
python3 ejecutar.py          # paso 1: cálculos + gráficas en el Excel MIP
python3 ejecutar_series.py   # paso 1b (opcional): series del INEGI por industria
python3 reporte_mip.py       # paso 2: reporte Word por industria
python3 exportar_csv.py      # aparte (opcional): CSV para la maqueta
```

Eso es todo. Los archivos de `datos/` se detectan solos, cada paso pregunta qué
generar y de qué industria (con puro Enter se toman las opciones recomendadas) y
todo queda en `resultados/`. El paso 2 no calcula nada: recolecta lo que ya está
en los Excel del paso 1 (y del 1b, si se corrió) y le da formato de reporte. El
paso 1b usa por omisión las copias de `datos/series/`; con `--actualizar` consulta
al INEGI por IQY, sin registro ni clave, y deja las copias nuevas en
`resultados/series_descargas/`.

## Estructura de la carpeta

| Qué | Para qué |
|---|---|
| `LEEME.txt` | Guía rápida en texto plano para quien abre la carpeta por primera vez (léelo primero) |
| `ejecutar.py` | Paso 1, el punto de entrada de los cálculos. Menú: 1) Indicadores CE, 2) MIP por industria, 3) Paquete CE + MIP |
| `ejecutar_series.py` | Paso 1b (nov 2026): series del INEGI por industria (hoy EMIM, INPC e INPP; PIB trimestral y SCNM en camino). Escribe `resultados/<Industria>/Series/Series_<industria>_Resultados.xlsx` y sus PNG, que el Word lee como tercer insumo. Contrato: `prompts/07_Series_INEGI.md` y PLAN_EQUIPO.md 5.7 |
| `reporte_mip.py` | Paso 2: arma el reporte Word por industria a partir de los Excel MIP del paso 1. Solo recolecta y da formato |
| `word/` (`lectores.py`, `formato.py`, `censos.py`, `clases.py`, `inicio.py`, `series.py`) | Módulos del paso 2 (22 oct 2026): lectores del Excel MIP y textos, estilo e imágenes del Word, capítulo de Censos, páginas por clase de cadenas de valor, páginas de delimitación, importancia de las clases y clasificadores. `reporte_mip.py` los importa; no se corren solos |
| `exportar_csv.py` | Opcional: CSV de las tablas del Word (`CSV/maqueta/`) y de las hojas de los Excel (`CSV/hojas_excel/`), con `origen_csv.txt`. Reutiliza los lectores del Word y no calcula nada. Contrato: `prompts/06_Exportacion_CSV.md` |
| `requirements.txt` | Las tres librerías necesarias (`openpyxl`, `python-docx`, `matplotlib`) |
| `datos/` | Excel de entrada: `VariablesCE*.xlsx`, `MIP18Completa.xlsx`, `Parametros*.xlsx`; y `datos/series/`, consultas IQY y copias CSV fechadas del paso 1b. Solo se leen |
| `resultados/` | Todo lo que genera el programa (una carpeta por industria + ZIP) |
| `resultados/registro.txt` | Bitácora: guarda lo impreso en cada corrida, con fecha y archivos usados |
| `motores/generar_indicadores_SELECTOR.py` | Motor de los 12 indicadores CE (biblioteca; la llama `ejecutar.py`) |
| `motores/mip_por_industria.py` | Motor de la MIP: por industria, un Excel con 6 hojas de datos, las 3 Chartsheets (`Gproveedores`, `Gorigen`, `Gclientes`) y la auxiliar oculta `DatosGorigen`; incluye el auto-chequeo que verifica las gráficas dentro del propio XLSX |
| `motores/lector_mip.py` | Lector validado de `MIP18Completa.xlsx` (`MIPMatrix`) y regla de comercio; detecta la estructura por contenido, nunca por posición fija |
| `prompts/01_Motor_MIP_por_Industria.md` | Contrato metodológico de la MIP (etapa 1; unifica el prompt de la responsable y el optimizado de la tutora); el motor se contrasta contra este archivo |
| `prompts/02_Graficas_Excel.md` | Gráficas del Excel MIP (etapa 2), hoja Comparativos y PNG para el Word |
| `prompts/03_Reporte_Word.md` | Especificación del reporte Word (etapa 3) según la maqueta de la responsable |
| `prompts/referencias/TextilConfPublicado.pdf` | Referencia visual: reporte publicado por INEGI |
| `prompts/04_Auditoria.md` | Prompt para auditar de forma independiente los resultados (contrato de auditoría); al ejecutarlo se genera `resultados/AUDITORIA.md`, que no viene en la entrega porque depende de la corrida |
| `documentos/Manual_de_Uso_y_Replicacion.docx` | Referencia completa de uso, metodología y replicación |

Ninguno de los motores se ejecuta por su cuenta: los puntos de entrada son
`ejecutar.py` y `ejecutar_series.py`.

## Qué se entrega

La entrega es la **carpeta completa** (o su ZIP), con `datos/` incluida, para
que quien la reciba solo tenga que instalar las tres librerías y correr
`python3 ejecutar.py` (y `python3 reporte_mip.py` si quiere el Word).
`python3 empaquetar.py` arma ese ZIP (`Programa-INEGI.zip`) con una lista blanca:
los cuatro programas de la raíz, `datos/`, `motores/`, `word/`, `prompts/` y
`documentos/`. En git no se versionan ni los Excel (`*.xlsx`) ni
`resultados/`: el repositorio guarda el código, la documentación, los prompts y
los dictámenes de auditoría.

## Auditoría bajo demanda

El proyecto trae un contrato de auditoría independiente en
`prompts/04_Auditoria.md`. Cualquier agente (Codex, otro LLM u operador
humano) puede ejecutarlo para regenerar `resultados/AUDITORIA.md` con dictamen,
hallazgos y firma SHA-256. Requiere que `resultados/` ya tenga Excel MIP
(corre `python3 ejecutar.py` primero). El contrato cubre también las gráficas
del Excel (sección 7.1: se auditan siguiendo la cadena real del XLSX, no de
vista) y el reporte Word del paso 2 (sección 7.2: toda cifra del Word tiene que
existir idéntica en el Excel).

**Auditar todas las industrias entregadas:**

> Ejecuta la auditoría descrita en `prompts/04_Auditoria.md` contra los
> Excel actuales de `resultados/`. Sobrescribe `resultados/AUDITORIA.md` con el
> dictamen firmado.

**Auditar una sola industria** (más rápido cuando sólo tocaste esa):

> Ejecuta la auditoría descrita en `prompts/04_Auditoria.md` únicamente
> para la industria **Cerveza** (archivo `MIP_cerveza_Resultados.xlsx`).
> Sobrescribe `resultados/AUDITORIA.md`.

El reporte se sobrescribe en cada corrida; la trazabilidad la da la firma
SHA-256 al final del archivo (del ZIP, de cada Excel y del
`prompts/01_Motor_MIP_por_Industria.md`). Ojo: las firmas de un dictamen valen
para los Excel de ESA corrida; si regeneras resultados, hay que re-auditar.

## Decisiones metodológicas (resueltas con la responsable del proyecto)

Los siguientes puntos surgieron al construir `Parametros_Industrias.xlsx`
(15 industrias, derivado de `Delimitacion Industrias 15 industrias_x.xlsx`).
Todos están **resueltos** e implementados y documentados en el propio código:

- **Clase 325411 — "Fabricación de materias primas para la industria
  farmacéutica"** — *resuelto*: la responsable del proyecto indicó que esa clase **pertenece a
  las dos industrias**. Se agregó a Química en `Parametros_Industrias.xlsx`
  (ya estaba en Farmacéutica), con lo que ambos esquemas de parámetros
  coincidieron: el histórico `Parametros_Clases_Lote.xlsx` (ya no incluido en
  la entrega) también la tenía en ambas. Química
  pasa de 14 a **15 unidades SCIAN** y Farmacéutica se queda en 2; el traslape
  es intencional, cada industria suma sus propias unidades.
- **Industria Tequila y Mezcal** — *resuelto*: las clases del Excel CE son
  312144 (tequila) y 312145 (mezcal), de SCIAN 2023, y `MIP18Completa.xlsx`
  sólo publica 312142 ("bebidas destiladas de agave"). Criterio de la responsable del proyecto:
  **se calculan los Censos Económicos y la MIP queda pendiente** hasta que
  exista la matriz con esos códigos. El programa lo implementa con la lista
  `CLASES_SIN_MIP` de `ejecutar.py`: genera los 12 indicadores CE, **no**
  fabrica una MIP con un código sustituto ni escribe un Excel MIP vacío,
  reporta `MIP PENDIENTE` en el resumen y nombra el paquete
  `PAQUETE_[Industria]_solo_CE.zip` para que el ZIP no anuncie algo que no
  contiene. Cuando el INEGI publique la MIP con SCIAN 2023 basta con quitar
  esos dos códigos de `CLASES_SIN_MIP` (o aprobar la equivalencia en
  `EQUIVALENCIAS_MIP`) y la MIP se genera sin tocar nada más.
- **Autotransporte de carga — Rama 4842** — *resuelto*: la responsable del proyecto indicó tomar
  **solo la rama que sí existe** en la MIP. La Rama 4841 (carga general) existe
  como columna en `MIP18Completa.xlsx`; la Rama 4842 (carga especializado) no
  se publica por separado, y se eliminó del Parametros. Está verificado en los
  datos que Subsector 484, Rama 4841 y Clase 484111 son la misma columna
  (insumos 378,485.995; VAB 855,057.105; P.1 1,246,249.597) y que, como en
  SCIAN 484 = 4841 + 4842, lo reportado bajo 4841 ya incluye a 4842.
- **Hoja `1Juguete` de la base de 6 industrias** — *resuelto*: dos encabezados
  venían con otra redacción (columna 41 "los proveedores (incluye contado
  comercial)" y columna 51 "otro (especifique)" en vez de "Otra fuente"). Se
  confirmó que son las mismas variables y la equivalencia quedó **declarada de
  forma explícita** en `EQUIVALENCIAS_ENCABEZADOS`, en
  `motores/generar_indicadores_SELECTOR.py`. La validación no se relajó en
  general: cualquier otra diferencia de encabezado sigue deteniendo la corrida,
  y cada vez que se aplica una equivalencia el programa lo avisa y queda en
  `resultados/registro.txt`. Con esto la base de 6 industrias se procesa
  completa.

**Ya no hay pendientes de revisión con la responsable del proyecto.**

## Varias bases en datos/

Puede haber varios `VariablesCE*.xlsx` y varios `Parametros*.xlsx` a la vez,
cada uno con sus propias industrias. Para agregar una base nueva basta con
copiar el Excel a `datos/`, pero cada tipo se trata distinto:

- **`VariablesCE*.xlsx`: se procesan unificados** (pedido de la responsable del proyecto, ago
  2026). Ya no se pregunta qué archivo usar: el menú de industrias muestra la
  unión de las hojas de todas las bases. Si la misma hoja apareciera en dos
  bases, el programa se detiene y pide dejar solo la vigente; y si dos pestañas
  de bases distintas dicen ser la misma industria, no las integra y avisa, para
  no contar dos veces el mismo dato.
- **`Parametros*.xlsx`: sí se pregunta** cuál usar cuando hay varios, porque
  cada uno define un conjunto distinto de industrias MIP.

Toda hoja de una base `VariablesCE*.xlsx` es una industria. Los desgloses por
estado (`XxxEdos`), que no lo eran, se quitaron de las bases a pedido de la
responsable del proyecto (ago 2026): el programa ya no tiene que reconocerlos
ni evitarlos. Por
eso, una hoja sin la fila de encabezados ya no es rutina: queda fuera del menú
y el programa lo avisa marcado, porque probablemente sea una industria a la que
le cambiaron el formato. Las bases originales, con sus hojas por estado, están
en `respaldo_bases_originales/` (esa carpeta no viaja en el ZIP entregable).

## Requisitos

Python 3.8+ y tres librerías (`openpyxl`, `python-docx`, `matplotlib`):

```
python3 -m pip install -r requirements.txt
```

En Windows, la carpeta del programa va en una ruta corta, por ejemplo
`C:\INEGI\programa-mip`: Windows rechaza rutas de más de 260 caracteres y
los archivos de `resultados/` llevan nombres largos.

## Opciones avanzadas

Al inicio de `ejecutar.py` hay tres constantes que rara vez se tocan:

- `NIVEL_MIP`: `"AUTO"` (recomendado) usa el nivel SCIAN más desagregado
  disponible; también admite `"Clase"`, `"Rama"` o `"Subsector"`.
- `EQUIVALENCIAS_MIP`: equivalencias entre códigos SCIAN 2023 y los de la MIP
  2018. Hoy está **vacío**: el caso tequila/mezcal se maneja con
  `CLASES_SIN_MIP` (ver Decisiones).
- `CLASES_SIN_MIP`: clases SCIAN 2023 sin columna propia en la MIP 2018; de
  esas industrias se entregan los indicadores CE y la MIP queda pendiente.

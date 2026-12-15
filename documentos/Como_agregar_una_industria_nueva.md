# Cómo agregar una industria nueva

Guía corta para quien llega al proyecto. Explica qué hay que dar de alta para que el programa
produzca el Excel y el Word de una industria nueva, qué sale solo y qué tiene que dar la tutora.
(15 de diciembre de 2026.)

## La idea en una frase

El programa ya sabe escribir el documento; lo único que necesita de cada industria es **qué
actividades la forman** y **los textos que solo valen para ella**. Todo lo demás lo saca de las
bases del INEGI.

## 1. Lo que se da de alta (tres lugares)

### a) El catálogo de industrias: `motores/catalogo_industrias.py`

Es la ficha de la industria. Se agrega un bloque con:

- **La clave**: un nombre corto, sin acentos ni espacios (por ejemplo, `calzado`).
- **El nombre editorial**: cómo se le llama en el texto, con su artículo y en minúsculas, por
  ejemplo «la industria del calzado» o «los servicios de lavandería y tintorería». Con este nombre
  se arman el título («Conociendo la Industria del calzado») y todas las oraciones.
- **Los códigos SCIAN** de las actividades que la forman. Si la industria tiene un código que la
  representa completa (por ejemplo, la rama 3162 para el calzado), ese es el «rector» y las clases
  que la componen son su «desglose». Si no tiene uno (como la química), se ponen solo las clases.
  Si la maqueta de la tutora nombra al rector distinto de la MIP, ese nombre va en el campo
  `nombre` del rector (como en el cemento); las cifras no cambian.
- **El índice de precios al consumidor** que la representa (campo `inpc`), o la indicación de
  que el consumidor no compra lo que la industria produce (como el cemento).
- **Su renglón en la Planeación de la tutora** (campo `planeacion`).

Basta copiar el bloque de una industria parecida y cambiar los datos.

### b) Los parámetros de la matriz: `datos/Parametros_Industrias.xlsx`

Es una hoja de Excel con un renglón por actividad: el código SCIAN, su nombre completo y el nombre
corto de la industria a la que pertenece. Con ella el programa sabe qué renglones de la Matriz de
Insumo-Producto tiene que leer. Se agregan los renglones de la industria nueva con el mismo nombre
corto.

Si la industria también tiene datos de los Censos Económicos, necesita además su pestaña en la
base de variables de los Censos (la arma `generar_base_limpia.py` y la revisa
`revisar_variables_ce.py`).

### c) Los textos propios: `word/textos_industria.py`

Aquí van **solo** los textos que la tutora escribe para cada industria, copiados tal cual de su
maqueta:

- `introduccion`: el primer párrafo de la Introducción («La industria del calzado abarca…»).
- `acordada_entre`: con quién se acordó la delimitación («el INEGI y la Cámara Nacional de la
  Industria del calzado (CANAICAL)»).
- Las frases de cadenas de valor que solo valen para esa industria (`producto`,
  `destino_intermedia`, `consumo_hogares`, `clientes_intermedia`).

Nadie redacta estos textos: ni una persona del equipo ni una inteligencia artificial. Si la
tutora no los ha dado, la industria se queda sin su entrada y el programa sigue funcionando (ver
el punto 3).

## 2. Lo que sale solo

Con el catálogo y los parámetros, el programa arma sin ayuda:

- El título, los dos párrafos fijos de la Introducción y las tarjetas con el PIB, la
  participación en las manufacturas y los precios (con las cifras más recientes del INEGI).
- La Delimitación: la lista de actividades y la oración que corresponde a la industria. El
  programa elige la oración de la maqueta según cómo está formada la industria: si tiene un
  código rector, si no lo tiene o si es una sola actividad. Nunca se escribe una condición con el
  nombre de una industria; se decide por esos rasgos.
- La importancia de cada clase, las páginas de producción, estados, cadenas de valor,
  características de las unidades económicas, personal, remuneraciones y precios.
- Lo que depende de qué produce la industria. Por ejemplo, si no produce mercancías (como la
  construcción o los servicios), el documento no habla de exportaciones e importaciones.

## 3. Lo que tiene que dar la tutora

| Qué | Dónde se anota | Si todavía no lo da |
|---|---|---|
| Primer párrafo de la Introducción | `word/textos_industria.py`, `introduccion` | Sale la lista de las clases de la industria, que es texto completo como en las maquetas. Si la industria es una sola actividad (como la cerveza), no lleva este párrafo |
| Organismo con el que se acordó la delimitación | `word/textos_industria.py`, `acordada_entre` | Sale un [PENDIENTE]: «organismo: lo da la tutora (lista por escrito)» |
| Frases de cadenas de valor propias de la industria | `word/textos_industria.py` | La oración se omite y la consola lo avisa |
| Índice de precios al consumidor que la representa | `motores/catalogo_industrias.py`, `inpc` | La tarjeta de precios lleva [PENDIENTE] |

Un [PENDIENTE] es un aviso resaltado en amarillo dentro del Word: dice qué falta y por qué. **No
es un error**: el documento se genera completo y el hueco queda a la vista para llenarlo cuando
llegue el dato. Las preguntas a la tutora se anotan en `documentos/Preguntas_tutora_2026-11-24.md`.

## 4. Cómo comprobar que quedó

1. Correr `python3 ejecutar.py` y elegir la industria nueva (o Enter para todas).
2. Si la industria tiene series del INEGI, correr `python3 ejecutar_series.py`.
3. Correr `python3 reporte_mip.py` y abrir el Word que deja en `resultados/Reportes_Word/`.
4. Revisar el resumen de la consola: lo que salga con ⚠ dice qué falta y dónde se da de alta.
5. Anotar el alta en la bitácora de `PLAN_EQUIPO.md`.

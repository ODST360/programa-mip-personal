# Arquitectura de la interfaz con botones (propuesta para enero de 2027)

Escrito el 17 dic 2026 para quien la programe (Alejandro o la persona nueva). Acompaña a las
capturas de esta carpeta. Es una propuesta: antes de programar, la tutora y Alejandro deciden si
se hace y con qué opción (acta técnica, `documentos/Traspaso_Word_2026-12.md`, sección 8).

## 1. Qué es y qué no es

Una ventana para correr el programa sin la consola: elegir industrias, correr los pasos, ver el
avance, los errores y los [PENDIENTE], y abrir los resultados. **Es solo un lanzador:** llama a
los mismos programas de siempre (`ejecutar.py`, `ejecutar_series.py`, `motores/estados_ce.py`,
`reporte_mip.py`, `exportar_csv.py`) y no calcula, no corrige ni escribe ninguna cifra. Si una
pantalla necesita un dato que no está en los resultados, se pide a la etapa que lo produce, igual
que con el Word.

## 2. Decisión técnica

| Punto | Propuesta | Por qué |
|---|---|---|
| Biblioteca | `tkinter` (viene con Python) | sin dependencias nuevas (regla de `requirements.txt`); funciona en Windows y Mac |
| Archivo | `interfaz.py` en la raíz, más `Programa_MIP_ventana.bat` / `.command` para el doble clic | igual que el menú de doble clic del #181 |
| Python | 3.8 o superior, como el resto del programa | regla del CLAUDE.md |
| Lógica compartida | importar de `menu.py` la lista `PASOS` (títulos, programa, «Córrelo», «Sáltalo»), `ultima_fecha`, `leer_pendientes` y `abrir_carpeta` | una sola fuente para el menú y la ventana; si cambia un texto de ayuda, cambia en los dos (`menu.py` llega con el #181) |

Antes de empezar: comprobar en la computadora de la tutora que `python -c "import tkinter"` no da
error. El instalador de python.org trae tkinter; algunos Python instalados de otra forma, no.

## 3. Piezas

```
interfaz.py
├── Ventana (tkinter)          solo dibuja y reacciona a clics; ninguna regla aquí
│   ├── lista de industrias    casillas + estado por industria (en cola, corriendo, completo, pendientes, error)
│   ├── tarjetas de pasos      título, «Córrelo», «Sáltalo», botón incluir/saltar, estado
│   ├── barra de avance        paso e industria actual, tareas hechas / total
│   ├── detalle                [PENDIENTE] o error de la industria elegida; Abrir Word / Abrir Excel
│   └── bitácora               lo que imprime cada programa, renglón por renglón
├── Corredor (hilo aparte)     arma el comando, lanza el programa, lee su salida, avisa al terminar
└── Estado (sin tkinter)       qué industrias, qué pasos, qué terminó y con qué código; se puede probar con unittest
```

La ventana nunca espera a un programa: el corredor trabaja en un hilo y le pasa los renglones por
una cola (`queue.Queue`); la ventana la revisa cada 100 ms con `after()`. Si no, la ventana se
congela mientras corre el paso 1.

## 4. Cómo se llama a cada programa

Cada paso se corre como hoy, en un proceso aparte:

```python
subprocess.Popen([sys.executable, programa, *argumentos], cwd=RAIZ,
                 stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                 env={**os.environ, "NO_COLOR": "1", "PYTHONIOENCODING": "utf-8", "PYTHONUNBUFFERED": "1"})
```

- `stdin=DEVNULL`: los menús de los programas usan `consola.pregunta`, que sin entrada toma la
  opción por omisión (la recomendada). Así nadie se queda esperando un Enter.
- `NO_COLOR`: sin códigos de color en la bitácora; los símbolos ✔ ⚠ ✖ sí llegan.
- `PYTHONIOENCODING`: acentos bien en Windows.
- Cancelar = `proceso.terminate()`; lo ya escrito se queda.
- Código de salida 0 = el paso terminó; otro = error. El texto del error es el que imprime el
  programa (la ventana muestra sus últimos renglones con ✖).

**Qué acepta hoy cada programa sin preguntar (17 dic 2026) y qué falta:**

| Programa | Sin entrada toma | Para elegir industrias | Falta |
|---|---|---|---|
| `ejecutar.py` | modo 3 (paquete completo) y TODAS | no tiene argumentos | `--industrias` (EQUIPO EXCEL) |
| `ejecutar_series.py` | TODAS; `--actualizar` consulta al INEGI | no tiene | `--industrias` (EQUIPO EXCEL) |
| `motores/estados_ce.py` | las industrias con resultados | `industrias` (claves del catálogo), `--datos` | nada |
| `reporte_mip.py` | TODAS | ruta de un Excel MIP (una por llamada), `--outdir` | ojo: si no encuentra el paso 1 pregunta «¿Corro el PASO 1 ahora?» y sin entrada responde **S**; la ventana debe correr el paso 1 antes o agregar `--sin-paso1` |
| `exportar_csv.py` | TODAS | `rutas`, `--outdir` | nada |

Mientras no existan los `--industrias`, la primera versión puede correr TODAS en los pasos 1 y 1b
y filtrar solo en estados, Word y CSV. Agregar los argumentos es un cambio chico en cada programa,
pero lo hace el dueño de cada uno.

## 5. De dónde sale lo que muestra

| En pantalla | De dónde | Regla |
|---|---|---|
| Fecha de cada paso | fecha de los archivos en `resultados/` (`menu.ultima_fecha`) | sin abrirlos |
| Paso sugerido | comparar esas fechas (Word más viejo que un Excel → sugerir el paso 2) | igual que `menu.py` |
| [PENDIENTE] por industria | contar los marcadores en el Word (`menu.leer_pendientes`) | solo lee |
| Error por industria | código de salida y renglones ✖ de la salida | el texto es el del programa |
| Insumos | nombres de archivo en `datos/` y fecha de la copia de series | sin abrirlos |

Mejora para después: que cada programa escriba al final un resumen en JSON (industria, estado,
avisos) en `resultados/`; la ventana lo leería en lugar de interpretar la salida. Es un contrato
nuevo entre equipos: se anota en el plan antes de hacerlo.

## 6. Pantallas

Las cuatro capturas de esta carpeta: inicio, confirmación antes de reemplazar Word, corrida en
curso y resultado con error. Reglas de uso que ya trae la maqueta:

- No deja correr sin industrias marcadas ni con todos los pasos saltados.
- Mientras corre no se cambia la selección; el botón principal pasa a «Cancelar corrida».
- Antes de reemplazar Word que ya existen, pregunta.
- «Correr todo» se detiene si un paso falla, para no armar el Word con datos a medias; la
  industria con error se salta en los pasos siguientes y las demás siguen.
- «Reintentar solo este paso» vuelve a correr ese paso y los siguientes para esa industria.

## 7. Pruebas

- La parte «Estado» y la que arma los comandos no importan tkinter: se prueban con unittest
  (qué comando sale para cada combinación de industrias y pasos; qué pasa con un código de error).
- La ventana se prueba a mano en Windows y Mac: correr Calzado completo, cancelar a la mitad,
  provocar un error (quitar un IQY en una copia) y reintentar.

## 8. Plan por etapas

1. **Prototipo (1 o 2 días):** ventana con la lista de industrias, un botón que corre solo el paso
   2 y la bitácora. Probarlo en la computadora de la tutora.
2. Los cinco pasos, la barra de avance y cancelar.
3. Estados por industria, [PENDIENTE] y errores; abrir Word y Excel.
4. `--industrias` en los pasos 1 y 1b (EQUIPO EXCEL) y la confirmación antes de reemplazar.
5. Agregar `interfaz.py` y sus archivos de doble clic a `ARCHIVOS_RAIZ` de `empaquetar.py` y al
   `LEEME.txt`.

## 9. Riesgos

| Riesgo | Cómo se evita |
|---|---|
| El Python de la tutora no trae tkinter | comprobarlo antes del prototipo; si no, reinstalar desde python.org |
| La ventana se congela | el corredor en un hilo y la cola con `after()` |
| Acentos raros en Windows | `PYTHONIOENCODING=utf-8` y rutas con `pathlib` |
| Dos corridas a la vez sobre `resultados/` | deshabilitar «Correr» mientras hay un proceso vivo |
| La ventana empieza a decidir cosas | toda regla de cálculo se queda en los programas; la ventana solo muestra |

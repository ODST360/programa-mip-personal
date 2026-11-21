# Tarea para Alejandro (EQUIPO EXCEL): generador de la base limpia de la industria gráfica

Fecha: 12 de noviembre de 2026. Origen: acuerdo Lázaro–Alejandro del 12 nov (PLAN_EQUIPO.md,
sección 6.4, y pendiente 9.52 incisos l, m y n). Este archivo es un resumen para trabajar; el
contrato vigente es la sección 6.4 del plan. Cuando la tarea esté hecha, se borra este archivo y
se marca el 9.52 (l).

## Qué se acordó

Quien **arma** la base y quien la **revisa** son personas y programas distintos:

- **Tú armas:** un programa tuyo genera la base limpia de variables requeridas a partir de tu
  libro `IndustriaGrafica_3231_etapa2_final.xlsx` (hoja `Plantilla_3231`). Es lo que hiciste a
  mano con `VariablesCE_3231_motor_sin_texto.xlsx`, pero automatizado y con las reglas de abajo.
- **Lázaro revisa:** `armar_variables_ce.py` se convierte en `revisar_variables_ce.py`. Lee tu
  base limpia y tu libro con texto, clasifica cada celda y da un veredicto ("aprobada" o "no
  usar"). No modifica nada.

Flujo:

```
tu libro con texto ──► tu generador ──► base limpia ──► revisor (Lázaro) ──► "aprobada"
                                                                              │
                     una persona la copia a datos/  ◄──────────────────────────┘
                                   │
                                   ▼
                           python3 ejecutar.py  ──►  12 Excel de Censos
```

Ningún programa escribe en `datos/` (regla de `CLAUDE.md`).

## Reglas de la base limpia

| # | Regla | Por qué |
|---|---|---|
| a | **Una sola hoja**, con las filas 1 a 3 de encabezados iguales a la hoja de Calzado de `VariablesCE Requeridas_02NOV25.xlsx` (con sus celdas combinadas de la fila 2), y la pestaña con la clave de la industria en el catálogo (p. ej. `Grafica`) | El motor toma cada hoja como una industria y valida los encabezados por columna (`validar_estructura`) |
| b | **Solo números** en las columnas de variables (D a AY). Ningún texto | Con texto el motor se detiene (`TypeError`, tu prueba `VariablesCE_3231_motor.xlsx`) |
| c | **Sin** las columnas de control (BA a BE). El renglón "0 a 10" va solo con las columnas que se publican únicamente así, más D (cambio del 17 nov 2026, ver bitácora de PLAN_EQUIPO.md) | Las columnas de control no son variables; el motor ya acepta el estrato "0 a 10" |
| d | Si un estrato de una unidad **no tiene ninguna cifra**, su renglón **no se escribe** | Si se deja vacío, el motor lo publica como 0.0 %. Fue lo que pasó con la clase 323120 (11 a 50, 51 a 250 y 251 y más, "No disponible") en tu prueba `..._sin_texto` |
| e | **Valores**, no fórmulas que apunten a otras hojas | Al quedar en un archivo aparte, las referencias a `Valores_*` se rompen |
| f | Los **ceros reales** van como **0 numérico** (p. ej. informalidad en 11 o más; tamaño sin unidades) | Un cero real no es lo mismo que un dato que falta |
| g | **Nombre de archivo fijo**, por acordar entre los dos (propuesta: `VariablesCE_<Industria>_<AAAA-MM-DD>.xlsx`) | Para que el revisor y el paso 1 lo encuentren sin preguntar |

Y además: **sigue entregando tu libro con texto** ("Solo en 0 a 10", "Solo a nivel rama", "No
disponible"). Es la fuente de la base y el que le dice al revisor por qué falta cada dato.

## Qué va a revisar el revisor

Compara cada celda de tu base con la misma celda de `Plantilla_3231` (tienen el mismo acomodo):

| En tu base | En la plantilla | Clasificación |
|---|---|---|
| número | el mismo número | cifra correcta |
| 0 | 0 | cero real |
| vacío | "No disponible" | confidencial |
| vacío | "Solo a nivel rama" o "Solo en 0 a 10" | el INEGI no lo genera así |
| vacío | vacío | **vacío sin explicación: aviso**, revisión humana |
| estrato con 0 unidades | — | sin unidades (no aplica) |
| número distinto, texto, renglón todo vacío, estructura que el motor no acepta | — | **error: la base no se usa** |

Prueba que conviene que pase tu generador: con tu libro actual, la base debe dar **las mismas
cifras** que hoy arma `armar_variables_ce.py` (354 cifras; resultado en
`resultados/Variables_CE_armadas/VariablesCE_Grafica_2026-11-12.xlsx` y su libro `_origen`), sin
los tres renglones vacíos de la 323120.

## Lo que sigue pendiente en tu motor (no es parte de esta tarea, pero está ligado)

1. **Cero falso (9.52 f).** `read_blocks_ws` lee cada celda con `valor or 0`: una celda sin dato
   se vuelve 0 y se publica 0.0 %. Pasa en los Excel 02, 03, 04, 05 y 12 de la industria gráfica
   (las micro de la rama y las tres clases completas en los temas que solo existen para la rama;
   el 05 completo). Propuesta (sección 6.4 del plan): que cada renglón guarde qué variables
   vinieron vacías y que un porcentaje que dependa de alguna quede en blanco (y "sin dato" en la
   hoja de cálculo en lugar de la fórmula). Probar con las 13 industrias comparando celda por
   celda: solo deben cambiar las celdas que venían vacías. Decidido por los dos: se repara.
2. **Informalidad "Hasta 5" (9.52 j), solo si la tutora lo aprueba.** Como toda unidad informal
   tiene hasta 5 personas, el total de informales del tabulado 31 es el de "hasta 5":
   7 627 / 17 154 = 44.5 % en la rama. Se aplicaría como regla por rasgo y documentada como cifra
   derivada.
3. **Catálogo.** Dar de alta la industria con la clave `Grafica` (9.52 g) y el alias de Juguete:
   `"juguete": "juguetes"` en `ALIASES` (9.53).
4. **Revisión del #108** (oraciones por clase y repaso de textos de la VF).

## Preguntas abiertas con la tutora que afectan esto

- (9.52 i) ¿Acepta los temas que solo existen para la rama, con las micro juntas en "0 a 10"?
- (9.52 j) ¿Informalidad como "Hasta 5" desde el total?
- (9.52 k) ¿Distinguir el tipo de blanco en los Excel (marcas como "n.d." / "n.p.") o basta el
  blanco con una nota?

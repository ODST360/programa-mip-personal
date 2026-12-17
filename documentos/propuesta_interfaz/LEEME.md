# Propuesta de interfaz con botones (para enero de 2027)

Maqueta visual de cómo se vería una ventana para correr el programa sin la consola. **No es
programa:** es una propuesta para que la tutora y Alejandro decidan. Lo que sí existe hoy es el
menú de doble clic (`menu.py` y `Programa_MIP`, PR #181). Las industrias, pendientes y el error
que se ven son **de ejemplo**, no de una corrida.

| Captura | Qué muestra |
|---|---|
| `1_pantalla_inicial.png` | Industrias a la izquierda; los pasos 1, 1b, 1c, 2 y 3 con «Córrelo» y «Sáltalo» y un botón para saltar cada uno; insumos que se usan |
| `2_confirmacion_antes_de_reemplazar.png` | Aviso antes de reemplazar los Word que ya existen |
| `3_corrida_en_curso.png` | Barra de avance, estado de cada paso, botón «Cancelar corrida» y bitácora |
| `4_resultado_con_error.png` | Resultado por industria (completo, con pendientes o con error), qué falló, qué hacer y «Reintentar solo este paso» |

Cómo se programaría, pieza por pieza: `Arquitectura_interfaz.md`, en esta carpeta. Las opciones (ventana con tkinter, aplicación web local o instalable):
`documentos/Traspaso_Word_2026-12.md`, sección 8. Cualquiera de ellas solo llamaría a los
programas de siempre y no calcularía nada.

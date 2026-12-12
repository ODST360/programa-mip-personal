# Revisión del programa de la tutora (Motor_MIP_3_Etapas_v3.8)

Fecha: 1 de octubre de 2026. Revisó: EQUIPO WORD (Lázaro), con lectura completa del
código y cotejo numérico; no se modificó nada del programa de la tutora ni del nuestro.
La tutora pidió comparar ambos programas para perfeccionar el nuestro.

Programa revisado: carpeta `Motor_MIP_3_Etapas_v3.8/` (Python, ~6 500 líneas): tres etapas
MIP (cálculo, gráficas Excel, Word), dos de Censos, orquestador `main.py`, catálogo de 17
industrias. Se leyó todo el código y la documentación, se cotejaron sus Excel contra los
nuestros en las 6 industrias comunes, se leyeron sus Word y se ejecutó completo en una copia
temporal en Mac.

## 1. Para decidir mañana (Lázaro y Alejandro)

1. **Código rector.** La tutora lee la rama 3162 (Calzado) o 3273 (Cemento) directo de la
   MIP y trata las clases como desglose; nosotros sumamos las clases. Los totales coinciden,
   pero sus Top 10 de proveedores y clientes salen al nivel de la rama. ¿Adoptamos el rector
   cuando exista? Cambia `Parametros_Industrias.xlsx` (añadir el código rector y un campo de
   tipo/rol) y la etapa 1. Afecta a 9 industrias. Lo lleva Alejandro; la responsable debe
   aprobarlo porque cambia las tablas.
2. **Origen: Top 10 + fila Resto con nacional/importada** (tutora) o Top 15 sin Resto
   (nosotros). Propuesta: adoptar Top 10 + Resto; resuelve el pendiente 9.5 y coincide con la
   maqueta. Alejandro en la etapa 1; yo ajusto el Word.
3. **Páginas por unidad SCIAN.** La tutora pone el agregado y luego una página por rama o
   clase en proveedores, origen y clientes. ¿Lo queremos (P-3/P-7)? Si sí: yo en el Word, con
   la fila "Rol" o el título del bloque; preguntar a la responsable.
4. **Nombres editoriales** ("la industria de la cerveza"): tabla fija por industria como la
   tutora, o seguir adaptativo. Si tabla: ¿la escribe la etapa 1 en Validacion (Alejandro) o
   el Word (yo)? Pendiente 9.8/P-8.
5. **Oraciones comparativas de Censos (C-9).** La tutora las genera con "patrones" automáticos
   (creciente, rezagado, mixto…), pero salen frases vacías o engañosas y con un error de
   redacción. Propuesta: tomar la idea (campo por oración escrito por la etapa 1) con reglas y
   umbrales acordados con la responsable. Alejandro escribe el campo; yo lo leo.
6. **Demanda final con FBKF relevante** (Automotriz: 21.8 % en 3361). La tutora usa una regla
   binaria (FBKF > 50 % → FBKF y gobierno; si no, consumo y exportaciones) que descarta ese
   destino. No adoptarla tal cual; ¿qué mostramos nosotros en esas industrias? Llevarlo a la
   responsable.
7. **Rótulo "Consumo Privado"** (CP + CG): corregirlo a "Consumo privado y de gobierno" en
   Excel y Word (9.22 e). Alejandro y yo.
8. **Tequila y Mezcal:** adoptar la clase 312142 (SCIAN 2018) como la tutora. Alejandro.
9. **Censos, un solo Excel por industria con hoja de validación** y celda vacía en vez de
   `#DIV/0!` (ya pedido en 9.25 d). ¿Lo hace Alejandro en esta ronda?
10. **Qué le ofrecemos a la tutora:** nuestra hoja Comparativos calculada desde la MIP (la
    suya usa constantes a mano), nuestro lector de la MIP con caché, y la regla "cifra faltante
    = celda vacía, nunca 0". Y qué defectos de los de la sección 5 le decimos y cómo.

## 2. Resultado principal: las cifras son las mismas

- MIP: en las 6 industrias, cada unidad SCIAN da los mismos porcentajes en InsTot, Origen,
  Clientes, VAB y Demandas (bloques A a D). Donde ella usa el rector y nosotros la suma de
  clases, el total coincide (Calzado: insumos 64.4 % en ambos).
- Censos: idénticos en todo lo que ambos calculamos (Cerveza, Calzado y Automotriz
  comprobados: tamaño, sexo, informalidad 37.2 / 87.1 / 50.5 %, tecnología, internet,
  financiamiento, fuentes).
- Misma MIP18Completa (mismo contenido, distinto archivo). Su `VariablesCE` tiene ediciones
  manuales en Cemento (espacios) y Chocolate (renombró "Suma de las dos clases" y borró una
  fila suelta que nosotros sí tenemos).
- Corre en Mac sin cambios: 44 s para 8 industrias (MIP + Word), sin errores.

La metodología central (ajuste de comercio, denominadores, redondeo, Resto) es la misma y
queda validada dos veces. Las diferencias son de alcance, diseño y disciplina.

## 3. Ventajas de su programa (lo que vale la pena adoptar)

1. Catálogo de 17 industrias con tipo ("suma" / "individual") y rol por código (rector,
   desglose, componente, agregado), escrito en Validacion; el Word no adivina nada.
2. Páginas por unidad SCIAN después del agregado, con título "la rama 3361 Fabricación de…".
3. Fila "Resto" en Origen con su composición nacional/importada.
4. Chartsheets de pastel en el Excel (nuestro P-4), con omisión controlada.
5. Nombres editoriales por tabla ("la industria automotriz").
6. Tequila y Mezcal resuelto con 312142.
7. Hoja Clasificacion_DF: expone la decisión de qué componentes mostrar, con absolutos y
   marca "RANGO INTERMEDIO" (buena la transparencia, mala la regla; ver 5.2).
8. Censos en un solo Excel por industria con hoja Validacion_CE; distingue "sin dato" de cero.
9. Capítulo de Censos ya armado en el Word, con comparativo por sexo y una regla automática
   para las oraciones comparativas (punto de partida para C-9).
10. Verifica el Excel y el Word después de guardarlos; trae 8 pruebas automáticas (de humo).

## 4. Ventajas del nuestro (lo que no hay que perder)

1. El Word no calcula nada. El suyo suma los cuatro primeros proveedores, aplica umbrales,
   elige la terna, ordena, calcula complementos y rellena con 0.0 lo que falta.
2. Nunca una cifra inventada: celda vacía o n.d. donde ella escribe 0.0 (proveedor sin
   desglose, demanda final cero en Cemento 327320).
3. Comparativos calculados desde la MIP. Los suyos son constantes a mano, sin programa que
   las reproduzca; su `referentes_mip_2018.json` nadie lo lee y contradice al código
   (Comercios VAB 26.8 en el JSON, 21.6 en el código, que es lo que nosotros obtenemos). Y
   solo compara en industrias de una unidad: Automotriz o Calzado no se comparan con la
   economía.
4. Datos faltantes visibles: [PENDIENTE] y consola; ella omite la sección en silencio.
5. Validación que valida: nuestro `verificar_excel` reabre y comprueba cierres, chartsheets y
   rangos. Sus cierres "ERROR" solo se escriben en la hoja; Cemento se entrega "OK" con dos
   errores dentro.
6. Tolerancia: si una clase no existe en la MIP (4842 absorbida en 4841), ella tumba la
   industria completa; nosotros la omitimos con aviso y explicamos la absorción.
7. Censos con validación de encabezados; ella lee 48 columnas por posición fija sin comprobar.
8. Un solo flujo para quien no programa (`ejecutar.py` + `reporte_mip.py`, Mac y Windows). Su
   `main.py` no incluye Censos: hay que correr dos programas más por industria y repetir la
   etapa 3; su `.bat` es solo Windows; su menú truena con una opción inválida.
9. Paginación robusta, Arial coherente (sus gráficas salen en la fuente por omisión de
   matplotlib) y mapa que cierra en 100 por bloque con porcentajes, Resto y Total (el suyo no
   lleva porcentajes ni Resto).
10. Trazabilidad escrita y paquete limpio. El suyo trae 4 respaldos `.bak`, 4 parches ya
    aplicados, 83 logs, 17 MB de resultados, un diagnóstico que reporta un problema falso,
    prompts duplicados y git con 37 archivos sin versionar.

## 5. Defectos de su programa (con evidencia, para decírselos)

1. Parte 1 de Demandas escribe DF = 0 y la fila "% sobre DF" da #DIV/0! (clave inexistente en
   su diccionario; `SALIDA/MIP_Cerveza_Resultados.xlsx`, Demandas!D7 = 0). Su verificación no
   lo detecta.
2. El bloque F descarta destinos reales: Automotriz 3361 pierde 21.8 % de FBKF y el agregado
   12.8 % y queda "Concluyente"; Gráfica pierde 24 % de consumo de gobierno sin marcarlo (la
   zona de revisión solo mira la FBKF). La base que clasifica incluye la variación de
   existencias, contra su propia regla 1. El bloque E recalcula bases y sube la demanda
   intermedia aparente.
3. Ceros inventados y errores silenciosos (4.2 y 4.5). Sus Excel entregados no traen la fila
   "Rol" que su código v3.8 escribe: las salidas no se regeneraron con el código vigente.
4. Word contra indicaciones de la responsable: la terna "100 % nacionales" incluye
   "Suministro de personal permanente" (Cerveza) y "Servicios de empleo" (Calzado). La sección
   2 no dice cuántas actividades son; la 5 no escribe insumos/VAB; la 6 no nombra clientes; la
   8 los lista sin porcentaje; la 4 y la 5 no dicen "mayor/menor que".
5. Censos: "destaca el estrato de de 11 a 50"; "Buscadores (92.7)" sin %; la sección de ingresos
   por internet repite la lectura equivocada del indicador 08; referentes de sexo sin fuente;
   pastel 50/50 inventado si la suma es cero; la fila "Suma de" de su propio Chocolate editado
   no se detecta y lo cubre un respaldo con aviso engañoso.
6. Patrones narrativos débiles: "destaca … con 14.1 %" cuando el siguiente tiene 13.8;
   "rezagado" casi siempre verdadero y vacío; "creciente" aunque el último estrato baje;
   umbrales (0.5 y 8 puntos) sin justificación.
7. Etapa 2 copia el Excel a xlsxwriter: fórmulas con caché 0, estilos y hojas no listadas se
   pierden; la verificación solo comprueba nombres de chartsheet.
8. Documentación contradictoria: Top 15 en Origen (doc) vs 10 (código); YA0 "excluido" pero
   nunca leído; "CP y CG nunca se suman" pero A–D los suman; mensaje "ZIP final" de un archivo
   que no se genera; `DIAGNOSTICO.py` reporta un problema falso.
9. Pruebas: las 8 pasan pero ninguna verifica una cifra real; `pytest` no estaba instalado. Su
   `Parametros` cubre 8 de 17 industrias y sus códigos se ignoran: manda el catálogo.

## 6. Diferencias metodológicas, en una tabla

| Tema | Tutora | Nosotros | Recomendación |
|---|---|---|---|
| Industria con código propio | Lee el rector; clases como desglose | Suma de clases | Adoptar el rector cuando exista (decisión 1) |
| Origen | Top 10 + Resto nac/imp | Top 15 sin Resto | Adoptar (decisión 2) |
| Comercio restado | Códigos por nivel | Prefijo 43/46 | Mantener el nuestro (igual hoy, más completo si INEGI desagrega) |
| "Consumo" en Demandas | CP + CG; separados solo en F | CP + CG como "Consumo Privado" | Corregir rótulo (decisión 7) |
| Componentes de demanda final | Regla binaria por umbral 50 %, descarta y recalcula | Siempre CP+CG y exportaciones | No adoptar; llevar a la responsable (decisión 6) |
| Comparativos | Constantes a mano, solo industria simple | Desde la MIP, siempre | Mantener el nuestro |
| Secciones por unidad | Agregado + página por unidad | Solo último bloque | Decisión 3 |
| Tequila y Mezcal | 312142 | Pendiente | Adoptar (decisión 8) |
| Oraciones de Censos | Patrones automáticos | [PENDIENTE] | Decisión 5 |

## 7. Lo que no se pudo determinar

- De dónde salen numéricamente sus referentes de origen, VAB y sexo (no hay código).
- Si sus gráficas tabla+barras se enciman con 16 filas y nombres largos (van equiespaciadas sin
  medir el texto; no se renderizaron).
- Si existe una versión posterior a la carpeta entregada (sus salidas no coinciden con su código).

## 8. Decisiones del 3 de octubre de 2026 (Lázaro y Alejandro)

Tomadas en la reunión sobre el resumen en Word (`Revision_programa_tutora_2026-10-01.docx`, borrado el 7 dic 2026 porque repetía este archivo; sigue en el historial de git;
anotaciones en mayúsculas). Las tareas que generan están en PLAN_EQUIPO.md, sección 6.2.

| # | Tema | Decisión | Quién |
|---|---|---|---|
| 1 | Código rector | SÍ: usar el criterio rector cuando la industria tenga código propio en la MIP (la rama 3162 de Calzado, la 3273 de Cemento); las clases quedan como desglose | Alejandro (etapa 1); la responsable aprueba porque cambian las tablas |
| 2 | Origen | SÍ: Top 10 + fila Resto con su nacional e importado, como la tutora | Alejandro (etapa 1); Lázaro ajusta el Word |
| 3 | Páginas por unidad SCIAN | POR REVISAR: no se decidió | Queda en P-3/P-7 |
| 4 | Nombres editoriales | SÍ, con tabla fija por industria, "a criterio de lo más eficiente" (ver la propuesta de abajo) | Alejandro escribe; Lázaro lee |
| 5 | Oraciones comparativas de Censos (C-9) | SÍ: un campo por oración, escrito por la etapa 1, con reglas y umbrales acordados con la responsable | Alejandro escribe el campo; Lázaro lo lee |
| 6 | Demanda final con FBKF relevante | PENDIENTE: no adoptar la regla binaria de la tutora; llevar a la responsable qué se muestra | Responsable |
| 7 | Rótulo "Consumo Privado" (CP + CG) | CORREGIRLO a "Consumo privado y de gobierno" en Excel y Word. Sustituye a lo acordado el 28 sep (9.23), cuando se dejó como "consumo privado" | Ambos |
| 8 | Tequila y Mezcal | APROBADO: clase 312142 (SCIAN 2018) | Alejandro |
| 9 | Censos en un solo Excel | Pidieron la sugerencia de la IA (ver abajo) | Por confirmar |
| 10 | Qué ofrecerle a la tutora | CORRECTO: Comparativos calculados desde la MIP, lector con caché y "cifra faltante = celda vacía, nunca 0", más los defectos de la sección 5 | Ambos |

**Propuesta para el punto 4 (lo más eficiente), por confirmar.** Un solo catálogo de
industrias, versionado en git y mantenido por el EQUIPO EXCEL (por ejemplo
`motores/catalogo_industrias.py`), que reúna por industria: códigos, código rector y rol de
cada código (punto 1), nombre editorial ("la industria de la cerveza") y, si aplica, la
clase 312142 de Tequila y Mezcal (punto 8). La etapa 1 escribe el nombre editorial en
Validacion y el Word solo lo lee (regla de que el Word no calcula ni decide). Por qué ahí y
no en `Parametros_Industrias.xlsx`: `datos/` no está en git, así que cada quien tendría
su propia copia, y CLAUDE.md prohíbe modificar `datos/`. Una sola tabla resuelve a la vez
los puntos 1, 4 y 8.

**Sugerencia para el punto 9.** No hacerlo en esta ronda. El `#DIV/0!` ya está resuelto:
desde el PR #33 hay cero celdas con ese texto en los 72 Excel de Censos. Lo que queda es
juntar los 12 archivos en uno, y eso no corrige ninguna cifra. En cambio, rehace lo que se
acaba de cerrar y verificar: el contrato C-6, `verificar_ce`, la hoja Fuente, los 12 PNG y
el lector del Word, que localiza los archivos por su prefijo `01_` a `12_`. Si la tutora o
la responsable quieren un solo archivo para consultar, se puede agregar después un libro de
resumen además de los 12, sin cambiar los contratos.

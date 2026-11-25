# Evidencia C7a: ventas por internet

Sale del PR #127 (rama `alejandro/c7a-pruebas-evidencia`). Hasta el 24 nov 2026 estaba en `PLAN_EQUIPO.md`, debajo de la fila de bitácora de C7a; se movió aquí para que la tabla de la bitácora no se corte.

### Evidencia C7a — ventas por internet (24 nov 2026)

Base: `datos/VariablesCE Requeridas_02NOV25.xlsx`, seis hojas de industrias. Para cada porcentaje se usaron las UE (columna D) y las UE que realizaron ventas por internet (columna AG): `ROUND(AG/D*100,1)`, con el redondeo de Excel del motor. El promedio simple se calculó sobre esos porcentajes publicados de los estratos con universo; el Total no entra. El promedio se muestra a dos decimales, pero la selección compara con el promedio completo. La regla anterior, reproducida desde el padre de `37bc326`, seleccionaba `p_estrato > p_total` y `p_estrato >= 2*p_total`.

Orden de los porcentajes: Hasta 2 / 3 a 5 / De 6 a 10 / De 11 a 50 / De 51 a 250 / De 251 y más. En cada hoja, Total está en la fila 4 y los seis estratos en las filas 5–10; las celdas de origen son D y AG de esas filas.

| Hoja (bloque agregado) | Total % | Estratos % | Antes | Promedio simple % | Después | Origen |
|---|---:|---|---|---:|---|---|
| Calzado (Rama 3162) | 3.9 | 0.7 / 2.2 / 4.7 / 9.7 / 24.2 / 43.4 | De 11 a 50; De 51 a 250; De 251 y más | 14.15 | De 51 a 250; De 251 y más | Calzado!D4:D10 y AG4:AG10 |
| Cemento (Rama 3273) | 6.0 | 1.1 / 2.3 / 11.1 / 24.3 / 41.3 / 40.7 | De 11 a 50; De 51 a 250; De 251 y más | 20.13 | De 11 a 50; De 51 a 250; De 251 y más | Cemento!D4:D10 y AG4:AG10 |
| Cerveza (Clase 312120) | 27.6 | 12.5 / 21.1 / 33.3 / 26.1 / 40.0 / 75.0 | De 251 y más | 34.67 | De 51 a 250; De 251 y más | Cerveza!D4:D10 y AG4:AG10 |
| TextilConfecc (Suma de los tres subsectores) | 2.3 | 0.9 / 4.6 / 8.0 / 15.2 / 28.4 / 33.0 | 3 a 5; De 6 a 10; De 11 a 50; De 51 a 250; De 251 y más | 15.02 | De 11 a 50; De 51 a 250; De 251 y más | TextilConfecc!D4:D10 y AG4:AG10 |
| Automotriz (Suma de las tres ramas) | 18.7 | 2.9 / 9.3 / 18.2 / 27.2 / 23.7 / 24.9 | ninguno | 17.70 | De 6 a 10; De 11 a 50; De 51 a 250; De 251 y más | Automotriz!D4:D10 y AG4:AG10 |
| Chocolate (Suma de las dos clases) | 5.8 | 1.8 / 5.7 / 11.9 / 21.8 / 36.6 / 35.1 | De 6 a 10; De 11 a 50; De 51 a 250; De 251 y más | 18.82 | De 11 a 50; De 51 a 250; De 251 y más | Chocolate!D4:D10 y AG4:AG10 |

Comprobación de las unidades de Calzado que se mencionan en C7a. D es el denominador, AG el numerador; el total y los estratos usan estas filas:

| Unidad | Total % | Estratos % (mismo orden) | Antes | Promedio simple % | Después | Origen |
|---|---:|---|---|---:|---|---|
| Rama 3162 | 3.9 | 0.7 / 2.2 / 4.7 / 9.7 / 24.2 / 43.4 | De 11 a 50; De 51 a 250; De 251 y más | 14.15 | De 51 a 250; De 251 y más | Calzado!D4:D10 y AG4:AG10 |
| Clase 316213 | 2.6 | 0.5 / 1.6 / 2.4 / 5.1 / 22.8 / 33.3 | De 51 a 250; De 251 y más | 10.95 | De 51 a 250; De 251 y más | Calzado!D28:D34 y AG28:AG34 |
| Clase 316219 | 1.5 | 0.6 / 2.3 / 6.1 / 10.0 / 0.0 / sin dato | De 6 a 10; De 11 a 50 | 3.80 | De 6 a 10; De 11 a 50 | Calzado!D44:D50 y AG44:AG50 |

En 316219, De 251 y más tiene 0 UE (D50) y 0 ventas por internet (AG50); `pct_value` deja ese porcentaje sin universo y no lo incluye en el promedio. La diferencia de regla cambia el valor en cinco de las seis industrias; Cemento conserva los mismos estratos. En 316213 y 316219 la selección coincide con la anterior, ahora respaldada por sus porcentajes y promedios.

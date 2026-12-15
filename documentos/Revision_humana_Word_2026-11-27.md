# Revisión humana de los Word: Calzado, Cemento y Gráfica

PLAN_EQUIPO.md, sección 6.6 (semana del 24 al 28 nov 2026). Revisa: Lázaro. Corrida sobre
`main` be4b5e3 (27 nov 2026): `ejecutar.py` (opción 3), `ejecutar_series.py`, `reporte_mip.py`
y `exportar_csv.py`, todo sin errores. Los Word están en `resultados/Reportes_Word/`.

Referencias para comparar:

- Capítulo de la matriz (cadenas de valor): `prompts/referencias/ModeloMaqueta_MIP_2026-11-24.docx`.
- Apertura, series, Censos y cierre: `prompts/referencias/MaquetaCalzado26_VF.pdf`.

## 1. Lo que ya se comprobó sin abrir Word (27 nov)

| Comprobación | Calzado | Cemento | Gráfica |
|---|---|---|---|
| Cifras con decimal o con separador de miles en el Word que aparecen escritas igual en algún Excel de la industria (MIP, Censos, Series) | 348 de 348 | 353 de 353 | 220 de 220 |
| Gráficas con su fuente debajo | 73 de 73 | 73 de 73 | 32 de 32 |
| Secciones que empiezan en página nueva | 69 | 69 | 48 |

La primera fila solo dice que la cifra existe en el Excel, no que se haya leído de la celda
correcta. Por eso las cifras clave de la matriz se cruzaron además a mano, leyendo la celda
directamente:

| Cifra del Word | Celda del Excel MIP | Calzado | Cemento | Gráfica |
|---|---|---|---|---|
| «El X% del total de insumos…» | InsTot, último bloque, «Principales proveedores» | 81.2 ✔ | 74.8 ✔ | 56.9 ✔ |
| «el X% fueron de origen nacional y el Y% importados» | Origen, última «Total ajustado», col D y E | 64.4 / 35.6 ✔ | 87.8 / 12.2 ✔ | 55.4 / 44.6 ✔ |
| «el X% … al consumo final… el Y% … demanda intermedia» | Demandas, bloque A, fila de la industria | 83.6 / 16.4 ✔ | 3.8 / 96.2 ✔ | 23.1 / 76.9 ✔ |
| Origen nacional por clase (una oración por clase) | Origen, «Total ajustado» de cada bloque | 5 de 5 ✔ | 5 de 5 ✔ | 3 de 3 ✔ |

En Calzado, el 64.4 de Origen es igual al 64.4 de los insumos en el valor de la producción (hoja
VAB). Se recalculó desde `datos/MIP18Completa.xlsx`: el 64.4 de Origen sale de 19,459 de 30,215
millones (Doméstica entre Total, rama 3162, sin comercio), y el del VAB, de 64.38. Son dos
cálculos distintos y la coincidencia es real.

## 2. Lo que ya se sabe (no hace falta reportarlo)

Cada uno lleva [PENDIENTE] en el Word con su motivo:

- Las páginas 7 (ranking), 75 (puestos) y 90 (remuneraciones anuales), en las tres industrias.
  Faltan las hojas S3, S7 y S8, que son del EQUIPO EXCEL.
- La página 91 (remuneraciones medias), en las tres. La fórmula está pendiente con la tutora
  (S-3, S-9).
- Gráfica, clase 323120: faltan la oración de tamaños, la de sexo y sus dos gráficas (la base
  trae solo el Total y las micro; 9.52 h).
- Gráfica: los temas que el INEGI no publica por clase llevan la nota «Los Censos Económicos no
  publican este tema por clase…», en lugar de la galería por clase.
- En las tres, «Destacan por ser 100% insumos nacionales» cita los servicios de empleo (5613).
  La tutora decidió excluirlos el 3 dic (D-7); falta el cambio del EQUIPO EXCEL (9.65 a).
- Las páginas 20 (estados) y 96 (comercio exterior) están copiadas de la maqueta, sin datos.

## 3. Lo que falta: revisión visual en Word

Abre cada Word junto a su referencia y revisa página por página:

- [ ] Cada sección cabe en su página: no se corta una gráfica ni una tabla, y no queda una
      línea suelta en la página siguiente.
- [ ] Bajo cada gráfica va su fuente.
- [ ] Los títulos y las unidades («Porcentaje», «Índice»…) son los de la maqueta.
- [ ] Ninguna gráfica sale en blanco, encimada o con el texto cortado.
- [ ] Los textos dicen lo mismo que la maqueta; solo cambian el nombre, las cifras y las
      actividades.
- [ ] Toma dos cifras por capítulo y búscalas en el Excel de la industria.

Las secciones con más riesgo de no caber en una página son las que traen mucho texto o varias
gráficas. Empieza por ellas:

| Sección (título en el Word) | Calzado | Cemento | Gráfica |
|---|---|---|---|
| Importancia de las clases | | revisar | |
| Mapa de encadenamientos | revisar | revisar | revisar |
| Generación de valor agregado (recuadro y dos tablas) | revisar | revisar | revisar |
| Encadenamientos hacia adelante: destino de la producción | revisar | revisar | revisar |
| Componentes de la demanda final | revisar | revisar | |
| Tamaño según el personal ocupado | revisar | revisar | revisar |
| Galerías de 5 gráficas por clase (tamaño, tecnología, ventas e ingresos por internet, financiamiento, sexo, discapacidad) | 7 páginas | 7 páginas | — (2 gráficas en tamaño y en sexo) |
| Esquema informal (unidades y personal por sexo) | revisar | revisar | revisar |
| Contratación de personal con discapacidad | revisar | revisar | |

## 4. Hallazgos

Anota aquí cada cosa que encuentres. Lo del Word lo arregla el EQUIPO WORD; lo del Excel o la
base se le pasa a Alejandro.

| Industria | Página o sección | Qué se ve | Qué debería verse | Quién lo arregla |
|---|---|---|---|---|
| | | | | |

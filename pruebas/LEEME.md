# pruebas/ — scripts de comprobación, fuera del programa

Aquí viven scripts que **no forman parte del programa**. El proyecto sigue
siendo dos pasos y nada más:

    python3 ejecutar.py      cálculos + Excel
    python3 reporte_mip.py   reporte Word

Nada de esta carpeta se ejecuta solo, nada escribe dentro del programa y nada viaja en la
entrega: `empaquetar.py` arma el ZIP con una lista fija de archivos de raíz y de
carpetas, y `pruebas/` no está en ninguna de las dos.

## Qué hay aquí y de dónde salió

| Archivo | Autor | Fecha | Para qué se escribió |
|---|---|---|---|
| `recorte_por_catalogo.py` | Lázaro Jiménez | 2026-10-29 | Probar la regla de escala (archivos comunes en `datos/series/comunes/`, recorte por industria con `catalogo_industrias.py`): para cada industria dice qué series del PIB, la EMIM, el INPC y el INPP encuentra y cuáles no se publican; desde el 30 oct, si falta un archivo común muestra la tarjeta de instrucciones (`consola.tarjeta_insumo` con `datos/series/comunes/INSTRUCCIONES.md`) |
| `test_series_mensuales.py` | Lázaro Jiménez | 2026-10-30 | Pruebas técnicas (unittest) de `motores/series_mensuales.py` (W-B): variación anual del último periodo, deflactación mensual y anual, nombre del periodo, código de la industria según el catálogo, campo `inpc`, recorte de tablas y, desde el 2 nov, los hallazgos B1 a B3 ("No se publica" solo si la fuente no trae la serie, rótulos con su motivo cuando la hoja queda sin tabla, archivo más reciente por fecha con aviso); con tablas sintéticas, sin internet ni datos/ |
| `test_word_series.py` | Lázaro Jiménez | 2026-11-02 | Pruebas técnicas (unittest) de la lectura de Oraciones en `word/series.py` (B1): la nota "no se publica" solo sale del valor "No se publica"; un valor vacío queda aparte con su motivo para el [PENDIENTE]; oraciones sintéticas. 26 nov 2026 (9.62): sin Excel de series, cada tramo lleva su encabezado y un [PENDIENTE] con el motivo |
| `test_word_delimitacion.py` | Lázaro Jiménez | 2026-12-10 | Pruebas técnicas (unittest) del párrafo de la Delimitación (p. 2, `word/inicio.py`) con el organismo copiado de la maqueta (`word/textos_industria.py`, «acordada_entre», P-16): oración con organismo, con dos organismos y sin él (con aviso); libro MIP sintético |
| `test_revisar_variables_ce.py` | Lázaro Jiménez | 2026-11-12 | Pruebas técnicas (unittest) de `revisar_variables_ce.py` (PLAN 6.4, 9.52 m) con un libro y una base SINTÉTICOS (código 9999, cifras inventadas): aprueba la base correcta y la de 17 dígitos; rechaza número cambiado, renglón vacío de un estrato confidencial, texto en la base, renglón faltante, fórmula y dos hojas; marca REVISAR el vacío sin motivo y no aplicable el 0 de un estrato sin unidades. Encabezados leídos de `datos/` 1 dic 2026 (decisiones 2 y 3 del #141): la marca «n.p.» cuenta como solo agregado y una marca desconocida sigue siendo error; la hoja puede llamarse con la clave del catálogo (`Plantilla_quimica`) y la de porcentajes no cuenta; `es_plantilla` acepta códigos de 2 a 6 dígitos (Construcción 23, Mensajería 492) |
| `test_series_pib.py` | Lázaro Jiménez | 2026-11-02 | Pruebas técnicas (unittest) de `motores/series_pib.py` (W-I, S1 y S2): nombre SCIAN de los totales del Banco, código exacto sin sustituir por el nivel superior, recorte de los trimestres iniciales sin dato, variación anual del último trimestre, participación con cuatro decimales en la hoja y un decimal en la oración, industrias no manufactureras o sin rector, archivos que faltan y lectura de copias; con tablas sintéticas, sin internet ni datos/ |
| `escribir_excel_series_provisional.py` | Lázaro Jiménez | 2026-11-01 | Volcar `motores/series_pib.py` (desde el 2 nov) y `motores/series_mensuales.py` a un Excel `Series_<Industria>_Resultados.xlsx` PROVISIONAL con la forma de PLAN 5.7 en `resultados/<Industria>/Series/` (la ruta del definitivo), para que `reporte_mip.py` incluya las páginas de series antes de que exista el escritor del EQUIPO EXCEL; su Validacion dice que es provisional |
| `prueba_series_mensuales.py` | Lázaro Jiménez | 2026-10-30 | Correr la familia mensual para una o varias industrias e imprimir hojas, Oraciones con su origen, Validacion y avisos; `--solo-copias` para no consultar al INEGI, `--copias CARPETA` para no escribir en datos/ |
| `prueba_iqy_precios.py` | Lázaro Jiménez | 2026-10-28 | Correr `motores/lector_precios_iqy.py` (antes aquí, movido el 30 oct) con uno o varios IQY e imprimir lo que irá a Validacion, como `prueba_series_inegi.py`; `--copias` para no escribir en datos/ |
| `prueba_bloque_a.py` | Alejandro Acosta | 2026-09-17 | Comprobar el bloque A de Comparativos contra la maqueta y la regla de celda vacía |
| `prueba_ce_oraciones_unidad_vf.py` y `vf_calzado_oraciones_unidad.csv` | Lázaro Jiménez | 2026-11-03 | Comparar las oraciones comparativas por unidad (E20) de la hoja `Oraciones` del Excel 01 con las 40 oraciones por clase de la maqueta VF de Calzado (pp. 50 a 86), transcritas en el CSV; lista las diferencias conocidas y las variantes de la VF que la regla no produce. Necesita el Excel 01 de Calzado del paso 1 |
| `nombres_por_clave.py` | Alejandro Acosta | 2026-10-25 | Pedir al Banco de Indicadores el nombre de cada clave de serie de los IQY, una clave por consulta, para armar `datos/series/claves_series.xlsx` (tarea S-A, PLAN 6.3) |
| `prueba_series_inegi.py` | Alejandro Acosta | 2026-10-25 | Probar el núcleo `motores/series_inegi.py` (tarea S-B, PLAN 6.3) con uno o varios IQY: imprime lo que irá a la hoja Validacion de cada serie (estado, copia, periodos con su marca, series contra claves distintas, columnas quitadas, avisos) |
| `test_series_inegi.py` | Alejandro Acosta | 2026-10-30 | Pruebas técnicas (unittest) del núcleo `motores/series_inegi.py`: qué filas de la respuesta llegan a la tabla de datos (tablas anidadas; la fila espaciadora de la maquetación del INEGI no entra), cómo se avisan las que no son periodos (posición y periodos vecinos; "vacía" o "sin periodo"), que un periodo sin valor se conserva y que una tabla sin periodos se rechaza; además lee, sin escribir, las copias CSV del Banco de `datos/series/calzado/`. Desde el 9 dic 2026 (`ColumnasRepetidas`), la regla de columnas repetidas: misma ruta completa y mismos valores; las de dependientes y no dependientes todo en «ND» se conservan, igual que una rama que vale lo mismo que su subsector (3152 y 315, 2389 y 238 en la copia real de S7, que conserva sus 100 series) |
| `test_excel_series.py` | Alejandro Acosta | 2026-11-02 | Pruebas (unittest) del contrato del Excel de series desde el lado del Word: escribe con `motores/excel_series.py` el libro de las seis industrias con resultados en una carpeta temporal (familia mensual, sin internet, desde las copias de `datos/series/comunes/`) y lo lee solo con los lectores de `word/series.py`. Comprueba: cada rótulo de Oraciones con su valor y su `Origen`; las hojas "Sin datos:" con su motivo; las cifras; los nombres de clase; Cerveza con una sola clase; y las tres industrias sin código rector |
| `test_graficas_series.py` | Alejandro Acosta | 2026-11-02 | Pruebas (unittest) de los PNG de la familia mensual (`motores/graficas_series.py`): que el Word los encuentre en las seis industrias (S6, "Sin datos", no se dibuja) y Calzado contra la maqueta VF al corte de cada página. Compara la leyenda y su orden, la ventana de periodos y las cifras del texto, comprobadas con pdftotext. Las diferencias conocidas van con su motivo (EMIM de la VF distinta de la publicada, genérico del INPC, variante del INPP general). Desde el 8 dic 2026, `s03_ranking.png` (la tabla de la p. 7, clase TablaDelRanking): Calzado con el total, los lugares 1 a 59, 3162 resaltada con 0.3 y «Resto de las ramas» 4.3; que el Word la encuentra (`imagen_series`); colores y tamaño de las constantes; Cemento con renglones de 0.15"; Química «Sin datos» sin PNG; con hojas SINTÉTICAS, el aviso pasado el lugar 59 y que sin total en el pie no se dibuja |
| `test_ejecutar_series.py` | Alejandro Acosta | 2026-11-02 | Pruebas (unittest) de `ejecutar_series.py` (paso 1b, primera versión con la familia mensual), sin internet y en carpetas temporales: qué industrias ofrece el menú; que se detiene si en `datos/series/comunes/` hay dos archivos para el mismo dato (issue #88); que cada corrida con `--actualizar` tiene su propia carpeta de copias; cómo se juntan las familias; y Calzado de punta a punta (libro, PNG —9 desde el 8 dic 2026, con s03_ranking.png—, Validacion con archivo y fecha de cada hoja, `datos/` sin cambios) |
| `test_generar_base_limpia.py` | Alejandro Acosta | 2026-11-12 | Pruebas (unittest) de `generar_base_limpia.py` (PLAN 6.4, reglas a a g, 9.52 l) con un libro sintético (código 9999, cifras inventadas) en una carpeta temporal; los encabezados se leen, sin escribir, de la hoja de Calzado de `datos/`. Comprueba: una hoja con la clave y el título de la plantilla; solo números, sin fórmulas; sin el renglón "0 a 10" ni columnas de control; estratos sin ninguna cifra no escritos; ceros reales como 0; cifras con 17 dígitos; y que se detiene sin dejar archivo con texto desconocido, número como texto, error de Excel, fórmula sin valor calculado, estrato desconocido o repetido, total sin cifras, columna faltante, título o código de otra industria y salida dentro de `datos/` |
| `prueba_word_maqueta_mip.py` y `maqueta_mip_cerveza.csv` | Lázaro Jiménez | 2026-11-24 | Comparar, oración por oración y en los dos sentidos, el capítulo de cadenas de valor del Word de la cerveza con la maqueta de la matriz de la tutora del 24 nov 2026 (transcrita del .docx al CSV): falta una oración de la maqueta o sobra una inventada. Las diferencias «conocidas» esperan una respuesta de la tutora y no hacen fallar |
| `test_c7a_ventas_internet.py` | Alejandro Acosta | 2026-11-24 | Pruebas técnicas (unittest) de C7a, la selección de estratos cuyo porcentaje de unidades con ventas por internet supera estrictamente el promedio simple; filas sintéticas en memoria, sin escribir libros ni datos/ |
| `test_catalogo_clave.py` | Alejandro Acosta | 2026-11-24 | Pruebas técnicas (unittest) de `catalogo.clave()` y `catalogo.obtener()` (`motores/catalogo_industrias.py`): «Lavanderías» en NFC, en NFD y en mayúsculas da la entrada `lavanderias`; las claves ya normalizadas y los alias (`textilconfecc`, `chocolate`, `juguete`) siguen igual; un nombre que no existe da None. Solo lee el catálogo en memoria |
| `test_word_destacado.py` | Lázaro Jiménez | 2026-11-26 | Pruebas técnicas (unittest) del lector del Word de la columna "Destacado" de Origen (`word/lectores.py`, `destacados_origen`; 9.61 c): toma solo las filas marcadas "Sí" del último bloque, en su orden; [] si ninguna; None si la hoja no trae la columna. Hoja Origen sintética en memoria |
| `test_catalogo_planeacion.py` | Alejandro Acosta | 2026-11-30 | Pruebas (unittest) de que `motores/catalogo_industrias.py` es copia fiel de la Planeación de la tutora (`prompts/referencias/Planeacion_17_Industrias_2026-10-05.xlsx`, hoja `CatalogoPython`, con su SHA-256; diseño 9.60 a, punto 9 b): por industria, ligada por el campo `planeacion`, compara códigos y su orden, roles («componente» = sin rol) y tipo («suma» = sin rector) y lista cada diferencia. Las decididas por el equipo van en `DIFERENCIAS_APROBADAS` con motivo y referencia (Cerveza y Lavanderías sin rector; Tequila y Mezcal, 9.63); falla con cualquier otra y con una aprobada que ya no exista. Comprueba que 325411 está en Química y en Farmacéutica y 325412 solo en Farmacéutica, y, con copias alteradas del catálogo en memoria, que la comparación detecta cada tipo de diferencia. Solo lee; no escribe archivos ni toca `datos/` |
| `test_tabulados_ce.py` | Alejandro Acosta | 2026-11-30 | Pruebas (unittest) del lector de tabulados de los Censos 2024 (`motores/tabulados_ce.py`, 9.60 a; diseño en `documentos/arquitectura/Diseno_generar_libro_ce_2026-11-30.md`). Con tabulados SINTÉTICOS en una carpeta temporal (títulos marcados, cifras y códigos 9999… inventados): «Sector 23» con renglones de la entidad «23 Q. Roo»; «Sector 48-49» y subsector; estratos agrupados contra cero real; «99) Todos»; universo parcial excluido (por nota, por título y con otra estructura); falta un cuadro; cuadro repetido; estrato desconocido; etiqueta de nivel que no corresponde al código; unidad que el cuadro no trae; origen de cada cifra; códigos tomados del catálogo. Con datos REALES, solo si existe la carpeta de tabulados (variable `CE2024_TABULADOS` o `C:\INEGI\Industria_Grafica\archivos_censos`; si no, sale OMITIDA): los seis cuadros una sola vez en la carpeta, y los 45 renglones nacionales de la rama 3231 y sus tres clases del tabulado 37 idénticos, celda por celda, a la hoja `Fuente_37` del libro de la industria gráfica (copia del repo, fijada por su SHA-256). 1 dic 2026, Construcción con datos reales: los seis cuadros traen el sector 23 y los subsectores 236, 237 y 238 (códigos del catálogo), cada uno con su total y todos sus estratos (12 en el 37, 4 en los demás), sin renglones agrupados; y 14 cifras de control del total nacional del sector 23 (unidades, personal por sexo, remuneraciones, producción, informalidad, discapacidad, tecnología digital, ventas por internet y financiamiento) iguales y en su celda del tabulado. La parte real tarda unos 8 minutos (2 de Gráfica y 6 de Construcción). No escribe en `datos/` ni en la carpeta de tabulados |
| `test_series_scnm.py` | Alejandro Acosta | 2026-11-30 | Pruebas (unittest) de S3, el ranking de las ramas manufactureras (`motores/series_scnm.py`, página 7). Con tablas SINTÉTICAS en memoria: orden, lugar y participación; empate por código; y que no calcula si un subsector o el total no cuadran con sus ramas, si una rama no tiene su subsector o no cuelga de él, si una rama no tiene dato, si las unidades difieren o si llegan dos totales; los rasgos por los que no aplica (sin rector, no manufacturera, clase, subsector); «Resto de las ramas». Con la copia CSV REAL del 26 oct (`datos/series/comunes/`, sin consultar al INEGI): Calzado 0.3 % y lugar 59 de 86 en 2024, como la maqueta VF; las 23 comprobaciones cuadran; el libro de `motores/excel_series.py` lo leen los lectores de `word/series.py` sin cambios; cada industria del catálogo sale con ranking o con su motivo; sin el IQY, la hoja lo dice. Desde el 8 dic 2026, el pie de la hoja (total 31-33 con 100.0 y «Resto de las ramas» 4.3 en Calzado; sin Resto si la industria es la última), su posición en el libro (renglón vacío, pie y nota) y el nombre de 3327 sin el guion del Banco. Escribe solo en una carpeta temporal |
| `test_series_puestos.py` | Alejandro Acosta | 2026-12-09 | Pruebas (unittest) de S7, puestos de trabajo, y S8, remuneración media mensual a pesos de 2018 (`motores/series_scnm.py`, páginas 75 y 90). Con tablas SINTÉTICAS en memoria: total = dependientes + no dependientes, participación de los no dependientes y variación anual; un «ND» queda vacío (nunca 0) y deja vacío el total del año; el año de corte sin dato no se corre; año de corte fijado; deflactación con el INPC promedio de 12 meses y año con INPC incompleto; rama igual a su subsector (3152 y 315) sin confundirlas; motivos por rasgo. Con las copias REALES del 9 dic (`datos/series/comunes/`, sin consultar al INEGI): Calzado contra la VF (pp. 75 y 90, `vf_calzado_s7_s8.csv`), 2003 a 2023 iguales; 2024 revisado (7,650.18 con el dato original de la VF y 7,666.19 con el vigente); Cemento 2024 = 19,949.96; Hule 70,270 (2022) y 66,854 (2025); INPC 2024 / 100 = 1.3538458333; cada cifra de Calzado, Cemento y Hule igual a la de su .xls del Banco (`control_s7_s8_bie_2026-12-09.csv`); el libro lo leen los lectores de `word/series.py` sin cambios; cada industria con datos o con motivo; Lavanderías con S8 completo y S7 vacío en 2022 a 2025. Escribe solo en una carpeta temporal |
| `control_s7_s8_bie_2026-12-09.csv` | Alejandro Acosta | 2026-12-09 | Cifras publicadas por el Banco de Indicadores para S7 y S8 de Calzado (3162), Hule (3262) y Cemento (3273), 2003 a 2025 p1, copiadas de los .xls del respaldo `BIE_S7_S8_INPC_09dic2026_v3` con el nombre y el SHA-256 de cada .xls. El programa no lee .xls (no hay xlrd); este CSV es el control de `test_series_puestos.py` |
| `vf_calzado_s7_s8.csv` | Alejandro Acosta | 2026-12-09 | Cifras de las gráficas de las páginas 75 y 90 de la maqueta VF de Calzado, transcritas de la imagen; en cuatro años el último dígito está tapado por la etiqueta vecina y la columna "Lectura" dice cómo se comprobó (altura de la barra) |
| `test_destacado_origen.py` | Alejandro Acosta | 2026-11-25 | Pruebas técnicas (unittest) de la columna "Destacado" de Origen (`motores/mip_por_industria.py`, `destacados_origen` y `hoja_origen`; PLAN 5.4 y 9.61 c): con filas sintéticas de Nacional 100.0, 99.9 y vacío, solo se marcan las de 100.0, en el orden de la tabla y sin máximo; ninguna si ninguna vale 100.0; nunca el Total ajustado ni el Resto aunque valgan 100.0. Libro en memoria, sin escribir archivos ni datos/ |
| `test_estrato_vacio_cero.py` | Alejandro Acosta | 2026-12-07 | Pruebas (unittest) del rasgo «estrato vacío sin unidades» del motor de Censos (`motores/generar_indicadores_SELECTOR.py`, `completar_estratos_vacios`; decisión 6 de la tutora, 3 dic 2026, y D1 a D3 de Alejandro). Con hojas SINTÉTICAS en memoria (códigos 9999…, cifras inventadas), 15 pruebas: un renglón vacío que cuadra pasa a 0 en sus 40 columnas, deja de ser faltante, sus porcentajes llevan la marca de estrato sin unidades y la sección 1 dice «grandes»; dos renglones vacíos (D1); no se aplica si no cuadran las unidades, el personal ocupado o la producción bruta (D2; desde el 9 dic 2026, suma y Total redondeados los dos a 3 decimales: el ruido de float tipo 48083.823000000004 cuadra y un descuadre real de 0.001 no), si falta una cifra del Total o de otro estrato, si hay «Estratos Agrupados», si el renglón está vacío solo en parte ni con las micro vacías y «0 a 10»; la nota de la hoja Fuente; y que la marca sale de un solo lugar (`MARCA_NO_APLICABLE`). Con las bases REALES de `datos/` (solo lectura, SHA-256 antes y después; si no están, OMITIDA), 3 pruebas: solo cambia Hule 326212 «De 251 y más» (53 unidades, 1 008 personas, 1 660 384 de producción) y los valores que vuelven a su hoja Oraciones. Tarda unos segundos |

Nació como script de un solo uso mientras se resolvía el pendiente 9.3 de
`PLAN_EQUIPO.md` (qué sectores forman cada agregado de Comparativos). El 24 de
septiembre de 2026 se movió aquí, junto con `probar_comparativos.py`, para que la
raíz vuelva a tener solo los dos programas; solo se corrigió la ruta a la raíz del
proyecto, su lógica no se tocó.

`probar_comparativos.py` se borró el 27 de septiembre de 2026 por decisión del
dueño del repositorio: traía su propia copia de las agrupaciones SCIAN, con el
sector 22 y sin el 93, la combinación que la auditoría del 17 de septiembre
descartó, y quien lo corriera podía creer que había que "arreglar" el motor al
revés. La pregunta que respondía ya está cerrada (9.3 y 9.15). Sigue en el
historial de git si alguien lo necesita.

## Cómo se corre

Desde la raíz del proyecto:

    python3 pruebas/prueba_bloque_a.py

    python3 pruebas/nombres_por_clave.py datos/series/calzado/*.iqy

`nombres_por_clave.py` necesita internet y tarda unos minutos (una consulta por clave).
Escribe `nombres_por_clave_AAAA-MM-DD.csv` en la carpeta desde donde se corre: es
material de trabajo para revisar el catálogo y no se sube al repositorio.

    python3 pruebas/prueba_series_inegi.py datos/series/calzado --copias <carpeta temporal>

`prueba_series_inegi.py` necesita internet para traer datos nuevos; sin internet usa la
última copia de cada IQY y lo avisa. Por omisión guarda la copia del día junto a cada IQY,
en `datos/series/`; con `--copias` la guarda en otra carpeta (y busca ahí también la
última copia), para probar sin escribir nada en `datos/`.

    python3 -m unittest pruebas.test_series_inegi
    python3 -m unittest pruebas.test_series_mensuales
    python3 -m unittest pruebas.test_series_pib
    python3 -m unittest pruebas.test_word_series
    python3 -m unittest pruebas.test_word_delimitacion
    python3 -m unittest pruebas.test_revisar_variables_ce
    python3 -m unittest pruebas.test_excel_series
    python3 -m unittest pruebas.test_graficas_series
    python3 -m unittest pruebas.test_series_puestos
    python3 -m unittest pruebas.test_ejecutar_series
    python3 -m unittest pruebas.test_generar_base_limpia
    python3 -m unittest pruebas.test_c7a_ventas_internet
    python3 -m unittest pruebas.test_catalogo_clave
    python3 -m unittest pruebas.test_destacado_origen
    python3 -m unittest pruebas.test_word_destacado
    python3 -m unittest pruebas.test_estrato_vacio_cero

En Windows: python -m unittest pruebas.test_series_inegi

`test_series_inegi.py` no necesita internet ni escribe archivos: las respuestas del INEGI se
imitan con HTML sintético (cifras inventadas) y la última prueba solo lee la última copia
CSV de cada IQY del Banco en `datos/series/calzado/`.

## Qué da hoy (comprobado el 27 de septiembre de 2026)

**5 de 5 filas coinciden** con la maqueta y la regla de celda vacía funciona.
Sigue alineado con el motor. Si algún día deja de coincidir, es el motor lo que
hay que revisar, no el script: el script no calcula, compara.

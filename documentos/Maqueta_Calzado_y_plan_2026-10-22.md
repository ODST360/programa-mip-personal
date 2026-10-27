# Maqueta final de Calzado: qué pide, qué ya tenemos y plan de trabajo

22 de octubre de 2026 · Preparado para la reunión Lázaro (EQUIPO WORD) y Alejandro (EQUIPO EXCEL)

Base: `prompts/referencias/MaquetaCalzado26_VF.pdf` (97 páginas, Word exportado el 19 oct 2026) y los dos
enlaces que entregó la tutora. Este documento es un borrador para decidir en equipo; no
cambia ningún contrato de PLAN_EQUIPO.md hasta que se acuerde.

## 1. Resumen

- La maqueta tiene once capítulos. El programa ya cubre dos de ellos, y solo para el
  agregado de la industria: "Cadenas de valor" (MIP, prompts 01 a 03) y "Características
  de las unidades económicas" más la parte censal de "Personal ocupado" (prompt 05).
- Lo nuevo más grande es el capítulo "Producción" y las partes de "Personal ocupado",
  "Remuneraciones" y "Precios" que vienen de series de tiempo: PIB trimestral (SCNM base
  2018), índices mensuales de la EMIM, INPC e INPP. Es la parte que la tutora pide
  atacar primero y la que requiere traer datos en línea del INEGI.
- La maqueta repite casi todas las secciones para la rama y para cada una de sus cinco
  clases. Eso es la decisión 3 del 3 oct 2026 (páginas por unidad SCIAN, P-7), que sigue
  abierta y ahora deja de ser opcional.
- Hay además cuatro bloques que no salen de ninguna base que tengamos: la industria en
  los estados (Censos por entidad), la evolución 2003-2025 de unidades económicas y de
  personal por sexo (Censos históricos más DENUE), el comercio exterior (BCMM) y la
  tabla de clasificadores SCIAN.
- Los enlaces: el primero es la página del programa "PIB trimestral, año base 2018"; el
  segundo abre el Banco de Indicadores en el tema "Cuentas nacionales › Producto interno
  bruto trimestral, base 2018 › Valores a precios de 2018". El Banco exporta XLS, IQY,
  CSV y TSV, y el INEGI tiene además una API oficial con token gratuito. Detalle en la
  sección 3.

## 2. Inventario de la maqueta frente al programa

Páginas según el PDF. "HECHO" significa que el Word ya lo escribe para el agregado de la
industria con cifras idénticas al Excel; "parcial" que existe el dato pero no la página.

### 2.1 Introducción, tarjetas y delimitación (páginas 1 y 2)

| Elemento | Fuente INEGI | Hoy | Brecha |
|---|---|---|---|
| Introducción con la descripción de la industria | Texto de la responsable | No | Texto fijo por industria; hoy no existe nada parecido. Candidato al catálogo de industrias (E8). |
| Seis tarjetas: variación anual del PIB, participación en el PIB manufacturero, precios (INPC), exportaciones, importaciones y saldo | SCNM, INPC, BCMM | No | Cifras del último periodo publicado. Salen de las mismas series del capítulo Producción y Precios; comercio exterior sigue sin definirse (ver 2.10). |
| Delimitación: niveles SCIAN y lista de clases de la industria | SCIAN 2018 | Parcial | El catálogo (`motores/catalogo_industrias.py`) ya tiene los códigos; faltan los nombres por clase y el texto de acuerdo con la cámara (CANAICAL en Calzado). |

### 2.2 Importancia de las clases (página 3)

| Elemento | Fuente | Hoy | Brecha |
|---|---|---|---|
| Tabla y barras agrupadas: % de unidades económicas, personal ocupado y producción bruta de cada clase en la rama; oración con la clase que destaca | CE 2024 | Parcial | La hoja `Importancia_clases` (E13) y su CSV ya existen; falta la página en el Word, el PNG y la oración (E13 ya tiene la clase mayor: confirmar). |

### 2.3 Producción (páginas 4 a 7) — capítulo nuevo

| Elemento | Fuente | Hoy | Brecha |
|---|---|---|---|
| Evolución del PIB de la industria, serie trimestral 1993-2025, millones de pesos a precios de 2018, barras; "texto automático": variación anual del último trimestre | SCNM, PIB trimestral base 2018, nivel rama (4 dígitos) | No | Serie nueva. La variación es un cálculo de la etapa 1. |
| Producción: índice de volumen físico, base 2018 = 100, mensual, líneas para 31-33, la rama y las clases que publique la EMIM (en Calzado 316211 y 316213); texto con la variación anual del último mes de cada una y de las manufacturas | EMIM, serie 2018 | No | Serie nueva. La EMIM sí llega a 6 dígitos pero no para todas las clases: hay que tomar las que existan y avisar las que no. |
| Participación del PIB de la industria en el PIB de las manufacturas, serie trimestral, línea; texto con el último trimestre | SCNM | No | Cociente de dos series (industria / 31-33). Decidir si a precios corrientes o constantes; la maqueta no lo dice (ver D-5). |
| Importancia en las manufacturas, año 2024: tabla de las 86 ramas ordenadas por participación en el PIB manufacturero a precios básicos; texto "lugar 59 entre las 86 ramas" | SCNM, PIB anual o suma de trimestres, precios corrientes | No | Requiere las 86 ramas manufactureras, no solo la industria. Ranking = cálculo de la etapa 1. La nota de la maqueta aclara que es PIB a precios básicos (valor agregado). |

### 2.4 La industria en los estados (páginas 8 a 20) — capítulo nuevo

| Elemento | Fuente | Hoy | Brecha |
|---|---|---|---|
| Producción bruta por entidad federativa, tabla con las 32 entidades y %, para la rama y cada clase; texto con las seis entidades que concentran X % | CE 2024 por entidad | No | Base nueva: la de hoy (`VariablesCE`) no trae entidades. Sale del SAIC (Sistema Automatizado de Información Censal). |
| Personal ocupado por entidad, igual que arriba | CE 2024 por entidad | No | Misma base nueva. |
| Unidades económicas en los estados | DENUE | No | La página está en blanco en la maqueta; la responsable aún no la define. |

### 2.5 Cadenas de valor (páginas 21 a 43) — HECHO para el agregado

| Elemento | Hoy | Brecha o diferencia con la maqueta |
|---|---|---|
| Mapa de encadenamientos (p. 21) | HECHO (esquema del Word) | La maqueta trae una ilustración con íconos; fuera de alcance desde el 8 sep (sección 8 del plan). Pendiente 9.14. |
| Principales proveedores, rama (p. 22): Total de insumos 100 + Top 10 + Resto | HECHO | Igual. Oración "La actividad principal que provee insumos … fue X con Y %": la cifra ya está en InsTot (primera fila). |
| Proveedores por clase (p. 23 a 27), a 6 dígitos | Parcial | InsTot ya trae un bloque por unidad; el Word no los escribe (decisión 3). |
| Nacionales e importados, rama (p. 28): Total + Top 15 sin fila Resto | HECHO con Top 10 + Resto (E9) | Diferencia conocida (9.4 y 9.5). Calzado confirma Top 15 como en los CSV de la tutora. |
| Nacionales e importados por clase (p. 29 a 33): Top 10 | Parcial | Igual que proveedores. |
| Componentes del valor de la producción (p. 34): una gráfica con la rama y sus cinco clases; oración que compara una clase con la industria | HECHO solo rama | Gráfica con clases y oración comparativa nuevas (cálculo de etapa 1). |
| Comparativo con otras actividades (p. 35): manufacturas, industria, economía nacional (tres filas) | HECHO con cinco filas | La maqueta de Calzado usa tres; la de Cerveza usaba cinco (9.36). |
| Demandas intermedia y final (p. 36): rama 16.4 / 83.6, y una oración por clase | HECHO rama | Las cifras de la maqueta son las del bloque A de Demandas (sin FBKF ni variación de existencias), como los CSV de la tutora; el Word usa el bloque B (16.5 / 83.5). Resuelve de hecho la decisión 6 (W9) a favor del bloque A: confirmar. Oraciones por clase nuevas. |
| Componentes de la demanda final (p. 37): consumo privado y exportaciones, rama y clases | HECHO rama | Oraciones por clase. |
| Principales clientes (p. 38): Total + Top 10 + Resto de las actividades | HECHO | Calzado usa Top 10, como el programa (Cerveza usaba 14): 9.4 se puede cerrar con Top 10. |
| Clientes por clase (p. 39 a 43), "Resto de las clases" | Parcial | Igual que proveedores; rótulo "Resto de las clases" en los bloques de clase. |

Fuente de las gráficas de este capítulo en la maqueta: "INEGI. Elaborado con base en la
Matriz de Insumo-Producto (MIP), 2018." (el Word hoy omite "(MIP)"); el mapa dice "base 2018".

### 2.6 Características de las unidades económicas (páginas 44 a 74) — HECHO para el agregado

| Elemento | Hoy | Brecha |
|---|---|---|
| Número de unidades económicas 2003-2025, barras, rama y clases; oración "creció de X en 2003 a Y en 2025" | No | Serie de cinco Censos (2004, 2009, 2014, 2019, 2024) más DENUE 2025. Base nueva. Ya anotado como "NO ahora" en el prompt 05. |
| Tamaño por estrato (p. 47 a 49) | HECHO rama | Por clase; la oración de la maqueta agrega "Esta clase de actividad no tiene unidades económicas grandes" (regla nueva para `Oraciones`). |
| Tecnología digital (p. 50 a 52), tipo de tecnología (p. 53 a 58), ventas por internet (p. 59 a 61), ingresos por internet (p. 62 a 64), financiamiento (p. 65 a 67), fuentes (p. 68 a 73) | HECHO rama | Por clase. Las oraciones de la maqueta por clase tienen variantes nuevas ("sobresale el estrato de las medianas con 50.0 por ciento", "micro con 3 a 10 personas y las medianas"): revisar los criterios de 9.43 contra estas. |
| Establecimientos informales (p. 74) | HECHO rama, sin cifra en el texto | La maqueta nueva sí pone cifras: rama y cada clase en una oración. Cambio pequeño. |

### 2.7 Personal ocupado (páginas 75 a 89)

| Elemento | Fuente | Hoy | Brecha |
|---|---|---|---|
| Puestos de trabajo, serie anual 2003-2024, barras; variación anual | SCNM base 2018 (cuentas anuales por rama) | No | Serie nueva. |
| Evolución del personal ocupado, índice base 2018 = 100, mensual, líneas (31-33, rama, clases) | EMIM | No | Serie nueva, misma mecánica que el índice de volumen. |
| Personal ocupado según sexo (p. 77): barras rama y cinco clases en una gráfica | CE 2024 | HECHO rama | La gráfica ya incluye las clases (09); la oración por clase no. |
| Economía total y otros sectores según sexo (p. 78): comercios, servicios, economía total, industria, manufacturas | CE 2024, totales nacionales | No | Base nueva (totales por sector). Ya anotado "NO ahora" en el prompt 05. |
| Evolución 2003-2023 del personal por sexo (p. 79 a 81), rama y clases | CE 2004 a 2024 | No | Base histórica nueva. |
| Por estratos según sexo (p. 82 a 85) | CE 2024 | HECHO rama | Por clase. |
| Discapacidad (p. 86 a 88) | CE 2024 | HECHO rama | Por clase; variantes de oración. |
| Informal según sexo (p. 89) | CE 2024 | HECHO rama, sin cifra | La maqueta pone la cifra de mujeres informales de la rama y de cada clase. |

### 2.8 Remuneraciones (páginas 90 y 91) — capítulo nuevo

| Elemento | Fuente | Brecha |
|---|---|---|
| Promedio de remuneraciones mensuales por año, pesos de 2018, barras 2003-2024; variación anual | SCNM (remuneraciones y puestos de trabajo por rama) deflactado con INPC | Serie nueva y cálculo derivado: remuneraciones / puestos / 12, deflactado. Quién lo calcula y con qué deflactor es una decisión (D-6). |
| Remuneraciones medias mensuales, pesos de 2018, mensual, rama y clase; variación anual del último mes | EMIM deflactada con INPC | Igual. |

### 2.9 Precios (páginas 92 a 95) — capítulo nuevo

| Elemento | Fuente | Brecha |
|---|---|---|
| Variación anual del INPC general y del genérico de la industria ("Calzado y otros tipos de calzado"), líneas; índices | INPC, base 2a quincena de julio de 2018 | Serie nueva. El genérico del INPC se elige por industria (no todas tienen uno obvio): entra al catálogo. |
| Variación anual del INPP y de la rama y dos clases; índices | INPP, base julio 2019 | Serie nueva; de nuevo solo algunas clases. |

### 2.10 Comercio exterior y clasificadores (páginas 96 y 97)

| Elemento | Fuente | Brecha |
|---|---|---|
| Exportaciones, importaciones, saldo, países | BCMM | La maqueta solo lista los títulos; la responsable no ha definido qué fracciones arancelarias forman la industria. No se puede programar hasta tenerlo. |
| Estructura de la industria según el SCIAN: nivel, código, nombre, descripción | SCIAN 2018 | Tabla nueva; las descripciones de clase no están en ninguna base del programa. |

### 2.11 Cosas de la maqueta que conviene preguntar

- Las tarjetas dicen "3er trimestre de 2025, 2.2 %" y la página 4 "cuarto trimestre de
  2025, −6.0 %": son ejemplos, no cifras comprobadas. "Los datos actualizados se colocarán
  al momento de hacer el documento en el sistema": confirma que el programa debe traer el
  último periodo publicado.
- Las notas "ESTE SI ES COMBO" y "ESTO NO ES COMBO" (páginas 5, 44, 47 y 76) parecen
  instrucciones internas sobre el tipo de gráfica de Excel; preguntar qué significan antes
  de replicar el aspecto.
- La página 20 (DENUE) y la 96 (comercio exterior) están vacías.
- Fuentes con distinta redacción para la misma base ("Censos económicos 2024" y "Censos
  Económicos (CE), 2024."): pedir una sola.

## 3. Hallazgos sobre los enlaces y las fuentes en línea

### 3.1 A dónde llevan los enlaces

- `https://sinegi.page.link/4mTj` redirige a `https://www.inegi.org.mx/programas/pib/2018/`:
  la página del programa "Producto Interno Bruto Trimestral (PIBT), año base 2018". De ahí
  salen los tabulados en Excel y el acceso al Banco de Indicadores.
- `https://sinegi.page.link/6GNA` redirige a
  `https://www.inegi.org.mx/app/indicadores/?tm=3&t=600917`: el Banco de Indicadores
  abierto en el tema 600917. Comprobé con el servicio que usa la propia página que ese
  tema es "Cuentas nacionales › Producto interno bruto trimestral, base 2018 › Valores a
  precios de 2018" (su tema padre es el 600916, "Producto interno bruto trimestral, base
  2018", donde también cuelgan los valores a precios corrientes y los índices). Es decir:
  la tutora apuntó directo a las series en pesos constantes de 2018 que pide la gráfica de
  la página 4.

### 3.2 Cómo se obtienen los datos (tres caminos)

1. Exportar desde el Banco de Indicadores. La página ofrece XLS, IQY, CSV y TSV. El
   archivo IQY es un archivo de texto con la dirección de la consulta; al abrirlo, Excel se
   conecta y trae la serie actualizada (eso es lo que mencionó la tutora). Python no "abre"
   un IQY, pero puede pedir esa misma dirección y recibir la tabla, así que el IQY sirve
   como forma de guardar la consulta. Advertencia del INEGI: desde el 1 dic 2025 solo
   existe la versión nueva del Banco; los IQY viejos hay que regenerarlos o pasarlos por su
   convertidor. No pude generar un IQY desde aquí porque la aplicación necesita un
   navegador; hay que generar uno a mano para ver la dirección exacta.
2. API oficial de indicadores. Dirección documentada en
   `https://www.inegi.org.mx/servicios/api_indicadores.html`:
   `https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/<clave>/es/0700/false/BIE/2.0/<token>?type=json`
   (clave de la serie, idioma, área geográfica, `false` = serie completa, fuente BIE,
   versión, token y formato JSON). El token es gratuito y llega por correo desde
   `https://www.inegi.org.mx/app/desarrolladores/generatoken/Usuarios/token_Verify`.
   Las claves de cada serie se buscan en el propio Banco (el "constructor de consultas").
   La respuesta trae la serie con periodo, valor, unidad y fecha de actualización. La
   librería estándar de Python (`urllib`, `json`) basta: sin dependencias nuevas.
3. Servicio interno de la página. La aplicación usa un servicio no documentado
   (`/app/api/indicadores/interna_v1_3/API.svc/...`) con un token público del sitio. Lo
   usé solo para identificar el tema 600917; hoy sus listados devuelven errores del
   servidor y no está documentado, así que el programa no debe depender de él.

Decisión del equipo (22 oct 2026): se sigue la sugerencia de la tutora, el camino 1 con
IQY, sin token. Un IQY es un archivo de texto con la dirección de la consulta al Banco;
no lleva token porque usa el mismo servicio público que el navegador. El programa lo
trata como un "enlace": lee el archivo, pide esa dirección con la librería estándar
(`urllib`), recibe la tabla (la misma que recibiría Excel, normalmente en HTML), la
guarda como CSV con fecha en `datos/series/` y calcula a partir de esa copia. Sin
internet, usa la última copia y lo avisa; así la corrida es reproducible. Los IQY los
genera la tutora o Alejandro desde el Banco (Descargar › IQY), uno por consulta, y se
guardan en `datos/series/<industria>/`. Riesgo conocido: el INEGI ya cambió una vez la
dirección de las consultas (por eso existe su convertidor de IQY); si vuelve a cambiar,
hay que regenerarlos, igual que le pasaría a cualquier Excel que los use. El camino 2
(API con token) queda como alternativa documentada, no como primera opción.

### 3.3 Qué nivel de detalle hay en cada fuente

| Fuente | Nivel SCIAN | Frecuencia | Observación |
|---|---|---|---|
| PIB trimestral base 2018 | Hasta rama (4 dígitos), 86 ramas manufactureras | Trimestral desde 1993 | Precios de 2018 y corrientes; también índices. Sin clases. |
| EMIM serie 2018 | Rama y algunas clases (6 dígitos) | Mensual desde 2007 | Volumen físico, personal ocupado, remuneraciones; la cobertura por clase varía por industria. |
| INPC | Genéricos de consumo, no SCIAN | Mensual | Hay que elegir el genérico de cada industria. |
| INPP | Rama y algunas clases | Mensual | Base julio 2019. |
| SCNM cuentas anuales (puestos de trabajo, remuneraciones) | Rama | Anual 2003-2024 | Para páginas 75 y 90. |
| Censos por entidad, históricos, totales por sector | Rama y clase | Censal | No están en el Banco de Indicadores: SAIC o tabulados de Censos. Base nueva. |
| BCMM | Fracciones arancelarias | Mensual | Requiere la lista de fracciones de cada industria. |

## 4. Decisiones para la reunión

- D-1. DECIDIDO (22 oct 2026, Lázaro y Alejandro): IQY sin token, como sugirió la tutora;
  el programa lee la dirección del IQY y guarda una copia CSV (sección 3.2). Falta un IQY
  real de la tutora para fijar el formato de la dirección y de la tabla que devuelve.
- D-2. Lista exacta de series por indicador, con su clave del Banco: PIB trimestral de la
  rama y de 31-33 (constantes y corrientes), las 86 ramas (corrientes, para el ranking),
  EMIM volumen, personal y remuneraciones (rama, clases, 31-33), INPC general y genérico,
  INPP general, rama y clases, puestos de trabajo y remuneraciones anuales. Pedir a la
  tutora que valide la lista; las claves las obtiene quien tenga el token.
- D-3. Dónde viven las series nuevas: un Excel nuevo por industria
  (`Series_<Industria>.xlsx`, una hoja por serie más Validacion con clave, periodo, unidad
  y fecha de descarga) o hojas nuevas en el Excel MIP. Propuesta: Excel nuevo, para no
  tocar el contrato 5.1.
- D-4. Cálculos derivados que hace la etapa 1 y escribe con su regla: variación anual del
  último periodo, participación industria / manufacturas, ranking de las 86 ramas,
  remuneraciones medias deflactadas. El Word sigue sin calcular nada.
- D-5. Precios corrientes o constantes para participación y ranking. Lázaro entiende que
  "rankings a precios corrientes, series a precios constantes"; la página 6 no lo dice.
  Confirmar con la tutora.
- D-6. Deflactor de las remuneraciones (INPC promedio anual con base 2a quincena de julio
  de 2018) y quién lo aplica.
- D-7. Por clase: la maqueta lo exige en cadenas de valor, Censos y series. Confirmar que
  se hace en todo y en qué orden (primero series, luego MIP y Censos).
- D-8. Bases nuevas de Censos (entidades, históricos, DENUE, totales por sector): quién
  las consigue y en qué formato. Sin ellas, esas páginas se omiten con aviso.
- D-9. Comercio exterior: esperar la definición de la responsable.
- D-10. Orden de los capítulos en el Word: la maqueta pone Producción antes de Cadenas de
  valor; hoy el Word va MIP y luego Censos. Adoptar el orden de la maqueta.
- D-11. Cerrar con la maqueta de Calzado lo que ya estaba abierto: Top 10 en clientes
  (9.4), Top 15 sin Resto en origen (9.5), tres filas en el comparativo (9.36), bloque A en
  demandas (W9, decisión 6), cifras en los textos de informalidad.

## 5. Plan de trabajo propuesto

Mismo reparto que hasta ahora: Alejandro hace la etapa 1 (`ejecutar.py`, `motores/`,
prompts 01 y 02 y el prompt nuevo de series) y Lázaro la etapa 3 (`reporte_mip.py`,
`exportar_csv.py`, prompts 03, 05 y 06). Cada quien con su IA, en ramas cortas y a `main`
por PR. Principios que no cambian: la etapa 1 es la única que calcula y deja escrito el
origen de cada cifra (archivo o clave de serie, periodo, unidad, fecha); el Word solo lee;
nada se inventa; sin dependencias nuevas; el programa funciona sin internet con los
archivos guardados en `datos/`.

### Fase 0. Decisiones y acceso (esta semana)

| Tarea | Quién | Entrega |
|---|---|---|
| Llevar a la tutora D-1 a D-11 y la sección 2.11 | Lázaro y Alejandro | Decisiones anotadas en PLAN_EQUIPO.md (bitácora y sección 9). |
| Pedir el token de la API y generar a mano un IQY y un CSV del tema 600917 para ver el formato exacto | Alejandro | Un CSV y un IQY de ejemplo en `datos/series/` (sin versionar) y su descripción en el prompt 07. |
| Prompt 07 borrador (`prompts/07_Series_INEGI.md`): propósito, fuentes, series por indicador, cálculos derivados con su razón económica, contrato de hojas y PNG, pendientes | Lázaro escribe el borrador a partir de este documento; Alejandro lo corrige como dueño de la etapa 1 | Prompt 07 v0.1. |

### Fase 1. Capítulo Producción (SCNM y EMIM)

| Tarea | Quién | Depende de | Entrega |
|---|---|---|---|
| E15. Módulo `motores/series_inegi.py`: lee los CSV/XLS del Banco guardados en `datos/series/` (y, si hay token, los actualiza por la API); detección dinámica de encabezados; escribe `Series_<Industria>.xlsx` con hojas PIB_trimestral, PIB_participacion, Ranking_ramas, EMIM_volumen, Oraciones y Validacion | Alejandro | Fase 0 | Excel por industria con las seis industrias de `datos/`. |
| E16. Cuatro PNG en `graficas/` (barras del PIB, líneas del índice, línea de participación, tabla del ranking) con el aspecto de la maqueta | Alejandro | E15 | PNG con nombre fijo acordado en el prompt 07. |
| W13. Capítulo "Producción" en `reporte_mip.py`: cuatro secciones con texto automático leído de la hoja Oraciones, gráfica, fuente; se omite con aviso si falta el Excel o una serie | Lázaro | E15 y E16 | Word con el capítulo en el orden de la maqueta. |
| W14. Tarjetas de la página 1 (si se decide) y `exportar_csv.py` con las tablas nuevas | Lázaro | W13 | Prompt 06 actualizado. |
| Auditoría: sección nueva del prompt 04 para comprobar cada cifra del capítulo contra el Excel de series y contra el CSV del Banco | Compartido | W13 | Prompt 04 ampliado. |

### Fase 2. Personal ocupado, remuneraciones y precios (misma mecánica)

| Tarea | Quién | Entrega |
|---|---|---|
| E17. Series anuales del SCNM (puestos de trabajo, remuneraciones medias deflactadas) y mensuales de la EMIM (personal, remuneraciones) en el mismo Excel de series, con los cálculos derivados y su regla | Alejandro | Hojas y PNG nuevos. |
| E18. INPC (general y genérico de la industria) e INPP (general, rama y clases): variaciones anuales e índices | Alejandro | Hojas y PNG nuevos; el genérico del INPC entra al catálogo de industrias. |
| W15. Secciones correspondientes en el Word (páginas 75, 76, 90 a 95) y CSV | Lázaro | Word y prompt 03/05/07 al día. |

### Fase 3. Por clase en cadenas de valor y Censos (decisión 3)

| Tarea | Quién | Entrega |
|---|---|---|
| E19. Confirmar que InsTot, Origen, Demandas, Clientes y VAB traen un bloque por clase con los campos de 5.4 (hoy sí, salvo verificar "Principales proveedores" y las filas del mapa), la gráfica del VAB con rama y clases, el rótulo "Resto de las clases", y las oraciones comparativas por clase (VAB clase contra industria) en la etapa 1 | Alejandro | Contrato 5.x ampliado. |
| E20. Censos por clase: `Oraciones` e `Importancia_clases` por bloque, con las variantes nuevas de oración (sin grandes, "sobresale el estrato…") acordadas con la tutora (9.43) | Alejandro | Excel CE con un bloque de oraciones por clase. |
| W16. El Word repite cada sección para la rama y cada clase, con paginación comprobada; página "Importancia de las clases" (2.2); cifras en los textos de informalidad | Lázaro | Word completo para Calzado comparado página por página con la maqueta. |

### Fase 4. Bases nuevas de Censos (cuando la tutora las entregue)

| Tarea | Quién | Entrega |
|---|---|---|
| E21. Lectores de Censos por entidad (producción bruta y personal, rama y clases), históricos 2004-2024 por sexo y de unidades económicas, totales por sector, DENUE 2025; hojas y PNG | Alejandro | Excel CE ampliado. |
| W17. Capítulo "La industria en los estados" y las páginas 44 a 46, 78 a 81 | Lázaro | Word. |

### Fase 5. Delimitación, clasificadores, comercio exterior

| Tarea | Quién | Entrega |
|---|---|---|
| E22. Catálogo de industrias con nombre y descripción SCIAN por clase, texto de delimitación y genérico del INPC; BCMM cuando haya fracciones | Alejandro | `catalogo_industrias.py` y prompt 07. |
| W18. Páginas 1, 2, 96 y 97 del Word | Lázaro | Word. |

### Fase 6. Cierre

Auditoría completa con el prompt 04 sobre las seis industrias; LEEME, README, manual
(9.11) y `empaquetar.py` con el paso de series; `datos/series/` documentado en el LEEME
con la instrucción de cómo regenerarlo a mano o con el token.

Orden sugerido: Fase 0 → Fase 1 → Fase 3 (porque desbloquea el Word por clase en lo que ya
existe) → Fase 2 → Fase 4 y 5 según lleguen bases y definiciones → Fase 6. Las fases 1 y
3 pueden ir en paralelo: Alejandro en E15 y E16 mientras Lázaro arranca W16 con los bloques
por clase que ya existen en los Excel.

## 6. Preguntas para la tutora

1. ¿Puede validar la lista de series de D-2 y, si ya las tiene identificadas, darnos las
   claves del Banco de Indicadores de cada una (o el IQY que usa)?
2. Para la participación y el ranking (páginas 6 y 7): ¿precios corrientes, como entendemos,
   y el ranking con el PIB anual 2024 a precios básicos?
3. La EMIM y el INPP no publican todas las clases de cada industria. ¿Se muestran las que
   existan y se avisa, como propone este documento?
4. ¿Qué genérico del INPC corresponde a cada una de las 15 industrias?
5. Remuneraciones medias en pesos de 2018: ¿cómo las calcula (promedio anual del INPC,
   remuneraciones entre puestos entre doce)?
6. Censos por entidad, históricos 2004-2024, totales por sector y DENUE: ¿nos entrega la
   base o la bajamos del SAIC? ¿En qué formato?
7. Comercio exterior: ¿qué fracciones arancelarias forman cada industria?
8. ¿Qué significan las notas "COMBO" de la maqueta?
9. Fuentes: una sola redacción para Censos ("Fuente: INEGI. Censos Económicos (CE), 2024.")
   y para la MIP (con "(MIP)" y con o sin "base 2018").

## 7. Inventario de series de tiempo de la maqueta (añadido el 22 oct 2026, tarde)

Ninguna de estas series existe hoy en el programa: todas faltan. La tabla dice qué es
cada una, de dónde sale, a qué nivel llega y qué cálculo deriva la etapa 1 para el "texto
automático". Las claves del Banco de Indicadores se obtienen una vez por industria y se
guardan en un catálogo (`datos/series/claves_series.xlsx`, propuesta).

| # | Página | Serie | Fuente y base | Nivel SCIAN | Periodicidad y tramo en la maqueta | Unidad | Cálculo derivado (etapa 1) | Dónde más se usa |
|---|---|---|---|---|---|---|---|---|
| S1 | 4 | PIB de la industria | SCNM, PIB trimestral base 2018, precios de 2018 (tema 600917) | Rama | Trimestral, 1993-I a 2025 | Millones de pesos de 2018 | Variación % del último trimestre contra el mismo trimestre del año anterior | Tarjeta 1 |
| S2 | 6 | PIB de las industrias manufactureras (31-33) | Igual que S1 (y a precios corrientes si se decide D-5) | Sector | Trimestral | Millones de pesos | Participación S1 / S2 por trimestre; último valor | Tarjeta 2 |
| S3 | 7 | PIB anual 2024 de las 86 ramas manufactureras y del total 31-33 | SCNM, precios corrientes (valor agregado a precios básicos); PIB anual o suma de los cuatro trimestres | Rama (86 series) | Anual, solo 2024 | Millones de pesos corrientes | Participación de cada rama y lugar de la industria; se descarga una vez y sirve a las 15 industrias | — |
| S4 | 5 | Índice de volumen físico de la producción: 31-33, rama y las clases que publique | EMIM, serie 2018 = 100 | Sector, rama y clase (en Calzado 316211 y 316213) | Mensual, 2007 a 2025 | Índice | Variación anual del último mes de cada serie | — |
| S5 | 76 | Índice de personal ocupado: 31-33, rama y clases | EMIM, 2018 = 100 | Sector, rama, clase | Mensual | Índice | Variación anual del último mes | — |
| S6 | 91 | Remuneraciones medias mensuales: rama y clases | EMIM, serie 2018, deflactadas con INPC | Rama y clase | Mensual | Pesos de 2018 | Deflactación y variación anual del último mes (D-6) | — |
| S7 | 75 | Puestos de trabajo | SCNM base 2018, cuentas anuales por rama | Rama | Anual, 2003 a 2024 | Número de puestos | Variación anual | — |
| S8 | 90 | Remuneraciones medias anuales | SCNM: remuneraciones totales entre puestos entre doce, deflactado con INPC | Rama | Anual, 2003 a 2024 | Pesos de 2018 | Cociente, deflactación y variación anual (D-6) | — |
| S9 | 92 y 93 | INPC general e índice del genérico de la industria ("Calzado y otros tipos de calzado") | INPC, base 2a quincena de julio de 2018 | Genérico (no SCIAN) | Mensual, 2020 a 2026 | Índice y variación anual | Variación anual de las dos series; último mes | Tarjeta 3; deflactor de S6 y S8 |
| S10 | 94 y 95 | INPP general, rama y clases (316211 y 316219) | INPP, base julio 2019 | Rama y clase | Mensual, 2020 a 2026 | Índice y variación anual | Variación anual; último mes | — |
| S11 | 44 a 46 | Unidades económicas 2003, 2008, 2013, 2018, 2023 y 2025 | Censos Económicos 2004 a 2024 más DENUE 2025 | Rama y cinco clases | Quinquenal más un punto | Número | "creció de X a Y" | No está en el Banco: tabulados censales y DENUE |
| S12 | 79 a 81 | Personal ocupado por sexo 2003 a 2023 | Censos Económicos 2004 a 2024 | Rama y cinco clases | Quinquenal | Porcentaje | Participación de mujeres primer y último censo | No está en el Banco |
| S13 | 96 | Exportaciones, importaciones, saldo y países | BCMM | Fracciones arancelarias | Mensual | Millones de dólares | Pendiente de definición | Tarjetas 4 a 6 |

Para Calzado son unas 20 claves propias más las 87 del ranking (S3), que se bajan una sola
vez para todas las industrias. S11 y S12 no son series del Banco: van con las bases nuevas
de Censos de la fase 4. S13 no se puede programar sin la lista de fracciones.

## 8. Arquitectura: un tercer programa, con procesos separados

Recomendación: sí conviene un programa aparte. Razones: las series cambian cada mes y
dependen de descargas o de internet, mientras que la MIP y los Censos son bases fijas;
así se puede actualizar el capítulo de producción sin volver a correr Censos y MIP; un
error de descarga no tira la corrida de los otros dos; y el Word ya sabe omitir con aviso
un Excel que falte. El flujo quedaría en tres pasos más el exportador:

    python3 ejecutar.py        paso 1: Censos + MIP (sin cambios)
    python3 series_inegi.py    paso 1b: series del INEGI por industria (nuevo)
    python3 reporte_mip.py     paso 2: Word por industria (lee los tres Excel)
    python3 exportar_csv.py    opcional

Archivos nuevos y su dueño:

| Archivo | Qué hace | Dueño |
|---|---|---|
| `series_inegi.py` | Menú como el de `ejecutar.py` (industria o todas); lee `datos/series/`; escribe `resultados/<Industria>/Series/Series_<Industria>_Resultados.xlsx` y `Series/graficas/*.png`; usa `consola.py` | EQUIPO EXCEL |
| `motores/series_inegi.py` | Lectura de los CSV o XLS exportados del Banco (encabezados detectados, nunca posiciones), catálogo de claves por industria, cálculos derivados S1 a S10 con su regla, hojas `Oraciones` y `Validacion` (clave, nombre de la serie, unidad, base, último periodo, fecha del archivo) | EQUIPO EXCEL |
| `motores/graficas_series.py` | PNG de barras y líneas con el aspecto de la maqueta, nombres fijos | EQUIPO EXCEL (o EQUIPO WORD con acuerdo, como `graficas_png.py`) |
| `motores/api_inegi.py` | Segunda vuelta: actualiza `datos/series/` por la API oficial con `urllib`; token en `datos/series/token.txt` fuera de git; si no hay token o internet, avisa y usa los archivos guardados | EQUIPO EXCEL |
| `datos/series/` | CSV o XLS exportados del Banco más `claves_series.xlsx`; se documenta en el LEEME cómo regenerarlos | EQUIPO EXCEL |
| `prompts/07_Series_INEGI.md` | Contrato de la etapa: series, cálculos, razón económica, hojas, PNG, pendientes | Borrador EQUIPO WORD, dueño EQUIPO EXCEL |
| `word_series.py` (módulo del Word) | Capítulos Producción, Personal ocupado (series), Remuneraciones y Precios; solo lee. `reporte_mip.py` lo llama; conviene empezar a partir el Word en módulos por capítulo porque ya pesa 150 KB y con las clases se duplica | EQUIPO WORD |

Contratos que no se tocan: hojas 5.1 del Excel MIP, los 12 Excel CE, `Oraciones` e
`Importancia_clases`. Lo nuevo se escribe en una sección 5.7 del plan cuando se acuerde.

## 9. División de trabajo ajustada

El reparto por etapa se mantiene (la etapa 1 calcula, el Word presenta), pero la carga
nueva es grande de los dos lados. Peso estimado: S pequeño (uno o dos días), M mediano
(una semana), L grande (dos semanas o más).

| Orden | Alejandro (EQUIPO EXCEL) | Peso | Lázaro (EQUIPO WORD) | Peso |
|---|---|---|---|---|
| 1 | S-A. Token, un IQY y los CSV de prueba de Calzado; catálogo de claves (`claves_series.xlsx`) con la lista de la sección 7 | M | W-A. Prompt 07 borrador a partir de este documento; partir `reporte_mip.py` en módulos por capítulo sin cambiar el resultado | M |
| 2 | S-B. `series_inegi.py` y `motores/series_inegi.py`: S1 a S4 primero (capítulo Producción), con `Oraciones` y `Validacion` | L | W-B. Capítulo Producción en el Word (páginas 4 a 7) y tarjetas; CSV | L |
| 3 | S-C. `graficas_series.py` para S1 a S4 | M | W-C. Word por clase en cadenas de valor y Censos (W16), con los bloques que ya existen en los Excel | L |
| 4 | C-A. Por clase en la etapa 1: campos de 5.4 en cada bloque, gráfica del VAB con clases, "Resto de las clases", oraciones por clase; `Oraciones` e `Importancia_clases` por clase con las variantes nuevas (9.43) | M | W-D. Secciones de series S5 a S10 (páginas 75, 76, 90 a 95) | M |
| 5 | S-D. S5 a S10 en el motor y sus PNG; deflactación según D-6 | L | W-E. Delimitación, importancia de las clases y clasificadores (páginas 2, 3 y 97) | M |
| 6 | C-B. Bases nuevas de Censos (entidades, históricos, totales por sector, DENUE) cuando lleguen | L | W-F. Capítulo de estados y páginas históricas cuando llegue C-B | M |
| 7 | S-E. Reserva: `api_inegi.py` con token solo si algún día los IQY dejan de servir; mientras, documentar en el LEEME cómo regenerar los IQY | S | W-G. Auditoría (prompt 04) de los capítulos nuevos; LEEME, README, manual, `empaquetar.py` | M |

Tres grandes y tres medianos de cada lado, aproximadamente. Si la cola de Alejandro se
vuelve el cuello de botella (S-B tarda y el Word no tiene qué leer), la válvula es la de
siempre: Lázaro toma `graficas_series.py` con acuerdo previo y Alejandro
revisa el PR, como se hizo con `graficas_png.py`, `consola.py` y E11/E13/E14. Mientras
S-B no entregue, Lázaro avanza W-A y W-C, que no dependen de las series.

Alternativa que se discutió y no se recomienda: un "tercer equipo" donde Lázaro haga la
etapa de series completa (motor, Excel, PNG y Word). Rompe el criterio de que quien
calcula no presenta y carga a una sola persona tres tareas grandes seguidas.

### 9.1 Variante acordada el 22 oct 2026: series repartidas entre los dos

Para que los dos equipos aprendan cómo se generan las series y compartan hallazgos, las
series se reparten por fuente del INEGI, no por gráfica. Cada fuente tiene su propia forma
de tabla, periodicidad y cálculo, así que quien la toma la aprende completa y evita que el
mismo problema se resuelva dos veces.

Regla previa: el núcleo se escribe una sola vez y antes del reparto. Alejandro, como dueño
de la etapa 1, hace primero `motores/series_inegi.py` con lo común: leer un IQY, pedir la
dirección, guardar el CSV con fecha, convertir la tabla en periodos y valores por
encabezado, escribir una hoja por serie con columnas fijas (Periodo, Valor, Unidad) y las
hojas Oraciones y Validacion. Lo prueba con S1, que es la serie del enlace de la tutora.
Sobre ese núcleo cada quien escribe su familia en un módulo propio:

| Familia | Series | Módulo | Quién | Por qué esa persona |
|---|---|---|---|---|
| Cuentas nacionales (SCNM) | S1 PIB trimestral, S2 participación, S3 ranking de las 86 ramas, S7 puestos de trabajo, S8 remuneraciones anuales | `motores/series_scnm.py` | Alejandro | Es la fuente de la MIP que ya domina; trimestral y anual, nivel rama; incluye el ranking, que es el cálculo más delicado |
| Encuestas e índices mensuales (EMIM, INPC, INPP) | S4 volumen físico, S5 personal, S6 remuneraciones EMIM, S9 INPC, S10 INPP | `motores/series_mensuales.py` | Lázaro (archivo del EQUIPO EXCEL, con acuerdo previo y revisión de Alejandro en el PR, como E11, E13 y E14) | Mensual, llega a clase, y trae el deflactor (INPC) que también necesita S8 |

Puntos de sinergia obligados:

- La deflactación a pesos de 2018 se escribe una sola vez, en el módulo mensual (función
  con el INPC), y S8 la usa; la regla queda en el prompt 07 con su razón económica.
- La detección de qué clases publica cada fuente (EMIM e INPP no traen todas) se resuelve
  una vez en el núcleo y las dos familias la reutilizan.
- Auditoría cruzada: cada uno comprueba las series del otro con el prompt 04, recalculando
  desde el CSV guardado hasta la cifra del Word. Así los dos ven las dos fuentes.
- Los hallazgos (formato de las tablas del Banco, cambios de dirección, series faltantes)
  se anotan en el prompt 07, sección "Hallazgos por fuente", con fecha y quién lo vio.

Carga resultante, para que siga pareja:

| Alejandro | Peso | Lázaro | Peso |
|---|---|---|---|
| Núcleo `series_inegi.py` + S1 | Grande | Prompt 07 y Word en módulos | Mediano |
| Familia SCNM (S2, S3, S7, S8) | Mediano | Familia mensual (S4, S5, S6, S9, S10) | Grande |
| `graficas_series.py` para las diez series | Mediano | Word de las diez series y tarjetas | Grande |
| Por clase en la etapa 1 (MIP y Censos) | Mediano | Word por clase | Grande |
| Bases nuevas de Censos | Grande | Estados, delimitación, clasificadores, auditoría, LEEME y manual | Mediano |

Lázaro queda con más grandes; se compensa porque las gráficas de las diez series y la
parte por clase de la etapa 1 son de Alejandro, y porque el Word por clase puede empezar
hoy, sin esperar nada. Si el núcleo tarda, Lázaro no se detiene: arranca con el IQY de
EMIM leído con un lector provisional que se retira cuando llegue el núcleo.

## 10. Principios para que el IQY siga funcionando y la maqueta salga sola (22 oct 2026)

Objetivo acordado: el programa debe ser reproducible y la generación del documento,
automática. Para la etapa de series eso se traduce en estas reglas, que pasan al prompt 07:

- Los IQY son datos, no código. Viven en `datos/series/<industria>/`, uno por consulta,
  con un nombre que diga qué serie es (`S1_pib_trimestral.iqy`). El código nunca lleva
  claves de series ni direcciones escritas a mano; todo sale de los IQY y del catálogo.
- Cada corrida pide la dirección del IQY, guarda la tabla recibida como CSV con la fecha
  en el nombre y calcula desde esa copia. La copia es la evidencia de la cifra: Validacion
  registra IQY usado, fecha de descarga, último periodo recibido y unidad.
- La tabla se lee por sus encabezados (nombre de la serie, periodo, valor), nunca por
  posición. Si el INEGI cambia la forma de la tabla o la dirección deja de responder, el
  programa lo dice en consola, usa la última copia buena y marca la sección como no
  actualizada; no inventa ni deja cifras viejas sin aviso.
- Actualizar la maqueta es volver a correr: `series_inegi.py` baja lo nuevo, y
  `reporte_mip.py` rehace el Word con el último periodo publicado. Los textos
  automáticos (variaciones, participaciones, lugar en el ranking) se recalculan en la
  etapa 1 con la regla escrita en la hoja Oraciones, así que no hay nada que retocar a
  mano.
- Sin internet, el programa produce el mismo documento con las copias guardadas, avisando
  la fecha de los datos. Así la entrega es reproducible en otra máquina (`empaquetar.py`
  incluye `datos/series/` con sus IQY y sus últimas copias).
- Cuando el INEGI cambie la dirección de las consultas, el arreglo es regenerar los IQY
  desde el Banco y sustituir los archivos; el código no cambia. El LEEME explicará cómo.
- Más adelante, un solo comando puede encadenar los tres pasos (`ejecutar.py`,
  `series_inegi.py`, `reporte_mip.py`) con `consola.py`; por ahora se mantienen separados
  para aislar errores.

# Qué hay en esta carpeta y cómo se consigue cada archivo

Esta carpeta guarda las bases del INEGI que el programa usa para las series
(PIB trimestral, encuesta mensual EMIM, precios al consumidor INPC y precios al
productor INPP). Se descargan UNA sola vez con todas las ramas y clases de la
industria manufacturera y el programa recorta lo que toca a cada industria
(decisión del 29 oct 2026, PLAN_EQUIPO.md sección 6.3).

Este archivo lo lee el programa: cuando falta una base, muestra en pantalla la
sección correspondiente como una tarjeta de instrucciones. Por eso cada sección
empieza con el renglón `Archivo:` y el patrón del nombre; si cambias un nombre
de archivo o una ruta del INEGI, corrige aquí y no hace falta tocar el código.

Hay dos tipos de archivo:

- `.iqy` = consulta guardada. No trae datos: es una dirección que el programa
  usa para pedirle al INEGI las series actualizadas cada vez que corre. Solo hay
  que descargarlo una vez; si el INEGI deja de responder, el programa usa la
  última copia CSV que guardó aquí mismo (`<nombre>_AAAA-MM-DD.csv`). Las copias
  CSV las escribe el programa: no se descargan ni se editan.
- `.xlsx` = tabulado descargado a mano. El INEGI no ofrece consulta guardada
  para la EMIM por clase, así que ese archivo sí se renueva cada mes.

Nada se escribe a mano dentro de los archivos. Si algo parece mal, se vuelve a
descargar.

## PIB trimestral (Banco de Indicadores)

Archivo: S1_S2_pib_trimestral*.iqy
Qué es: Producto Interno Bruto trimestral a precios constantes de 2018, cifras
  originales, en millones de pesos: total nacional, sector 23 Construcción con
  sus subsectores, sector 31-33 Manufacturas con sus 21 subsectores y 86 ramas,
  y los subsectores de servicios del catálogo (484, 492, 722 y 812). 117 series.
Herramienta: Banco de Indicadores del INEGI (inegi.org.mx, menú Datos, Banco
  de Indicadores).
Cómo se descarga:
  1) En el Banco de Indicadores entra al tema Cuentas nacionales, Producto
     interno bruto trimestral, base 2018, Valores a precios de 2018, cifras
     originales, por actividad económica.
  2) Marca el total nacional, el sector 23 con sus subsectores, el sector 31-33
     con todos sus subsectores y ramas, y los subsectores 484, 492, 722 y 812.
  3) En el periodo pide desde el primer año disponible hasta el último.
  4) Exportar, formato IQY (consulta para Excel). Guarda el archivo aquí con el
     nombre que indica el patrón de arriba.
Cada cuánto: una sola vez. El programa trae las cifras nuevas solo al correr.
  El INEGI publica el PIB trimestral unos 55 días después de cerrar el trimestre.
Qué hace el programa con él: PIB trimestral de la industria y su variación
  anual (página 4 de la maqueta; motores/series_pib.py). La participación en
  las manufacturas sale del archivo de abajo, a precios corrientes.

## PIB trimestral a precios corrientes (Banco de Indicadores)

Archivo: S2_pib_trimestral_corrientes_*.iqy
Qué es: las mismas 117 series del archivo anterior (total nacional, sector 23
  con sus subsectores, 31-33 con sus 21 subsectores y 86 ramas, y los
  subsectores 484, 492, 722 y 812), pero a precios corrientes, en millones de
  pesos. Se agregó el 2 nov 2026 porque la participación de la industria en
  las manufacturas de la maqueta (página 6) se mide a precios corrientes: así
  reproduce su gráfica trimestre por trimestre; a precios de 2018 no.
Herramienta: Banco de Indicadores del INEGI (inegi.org.mx, menú Datos, Banco
  de Indicadores).
Cómo se descarga:
  1) En el Banco de Indicadores entra al tema Cuentas nacionales, Producto
     interno bruto trimestral, base 2018, Valores a precios corrientes, cifras
     originales, por actividad económica.
  2) Marca las mismas series que en el archivo de precios de 2018: el total
     nacional, el sector 23 con sus subsectores, el sector 31-33 con todos sus
     subsectores y ramas, y los subsectores 484, 492, 722 y 812.
  3) En el periodo pide desde el primer año disponible hasta el último.
  4) Exportar, formato IQY. Guarda el archivo aquí con el nombre que indica el
     patrón de arriba.
  El archivo del 2 nov 2026 se armó con las claves del de precios de 2018 más
  736 (733671 → 734407, 31-33 734428, 3162 734455); se comprobó serie por serie
  que el Banco devuelve la misma actividad a precios corrientes.
Cada cuánto: una sola vez. El programa trae las cifras nuevas solo al correr.
Qué hace el programa con él: participación del PIB de la industria en el de
  las manufacturas, trimestre por trimestre (página 6 de la maqueta;
  motores/series_pib.py).

## Valor agregado bruto total a precios corrientes, S2 de las industrias fuera de manufacturas (Banco de Indicadores)

Archivo: S2_vab_total_*.iqy
Qué es: seis series del PIB trimestral base 2018 a precios corrientes, cifras
  originales, en millones de pesos: el "Valor agregado bruto" total de la
  economía (clave 734409), "Total sector 23" Construcción (734424) y los
  subsectores 484 Autotransporte de carga (734543), 492 Servicios de
  mensajería y paquetería (734549), 722 Servicios de preparación de alimentos
  y bebidas (734584) y 812 Servicios personales (734587). Se agregó
  el 15 dic 2026: la maqueta de Construcción (MaquetaConstrucción25.docx,
  página 6) mide la participación de la industria contra la economía total, y
  su gráfica es igual, trimestre por trimestre, a 23 / valor agregado bruto
  total a precios corrientes (1T 1993 5.6, 3T 1994 7.0, 2T 2020 5.0); contra
  el PIB a precios de mercado no lo es. Va aparte del archivo de S2 de arriba
  para que el numerador y el denominador sean de la misma publicación sin
  cambiar la copia de las demás industrias.
Herramienta: Banco de Indicadores del INEGI (inegi.org.mx, menú Datos, Banco
  de Indicadores).
Cómo se descarga:
  1) En el Banco de Indicadores entra al tema Cuentas nacionales, Producto
     interno bruto trimestral, base 2018, Valores a precios corrientes, cifras
     originales.
  2) Marca "Valor agregado bruto"; en Actividades secundarias, "Total sector
     23" de 23 Construcción; y en Actividades terciarias los subsectores 484,
     492, 722 y 812.
  3) En el periodo pide desde el primer año disponible hasta el último.
  4) Exportar, formato IQY. Guarda el archivo aquí con el nombre que indica el
     patrón de arriba.
Cada cuánto: una sola vez. El programa trae las cifras nuevas solo al correr.
Qué hace el programa con él: participación de la industria en la economía
  total (página 6) para las industrias cuyo catálogo dice "participacion_en":
  "economía total" (Construcción) y para las que no forman parte de las
  manufacturas (31-33), con una nota que lo dice (15 dic 2026; el mismo método
  de la maqueta de Construcción). Si la industria es una rama que el PIB
  trimestral no publica (8122), se usa el subsector que la contiene, con nota
  (motores/series_pib.py).

## Valor agregado anual por rama manufacturera, ranking (Banco de Indicadores)

Archivo: S3_vab_anual_ramas_*.iqy
Qué es: valor agregado bruto en valores básicos, a precios corrientes, en
  millones de pesos, del año 2024: el total 31-33 Industrias manufactureras,
  sus 21 subsectores y sus 86 ramas (108 series, claves 780967 a 781074). Es
  la misma consulta para todas las industrias manufactureras. Se movió aquí
  desde datos/series/calzado/ el 30 nov 2026, con su copia del 26 oct.
Herramienta: Banco de Indicadores del INEGI (inegi.org.mx, menú Datos, Banco
  de Indicadores).
Cómo se descarga:
  1) En el Banco de Indicadores entra al tema Cuentas nacionales, Cuentas de
     bienes y servicios, base 2018, A precios corrientes, Valor agregado bruto
     en valores básicos, por rama de actividad.
  2) Marca 31-33 Industrias manufactureras completo: el total, todos sus
     subsectores y todas sus ramas (el Banco admite hasta 500 series).
  3) En el periodo pide de 2024 a 2024: la página 7 de la maqueta es FIJA en
     ese año.
  4) Exportar, formato IQY. El Banco escribe siempre aamax=9999 aunque elijas
     otro año final: abre el IQY con el Bloc de notas y cambia aamax=9999 por
     aamax=2024 (el INEGI lo respeta y devuelve solo 2024). Guarda el archivo
     aquí con el nombre que indica el patrón de arriba.
Cada cuánto: una sola vez, mientras la página 7 siga fija en 2024.
Qué hace el programa con él: lugar de la industria entre las ramas
  manufactureras por su participación en el valor agregado del total 31-33,
  y número de ramas (página 7 de la maqueta; motores/series_scnm.py). Solo
  aplica a industrias cuyo código es una rama manufacturera.

## Puestos de trabajo dependientes y no dependientes, S7 (Banco de Indicadores)

Archivo: S7_puestos_*.iqy
Qué es: puestos de trabajo ocupados remunerados DEPENDIENTES de la razón social
  y puestos NO DEPENDIENTES de la razón social (los que contrata otra empresa),
  en número de puestos, anual desde 2003: 50 unidades de cada uno (100 claves),
  las de todas las industrias del catálogo que el Banco publica (manufacturas por
  rama y subsector, 23 Construcción con sus subsectores y ramas, y las ramas de
  servicios 4841, 4842, 4921, 4922, 7223, 7224, 7225 y 8122). Se armó el 9 dic
  2026 juntando, sin repetir, las claves de las seis descargas definitivas del
  respaldo BIE_S7_S8_INPC_09dic2026_v3 (sin la clave 785487, que era 3339 y no
  3399). Cada clave se comprobó pidiéndola sola al Banco.
  El 15 dic 2026 se agregaron los subsectores de servicios que son el código de
  su industria en el catálogo, 484, 492 y 722 (claves 785530 y 785899, 785557 y
  785926, 785689 y 786058: dependientes y no dependientes), ahora 53 unidades
  (106 claves); cada clave se comprobó pidiéndola sola al Banco
  (pruebas/nombres_por_clave.py) y la copia nueva trae iguales, celda por celda,
  las 150 series que ya estaban.
Herramienta: Banco de Indicadores del INEGI (inegi.org.mx, menú Datos, Banco
  de Indicadores).
Cómo se descarga:
  1) En el Banco de Indicadores entra al tema Cuentas nacionales, Cuentas de
     bienes y servicios, base 2018, Insumos de mano de obra.
  2) En "Puestos de trabajo ocupados remunerados, dependientes de la razón
     social" y en "Puestos de trabajo no dependientes de la razón social" marca
     las MISMAS unidades en las dos carpetas: las ramas, subsectores o sectores
     de las industrias del catálogo.
  3) En el periodo pide desde 2003 hasta el último año (aamax=9999).
  4) Exportar, formato IQY. Guarda el archivo aquí con el nombre que indica el
     patrón de arriba. El Banco acepta las 100 claves en una sola consulta.
Cada cuánto: una sola vez; se agregan unidades cuando entra una industria nueva
  al catálogo. El INEGI publica las cuentas de bienes y servicios una vez al año;
  el último año llega como preliminar (p1).
Qué hace el programa con él: puestos de trabajo de la industria = dependientes +
  no dependientes, y su variación anual (página 75 de la maqueta;
  motores/series_scnm.py). Un "ND" del INEGI queda vacío, nunca en 0; si el
  último año viene en ND, la página usa el último año con dato completo, con
  una nota. Si el Banco no publica la industria (una clase), se usa la rama que
  la contiene, con una nota.

## Remuneración media anual por puesto, S8 (Banco de Indicadores)

Archivo: S8_remuneracion_media_*.iqy
Qué es: remuneración media anual de los puestos de trabajo ocupados,
  dependientes de la razón social, en pesos corrientes por puesto, anual desde
  2003: las mismas unidades de S7, una clave por unidad. Se armó el 9 dic 2026 con
  las cuatro descargas definitivas del respaldo BIE_S7_S8_INPC_09dic2026_v3 (50
  claves); el 15 dic 2026 se agregaron 484, 492 y 722 (786268, 786295 y 786427),
  53 claves.
Herramienta: Banco de Indicadores del INEGI (inegi.org.mx, menú Datos, Banco
  de Indicadores).
Cómo se descarga:
  1) En el Banco de Indicadores entra al tema Cuentas nacionales, Cuentas de
     bienes y servicios, base 2018, Insumos de mano de obra, "Remuneraciones
     medias de los puestos de trabajo ocupados, dependientes de la razón social".
  2) Marca las mismas unidades que en el archivo de S7.
  3) En el periodo pide desde 2003 hasta el último año (aamax=9999).
  4) Exportar, formato IQY. Guarda el archivo aquí con el nombre que indica el
     patrón de arriba.
Cada cuánto: una sola vez, como el de S7.
Qué hace el programa con él: remuneración media mensual a pesos de 2018 =
  (remuneración media anual / 12) / (INPC general promedio del año / 100), con
  el INPC del archivo S9_inpc_*.iqy de esta carpeta (página 90 de la maqueta;
  motores/series_scnm.py). No hace falta otro archivo del INPC.

## INPC general y por genérico (herramienta de índices de precios)

Archivo: S9_inpc_*.iqy
Qué es: Índice Nacional de Precios al Consumidor, base segunda quincena de
  julio de 2018, mensual: índice general y la agrupación o genérico que le toca
  a cada industria según el campo `inpc` del catálogo de industrias
  (motores/catalogo_industrias.py). Al 1 nov 2026 el archivo trae 15 series:
  índice general; 38 Calzado con sus genéricos 133 a 137; 206 Automóviles; 108
  Cerveza; 24 Chocolates y golosinas; 55 Medicamentos; 210 Neumáticos; 240
  Juguetes y juegos de mesa; 74 Restaurantes, bares y similares; 105 Tequila.
  Falta "39 Limpieza de vestido y mantenimiento" (lavanderías) y lo que decida
  la tutora para química y textil: cuando se agreguen, se vuelve a bajar el IQY
  completo con todas las series y sustituye a este.
Herramienta: Índices de precios del INEGI (inegi.org.mx, menú Datos, Índices
  de precios), estructura "INPC por objeto del gasto".
Cómo se descarga:
  1) En la herramienta de índices de precios elige el INPC, consulta por objeto
     del gasto, base 2018 (no la base 2010, que termina en julio de 2018).
  2) Marca el índice general y las agrupaciones o genéricos de las industrias.
     Marca series de UNA sola estructura del árbol: si se mezclan dos, el INEGI
     devuelve vacías las series que siguen a la primera ajena.
  3) Periodicidad mensual, todo el periodo disponible.
  4) Exportar, formato IQY. Guarda el archivo aquí con el patrón de arriba.
Cada cuánto: una sola vez; se agregan genéricos cuando entra una industria
  nueva al catálogo. El INPC se publica el día 9 de cada mes, aproximadamente.
Qué hace el programa con él: variación anual del INPC del genérico frente al
  general (páginas 92 y 93 de la maqueta) y deflactor de las remuneraciones
  (el índice general, promedio de los 12 meses de cada año, para S8, página 90).

## INPP por rama y clase (herramienta de índices de precios)

Archivo: S10_inpp_*.iqy
Qué es: Índice Nacional de Precios Productor, base julio de 2025, mensual:
  índice general (con petróleo y con servicios), total 31-33 y todos sus
  subsectores, ramas, subramas y clases publicadas. 453 series.
Herramienta: Índices de precios del INEGI, estructura "INPP por actividad
  económica SCIAN 2018, base julio 2025".
Cómo se descarga:
  1) En la herramienta de índices de precios elige el INPP, clasificación SCIAN
     2018, base julio de 2025.
  2) Marca el índice general y todo el sector 31-33 (subsectores, ramas y
     clases). No marques nada de otras estructuras como "Insumos de obras
     públicas": una sola estructura por archivo.
  3) Periodicidad mensual, todo el periodo disponible.
  4) Exportar, formato IQY. Guarda el archivo aquí con el patrón de arriba.
Cada cuánto: una sola vez. El INPP se publica el día 9 de cada mes,
  aproximadamente. Hay ramas que el INEGI no publica (3159, 3169, 3333, 3335 y
  3366); el programa lo avisa, no las inventa.
Qué hace el programa con él: índice y variación anual del INPP de la industria
  y de sus clases (páginas 94 y 95 de la maqueta).

## EMIM, índices mensuales (tabulados interactivos)

Archivo: EMIM_indices_*.xlsx
Qué es: Encuesta Mensual de la Industria Manufacturera, índices base 2018 por
  sector, subsector, rama y clase (314 códigos SCIAN), desde enero de 2007. Cada
  código trae un renglón "Dato" (el índice) y otro "Variación anual
  (Porcentaje)". Son cuatro variables; en la columna Variable se publican así,
  con el guion al principio:
    -Índice de personal ocupado total (Índice Base 2018 = 100)
    -Índice de volumen físico de la producción (Índice Base 2018 = 100)
    -Índice de volumen físico de ventas (Índice Base 2018 = 100)
    -Índice de remuneraciones medias reales del personal ocupado remunerado
     (Índice Base 2018 = 100)
  Archivo vigente: EMIM_indices_2007_2026-12-09.xlsx (consulta del 9 dic 2026,
  de enero de 2007 a septiembre de 2026). Sustituyó al del 29 oct 2026, que
  llegaba a agosto de 2026 y traía solo "Dato"; en los 236 meses que comparten
  no cambió ninguna cifra.
Herramienta: Tabulados interactivos del INEGI (inegi.org.mx, menú Datos,
  Programas, Encuesta Mensual de la Industria Manufacturera, Tabulados),
  cuadro "EMIM_NACIONAL_50" (índices).
Cómo se descarga:
  1) Abre el tabulado de índices y en los filtros deja todas las variables,
     todos los códigos SCIAN, todos los meses disponibles y los dos tipos de
     dato ("Dato" y "Variación anual"): la variación publicada sirve para
     comprobar la que calcula el programa.
  2) Descargar en formato XLSX. El INEGI pide un correo electrónico y envía el
     archivo a ese correo; no es un registro ni una clave, solo su forma de
     entregar archivos grandes.
  3) Nómbralo EMIM_indices_2007_AAAA-MM-DD.xlsx, con la fecha del día en que lo
     bajaste, y revísalo fuera de esta carpeta. Después pon el nuevo aquí y
     quita el anterior: aquí solo puede haber un archivo de índices, porque con
     dos ejecutar_series.py se detiene y pide dejar solo el vigente.
Cada cuánto: cada mes, después del día 10, cuando el INEGI publica el mes
  anterior. Se baja el periodo completo otra vez, no se pega al archivo viejo:
  el INEGI revisa hacia atrás los últimos meses.
Qué hace el programa con él: variación anual del volumen físico y del personal
  ocupado de la industria, sus clases y las manufacturas (páginas 5 y 76 de la
  maqueta; la 75 sale del archivo S7 de arriba). Las clases que la EMIM no
  publica se omiten con una nota.

## EMIM, cifras absolutas (tabulados interactivos)

Archivo: EMIM_absolutos_*.xlsx
Qué es: la misma encuesta en valores absolutos por código SCIAN: personal
  ocupado total en personas, remuneraciones pagadas en miles de pesos
  corrientes, horas trabajadas y valor de la producción. Desde enero de 2018.
Herramienta: Tabulados interactivos del INEGI, cuadro "EMIM_NACIONAL_0"
  (valores absolutos).
Cómo se descarga:
  1) Abre el tabulado de valores absolutos con todas las variables, todos los
     códigos SCIAN y todos los meses.
  2) Descargar en XLSX; el INEGI lo envía al correo que le indiques.
  3) Guarda el archivo aquí como EMIM_absolutos_2018_AAAA-MM-DD.xlsx.
Cada cuánto: cada mes, junto con el de índices.
Qué hace el programa con él: hoy ningún cálculo (solo lo lee el script de
  comprobación pruebas/recorte_por_catalogo.py). La página 91 sale del archivo
  de personal dependiente de abajo (decisión de la tutora del 9 dic 2026) y las
  páginas 75 y 90, de los archivos S7 y S8 de arriba.

## EMIM, personal dependiente y sus remuneraciones, S6 (tabulados interactivos)

Archivo: EMIM_dependiente_*.xlsx
Qué es: Encuesta Mensual de la Industria Manufacturera, serie 2018, valores
  absolutos corrientes de dos variables por código SCIAN (sector 31-33,
  subsectores, ramas y clases): "Personal dependiente de la razón social"
  (número de personas) y "Remuneraciones pagadas al personal dependiente de la
  razón social" (miles de pesos corrientes), con su dato y su variación anual.
  Desde enero de 2018. El archivo del 9 dic 2026 llega a septiembre de 2026.
Herramienta: Tabulados interactivos del INEGI (inegi.org.mx, menú Datos,
  Programas, Encuesta Mensual de la Industria Manufacturera, Tabulados).
Cómo se descarga:
  1) Entra a Tabulados interactivos > Valores absolutos corrientes > cuadro
     "EMIM_NACIONAL_0".
  2) En Variable deja solo "Personal dependiente de la razón social" y
     "Remuneraciones pagadas al personal dependiente de la razón social".
  3) En Tipo de dato marca "Dato" y "Variación anual". En Sector SCIAN, Año y
     Mes elige "Todo".
  4) Descargar en formato XLSX; el INEGI lo envía al correo que le indiques.
  5) Guarda el archivo aquí como EMIM_dependiente_2018_AAAA-MM-DD.xlsx, con la
     fecha del día en que lo bajaste, y deja solo el más reciente.
Cada cuánto: cada mes, junto con el de índices, después del día 10. Se baja el
  periodo completo otra vez: el INEGI revisa meses anteriores (en Cemento,
  febrero de 2025 cambió entre junio y diciembre de 2026).
Qué hace el programa con él: remuneración media mensual por persona
  dependiente (remuneraciones / personal × 1000) a pesos de 2018 con el INPC del
  archivo S9_inpc_*.iqy de esta carpeta, y su variación anual, de la industria
  y sus clases (página 91 de la maqueta; motores/series_s6.py). Las clases que
  la EMIM no publica se omiten con una nota; un "-" o "ND" queda vacío, nunca 0.

## Copias CSV con fecha

Archivo: *_????-??-??.csv
Qué es: la respuesta del INEGI a cada consulta IQY, guardada por el programa el
  día que corrió, con una fila por periodo y una columna por serie.
Cómo se consigue: no se descarga. La escribe el programa al correr el paso de
  series; si no existe es porque ese paso todavía no ha corrido en esta copia
  del programa o el INEGI no respondió la primera vez.
Cada cuánto: el programa la renueva cada vez que el INEGI responde con datos;
  si no responde, lee la última que haya y lo avisa en la hoja Validacion.
Qué hace el programa con ella: respaldo para trabajar sin conexión y evidencia
  de qué cifras había el día de la corrida.

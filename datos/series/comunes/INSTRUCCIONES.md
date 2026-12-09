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
  general (páginas 92 y 93 de la maqueta) y deflactor de las remuneraciones.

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
  sector, subsector, rama y clase (314 códigos): volumen físico de la
  producción, personal ocupado total, horas trabajadas y remuneraciones medias
  reales, con su variación anual. Desde enero de 2007.
Herramienta: Tabulados interactivos del INEGI (inegi.org.mx, menú Datos,
  Programas, Encuesta Mensual de la Industria Manufacturera, Tabulados),
  cuadro "EMIM_NACIONAL_50" (índices).
Cómo se descarga:
  1) Abre el tabulado de índices y en los filtros deja todas las variables,
     todos los códigos SCIAN, todos los meses disponibles y los dos tipos de
     dato ("Dato" y "Variación anual"): la variación publicada sirve para
     comprobar la que calcula el programa (el archivo del 29 oct 2026 trae
     solo "Dato").
  2) Descargar en formato XLSX. El INEGI pide un correo electrónico y envía el
     archivo a ese correo; no es un registro ni una clave, solo su forma de
     entregar archivos grandes.
  3) Guarda el archivo aquí como EMIM_indices_2007_AAAA-MM-DD.xlsx, con la fecha
     del día en que lo bajaste. No borres el anterior hasta que el nuevo haya
     corrido bien; el programa usa siempre el más reciente.
Cada cuánto: cada mes, después del día 10, cuando el INEGI publica el mes
  anterior. Se baja el periodo completo otra vez, no se pega al archivo viejo:
  el INEGI revisa hacia atrás los últimos meses.
Qué hace el programa con él: variación anual del volumen físico y del personal
  ocupado de la industria, sus clases y las manufacturas (páginas 5, 75 y 76 de
  la maqueta). Las clases que la EMIM no publica se omiten con una nota.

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
Qué hace el programa con él: puestos de trabajo y remuneración media de la
  industria (páginas 90 y 91 de la maqueta; la fórmula de la página 91 está
  pendiente con la tutora, prompt 03 P-24).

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

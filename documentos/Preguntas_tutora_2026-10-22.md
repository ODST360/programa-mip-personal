# Preguntas para la tutora sobre la maqueta final y las series del INEGI

22 de octubre de 2026 · Lázaro (EQUIPO WORD) y Alejandro (EQUIPO EXCEL)

Hoy el programa genera por industria el capítulo de cadenas de valor (MIP), ya con páginas
por clase, el capítulo de Censos Económicos y las páginas de delimitación, importancia de
las clases y clasificadores de la maqueta final de Calzado. Para seguir con el capítulo de
Producción y las demás series necesitamos su decisión en los puntos de abajo. Van en orden
de urgencia; cada uno dice qué comprobamos y qué proponemos.

## A. Series del INEGI (lo que bloquea el capítulo de Producción)

### 1. De dónde salen las series de la EMIM por rama y por clase

Comprobamos con IQY del Banco de Indicadores (leídos ya desde el programa, sin token) que
la EMIM serie 2018 publica ahí los índices de volumen físico, de personal ocupado y de
remuneraciones solo hasta el subsector 316. Lo único que baja a la rama 3162 y a las clases
316211 y 316213 es "Personal ocupado total" en número de personas. La maqueta grafica la
rama y esas dos clases en las páginas 5, 76 y 91 citando a la EMIM.

- ¿Sus series por clase vienen de los tabulados de la EMIM o las construyó usted a partir de
  los absolutos?
- Con las personas del Banco, la variación anual de noviembre de 2025 da: manufacturas
  −2.3 %, 3162 −4.2 %, 316211 −5.9 %, 316213 +1.3 %. La página 76 dice −2.5, −1.5, −2.5 y
  +2.0. ¿Qué cifras usó?
- El volumen físico por clase (página 5) no está en el Banco en ninguna forma. ¿De dónde sale?

### 2. Índices construidos desde absolutos y remuneraciones en pesos

Las remuneraciones del Banco son índices (2018 = 100), ya reales; la maqueta muestra pesos
de 2018 (páginas 90 y 91).

- ¿Acepta que la etapa 1 construya el índice de personal ocupado por clase desde las personas
  (promedio mensual de 2018 = 100)? Con los datos del Banco, 3162 en diciembre de 2025 daría
  84.4.
- ¿Las remuneraciones medias en pesos salen de "Remuneraciones pagadas al personal ocupado"
  entre "Personal ocupado total", deflactadas con el INPC? ¿Con el INPC del mes o el promedio
  anual, y con qué base de referencia?

### 3. Precios: genérico del INPC e INPP por rama y clase

El Banco solo da el INPC general y el INPP por sector. El genérico "Calzado y otros tipos de
calzado" y el INPP de 3162, 316211 y 316219 (páginas 92 a 95) están en el sistema de índices
de precios del INEGI, que exporta a Excel pero no a IQY.

- ¿Cómo quiere que entren esas series al programa: descarga manual guardada en `datos/series/`
  o consulta directa a ese sistema?
- ¿Qué genérico del INPC corresponde a cada una de las 15 industrias?
- ¿Qué INPP general usó? En febrero de 2026 el "con petróleo y con servicios" da 133.8 y
  1.3 %, el "sin petróleo y con servicios" 134.5 y 1.7 %; la maqueta dice 133.6 y 1.1 %.

### 4. Precios corrientes o constantes para participación y ranking

El PIB trimestral base 2018 sí reproduce la maqueta: el INPC general también (144.3 y 4.0 %
en febrero de 2026). Falta decidir:

- Participación del PIB de la industria en las manufacturas (página 6) y ranking de las 86
  ramas (página 7): ¿a precios corrientes, como entendemos, y el ranking con el PIB anual
  2024 a precios básicos?

### 5. Tramo de las series

La EMIM del Banco termina en diciembre de 2025 aunque el INPC llega a septiembre de 2026, y
la EMIM base 2018 publica desde 2007 en el Banco. ¿Se grafica todo el tramo disponible, como
la maqueta (1993 en el PIB, 2007 en la EMIM, 2020 en precios), o acota usted?

## B. La maqueta de Calzado: textos y cierres

### 6. Redacción de las páginas de la industria

La maqueta final cambia los textos aprobados con la maqueta de Cerveza: proveedores ("La
actividad principal que provee insumos… fue el Curtido… con 51.4 % del total"), origen
("situación favorable por el impacto positivo en los empleos…"), demandas ("destinó 16.4 %…
a la demanda intermedia… el restante 83.6 %… a la demanda final") y clientes ("la actividad
que sobresale como la más importante como cliente fue…"). Las páginas por clase ya usan la
redacción nueva; las de la industria conservan la anterior. ¿Cuál vale?

### 7. Cierres que trae la maqueta (solo confirmar)

- Clientes con Top 10 + Resto, como el programa (la maqueta de Cerveza traía 14).
- Origen con Top 15 y sin fila Resto en la industria; el programa trae Top 10 + Resto.
- Comparativo del valor de la producción con tres filas (manufacturas, industria, economía
  nacional); el programa trae cinco.
- Demandas con el bloque sin inversión ni variación de existencias (16.4 / 83.6 en Calzado);
  el Word usa hoy el bloque con ellas (16.5 / 83.5).
- Rótulo "Resto de las clases" en las tablas por clase; el Excel dice "Resto de las
  actividades".

### 8. Detalles de la maqueta

- ¿Qué significan las notas "ESTE SI ES COMBO" y "ESTO NO ES COMBO" (páginas 5, 44, 47 y 76)?
- Fuente única para Censos ("Fuente: INEGI. Censos Económicos (CE), 2024.") y para la MIP
  (con "(MIP)" y con o sin "base 2018").
- Las tablas por clase, ¿como tablas del Word (así vienen en la maqueta) o como imágenes?
- Criterios con que la etapa 1 decide las ocho oraciones comparativas de Censos (9.43 del plan).

## C. Datos que no tenemos

### 9. Bases nuevas de Censos

Para "La industria en los estados" (páginas 8 a 19), la evolución 2003-2025 de unidades
económicas (44 a 46), el personal por sexo 2003-2023 (79 a 81), los totales por sector (78) y
el DENUE (20 y 44): ¿nos entrega las bases o las bajamos del SAIC? ¿En qué formato?

### 10. Catálogo por industria

Para las páginas 2 y 97 faltan por industria: el organismo con el que se acordó la
delimitación (CANAICAL en Calzado) y la descripción SCIAN de cada clase. ¿Nos los da como
tabla para las 15 industrias o los tomamos del SCIAN 2018 publicado?

### 11. Comercio exterior

La página 96 está vacía. ¿Qué fracciones arancelarias forman cada industria y qué tablas
quiere (exportaciones, importaciones, saldo, países)?

## D. Pendientes anteriores que siguen abiertos

- 9.13: la base de seis industrias sigue en espera por las columnas Sí/No idénticas.
- 9.23: definiciones de consumo privado y demanda final en las secciones 6 y 7.
- 9.28: Cemento, estrato de 251 y más, "Emisión de títulos de deuda" (0 en la rama, 1 en la
  clase).
- 9.29: regla de redondeo publicada (Python frente a Excel, 18 porcentajes distintos en 0.1).

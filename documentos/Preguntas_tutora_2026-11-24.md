# Preguntas abiertas para la tutora

24 de noviembre de 2026 · Lázaro (EQUIPO WORD) y Alejandro (EQUIPO EXCEL)

Lista única de lo que todavía necesitamos de usted, ordenada con la prioridad que nos dio en
la reunión del 24 de noviembre: **primero cerrar el motor con las 17 industrias, cada una con
sus Excel, su CSV y su Word completos y revisados por una persona**; después PowerPoint y, al
final, el dashboard. Sustituye a las dos listas anteriores (preguntas a la responsable del 3 de
octubre y preguntas a la tutora del 22 de octubre): aquí solo quedan las que siguen abiertas.
Entre paréntesis va el número del pendiente en `PLAN_EQUIPO.md`.

## A. Para cerrar las 17 industrias (urgente)

1. **Bases de Censos de las cinco industrias que faltan.** Hoy corren 12 de las 17. Faltan
   Construcción (sector 23), Farmacéutica (rama 3254), Química (clase 325110 y las que formen
   la industria), Mensajería y Paquetería (subsector 492) y Autotransporte de Carga
   (subsector 484). ¿Nos entrega los tabulados de los Censos 2024 de cada una, como hizo con
   la industria gráfica? Para terminarlas antes del 18 de diciembre las necesitamos antes del
   1 de diciembre.
   **RESUELTA (30 nov 2026):** Alejandro ya tiene los tabulados de las cinco en su carpeta
   local (inventarios del 25 y 27 nov); no hace falta preguntarla.
2. **Formato de los Excel.** Usted describió dos Excel por industria: uno para auditar (datos
   absolutos y fórmulas) y otro de resultados (porcentajes y gráficas, sin fórmulas), que es
   el que usa el Word. Hoy cada indicador de Censos es un archivo con las dos partes en hojas
   distintas (la hoja de cálculo con absolutos y fórmulas, y la hoja final con los
   porcentajes) y las gráficas van aparte, como imagen. ¿Le sirve así o quiere los dos
   archivos separados?
3. **Tequila y Mezcal.** La Matriz de Insumo-Producto 2018 no publica las clases 312144
   (tequila) ni 312145 (mezcal), así que no tienen capítulo de cadenas de valor ni Word. El
   nivel publicado que las contiene es la rama 3121 (industria de las bebidas). ¿Usamos ese
   nivel con una nota, o el Word sale solo con Censos y series?
4. **Nombres de los tamaños en las industrias que no son manufacturas.** Los Censos publican
   los mismos cortes de personal ocupado en todos los sectores (12 estratos en el tabulado 37 y
   4 en los temáticos; Alejandro lo comprobó el 1 dic en Construcción 23, Mensajería 492 y
   Autotransporte 484), así que la base y los cálculos usan los mismos estratos en todas las
   industrias. Lo que cambia es el NOMBRE de cada tamaño en el Word: hoy decimos micro (hasta 10
   personas), pequeñas (11 a 50), medianas (51 a 250) y grandes (251 y más), que es la tabla de
   la manufactura; para comercio y servicios el acuerdo del Diario Oficial de 2009 usa otros
   cortes. Aplica a Restaurantes y Lavanderías, y ahora a Construcción, Mensajería y
   Autotransporte. ¿Usamos esos mismos nombres en todas, los ajustamos por sector (con qué
   rangos) o nombramos solo el rango de personal ocupado?
   **Respuesta (reunión del 3 dic 2026; notas de Lázaro en el Word de la reunión):** «Se conserva el nuestro
   ajustado por sector»: los nombres se ajustan por sector. Falta el detalle de los cortes (G-3).
5. **Código rector de las industrias formadas por varias unidades** (9.42). Automotriz,
   Chocolate y Confitería, Juguete, Química y Textil y Confección no tienen un código superior
   que las contenga en el catálogo. Por eso no tienen PIB trimestral ni participación en las
   manufacturas, y su hoja Validacion lo avisa. ¿Se reportan sus unidades una por una, o nos
   indica el código que debe representarlas?
6. **PIB de las industrias que el PIB trimestral no publica** (9.49). El PIB trimestral llega a
   rama en las manufacturas y a subsector en los servicios: no publica la clase 312120
   (Cerveza) ni las de Tequila y Mezcal; el nivel que las contiene es la rama 3121. En
   Restaurantes (722), que no es manufactura, ¿contra qué total se mide su participación?
7. **Hule, clase 326212.** En su base, el renglón del estrato «De 251 y más» viene vacío
   completo (solo trae el rótulo), aunque los demás estratos ya suman el total de unidades (53).
   Hoy el programa no lo rellena y se pierden 6 oraciones de esa clase: tamaños que concentran
   la producción, uso de tecnología, ventas por internet, financiamiento, participación de
   mujeres y hombres, y contratación de personal con discapacidad. Como la suma lo garantiza, en
   realidad es un cero: esa clase no tiene unidades grandes. Le sugerimos que la base traiga 0 en
   todo ese renglón en lugar del blanco; así el programa lo lee como estrato sin unidades y las
   oraciones vuelven, sin que tengamos que rellenar nada. ¿Le parece?
   **Respuesta (reunión del 3 dic 2026; notas de Lázaro en el Word de la reunión):** «Se pone cero dentro del
   programa, no hay unidades de ese tamaño.» Lectura del equipo: la base no se cambia; el
   programa escribe 0 en ese renglón cuando los estratos presentes suman el total (la regla de
   F-5). Ese 0 es una cifra que el programa deduce y no lee: se señala en el código y en el
   prompt 05.
8. **Marcas de los datos que faltan.** **RESUELTA (13 nov 2026; PLAN_EQUIPO.md 9.52 k):**
   usted aprobó una marca por significado: `0` cero real; `n.d.` confidencial; `n.p.` dato que
   solo se publica agregado; `—` estrato sin unidades económicas; un faltante sin explicación no
   se publica y bloquea el indicador que depende de él. No hace falta preguntarla. (La versión
   anterior de esta pregunta proponía `n.a.` para el estrato sin unidades; vale la `—` que usted
   aprobó.) Solo queda abierta la marca del porcentaje con denominador cero (F-3).

## B. Series del INEGI que siguen abiertas

9. **Remuneraciones medias (página 91 de la maqueta de Calzado).** Con los absolutos de la
   EMIM probamos tres construcciones (deflactada con el INPC del mes, nominal y con el INPC
   promedio anual) y ninguna reproduce 3.8, 3.5 y 5.1 %. ¿Qué fórmula y qué fecha de corte usó?
10. **Índice de precios de la industria gráfica.** ¿Qué genérico del INPC le corresponde? Hoy
    no tiene ninguno en el catálogo y sus series lo avisan.

## C. Textos del Word (pendientes anteriores)

11. **Criterios de las oraciones comparativas de Censos** (9.43). El equipo revisó y aceptó
    los criterios con los que el programa escribe las ocho oraciones (por ejemplo, ventas por
    internet: los estratos que superan el promedio simple de los estratos). Falta su visto
    bueno, y decidir si las variantes que usa la maqueta por clase («sobresale el estrato…»)
    se programan.
12. **Mapa de encadenamientos** (9.14). ¿Le sirve el esquema de tres columnas que dibuja el
    programa o prefiere su propia ilustración?
13. **Mapa de la maqueta de Cerveza** (9.6). El mapa dice consumo privado 43.8 % y
    exportaciones 56.3 %, pero el texto y la gráfica dicen 41.7 % y 58.3 %. El programa usa
    41.7 y 58.3. ¿Es correcto?
14. **Nombres de las industrias en el texto** (9.8). El programa usa un nombre editorial fijo
    por industria («la industria del calzado», «los servicios de mensajería y paquetería»).
    ¿Aprueba la lista del catálogo?
15. **Nota metodológica y nombre del archivo.** ¿Agregamos una página final de nota
    metodológica y fuente? ¿Renombramos el archivo Word, que hoy termina en
    «_Reporte_graficas_estilo_Automotriz»?

## D. Capítulo de la matriz (su maqueta del 24 de noviembre)

Ya seguimos su maqueta palabra por palabra: solo cambian el nombre de la industria, las cifras
y las actividades. El Word de la cerveza coincide con ella, salvo lo que preguntamos aquí.

1. **Frases propias de cada industria.** Su maqueta trae frases que solo valen para la cerveza:
   el producto («para la producción de cerveza»), «la cerveza se utiliza en actividades como el
   de bares y restaurantes…», «canales de venta de botella cerrada…» y «el consumo de cerveza en
   servicios como bares y restaurantes…». No las inventamos: en las demás industrias esas
   oraciones se omiten y, sin producto, el Word dice «para su producción». ¿Nos da esas frases
   para las 17 industrias, o se quedan así?
2. **Industrias sin insumos 100% nacionales.** «Destacan por ser 100% insumos nacionales» lista
   las actividades de su cuadro de Origen que son 100% nacionales (en la cerveza salen las tres
   de su maqueta). En Automotriz, Chocolate y Confitería, Juguete y Textil y Confección ninguna lo
   es. ¿Qué oración va en ese caso? Hoy queda marcado como pendiente.
3. **Consumo privado de los hogares.** Su maqueta dice «41.7% al consumo privado de los
   hogares». Esa cifra incluye también el consumo de gobierno (así la entrega la Matriz que usa
   el programa); en la cerveza el gobierno casi no compra, pero en otras industrias sí. ¿Usamos
   «consumo privado y de gobierno», como hoy, o separamos las dos cifras?
4. **Mapa de encadenamientos.** Su maqueta trae ahora un esquema de tres columnas con los
   nombres de los proveedores y clientes, y la infografía con íconos. ¿El esquema va en todas
   las industrias? La infografía no la podemos generar sin inventar imágenes: ¿va solo en la
   cerveza o se omite?
5. **Dos detalles de formato.** (a) Las fórmulas del valor agregado: ¿como párrafos, como en su
   maqueta, o en el recuadro sombreado que usamos hoy? (b) El subtítulo de la gráfica de demanda
   final e intermedia dice «Porcentaje respecto a la producción total», pero esa gráfica deja
   fuera la inversión y la variación de existencias, así que su base no es toda la producción;
   hoy dice «Porcentaje». ¿Cuál prefiere?
6. **Nombre y clave de la industria.** Su maqueta alterna «la industria de la cerveza», «la
   Industria cervecera» y «la Industria de la cervecera». El programa usa un solo nombre por
   industria («la industria de la cerveza»), el del catálogo. ¿Está bien? Y quitamos la línea
   «Clave SCIAN 2018 de la industria», que su maqueta no trae: ¿la quiere de vuelta?
7. **Suministro de personal.** Su maqueta cita «suministro de personal permanente (Clase
   561330)» entre los insumos 100% nacionales. El 24 de septiembre la responsable pidió no
   citar el suministro de personal en esa oración. Seguimos su maqueta: ¿correcto?
   **Respuesta (reunión del 3 dic 2026; notas de Lázaro en el Word de la reunión):** «Se excluye de la
   presentación.» El suministro de personal (561330, o servicios de empleo 5613 cuando se trabaja
   por rama) no se cita en «Destacan por ser 100% insumos nacionales». En Gráfica era la única
   actividad 100 % nacional, así que su oración queda sin actividades, como en Automotriz,
   Chocolate, Juguete y Textil: sigue abierta D-2.
8. **Concordancia con nombres en plural.** En industrias como «los servicios de lavandería y
   tintorería», las oraciones de la maqueta quedan «la participación… que requirió los
   servicios…» y «también participa como proveedora». ¿Cambiamos el verbo a plural
   («requirieron», «participan como proveedores») cuando el nombre es plural?

## E. Para después (versión 2, según lo acordado el 24 de noviembre)

No los preguntamos ahora; quedan anotados para cuando el motor esté cerrado:

- Bases de «La industria en los estados», históricos de unidades y de personal por sexo, y
  DENUE (páginas 8 a 20, 44 a 46 y 78 a 81 de la maqueta de Calzado).
- Organismo con el que se acordó cada delimitación y descripción SCIAN de cada clase
  (páginas 2 y 97).
- Comercio exterior (página 96): fracciones arancelarias y tablas.
- PowerPoint: plantilla institucional y selección de gráficas por industria.
- Dashboard.

## F. Programa que arma las bases de Censos (agregadas el 1 de diciembre)

Salen del diseño del programa que arma las bases de las industrias que faltan (PR #141 y
`documentos/arquitectura/Diseno_generar_libro_ce_2026-11-30.md`) y de la guía de la industria
gráfica de Alejandro. Mientras usted no responda, el programa no aplica ninguna de estas
reglas: deja el dato fuera y lo anota como pendiente.

1. **Tequila y Mezcal en los Censos** (9.63). Son dos cosas distintas:
   - *La equivalencia de las claves (un hecho del INEGI).* Los Censos 2024 usan el SCIAN 2023 y
     no publican la clase 312142 que pide su Planeación; la publican dividida en 312144
     (tequila) y 312145 (mezcal). Según las tablas comparativas del INEGI (Tabla comparativa I,
     p. 2, y Tabla comparativa II, p. 20), las dos juntas equivalen exactamente a 312142.
   - *La autorización para sumarlas (una decisión de método, que es suya).* Su Planeación dice
     que esos dos códigos «son referencias informativas y no se suman» y que se usa
     «exclusivamente la clase 312142».

   ¿Nos autoriza a sumar 312144 y 312145 para tener 312142 en los Censos, o esa industria se
   queda sin datos de Censos? Esta decisión no detiene a las demás industrias ni al piloto de
   Química.

   **Respuesta (reunión del 3 dic 2026; notas de Lázaro en el Word de la reunión):** «Sí sumamos para censos, ya
   que hay que hacer un documento para Tequila y Mezcal, pero lo dejamos para al final. El
   objetivo es hacer uno por separado, pero a veces no se puede. Queda pendiente.» Autoriza la
   suma; el documento de Tequila y Mezcal se hace al final del cierre. Por confirmar qué quiere
   decir «uno por separado» (G-1).
2. **Química: temas que solo se publican por rama.** Los tabulados de uso de tecnología digital
   (80), ventas por internet (25), financiamiento (18) y contratación de personal con
   discapacidad (22) publican esos temas por rama, no por clase. La industria química de su
   Planeación es una suma de 15 clases de varias ramas, y esas ramas incluyen clases que no son
   de la industria (por ejemplo, la rama 3254 incluye la 325412, que su Planeación asigna solo a
   Farmacéutica). Por eso proponemos no presentar esos cuatro temas para el total de la
   industria química. ¿Está de acuerdo?
   **Respuesta (reunión del 3 dic 2026; notas de Lázaro en el Word de la reunión):** no acepta omitirlos. «Muchos
   datos se hacen a nivel de rama. Se pone hasta donde llegue. Se presenta. El programa debe
   entender el alcance.» Los cuatro temas se presentan con el nivel más detallado que publique
   el INEGI (la rama), diciendo ese alcance. Cómo se presentan: G-2.
3. **Porcentajes con denominador cero.** En la industria gráfica hay 250 celdas cuyo
   denominador es 0 en estratos que sí tienen unidades económicas; por ejemplo, ninguna unidad
   del estrato obtuvo financiamiento, así que no se puede calcular de qué fuente vino. Ese
   porcentaje no existe (está indefinido) y es distinto de los otros casos que ya marcamos: un
   cero real (`0`), un dato confidencial (`n.d.`) y un dato que solo se publica agregado
   (`n.p.`). ¿Cómo lo representamos en el Excel, en las gráficas y en el Word: con «—», con la
   celda vacía o con otra marca?
   **Respuesta (reunión del 3 dic 2026; notas de Lázaro en el Word de la reunión):** «No se pone.» Y, bajo el caso
   de Lavanderías del documento de la reunión: «No se agrega nada». La celda queda vacía, sin
   marca nueva, que es lo que el programa ya hace. Por confirmar las notas (G-4).
4. **Personal informal por sexo (lámina 26).** Hay dos formas de calcularlo:
   - *Reparto:*
     mujeres (u hombres) que trabajan en la informalidad entre el total del personal informal (tabulado 31).
     Mujeres y hombres suman 100; en la industria gráfica dan 35.4 % y 64.6 %.
   - *Tasa:* mujeres que trabajan en la informalidad (tabulado 31) entre el total de mujeres
     ocupadas en la industria (tabulado 37), y lo mismo para los hombres. No suman 100.

   ¿Cuál quiere? En la maqueta de Lavanderías, la economía nacional y las manufacturas suman
   100, pero la industria no.
   No se vio en la reunión del 3 dic: sigue abierta.
5. **Cuándo se usa la marca «—» (estrato sin unidades económicas).** Usted aprobó la marca el 13
   de noviembre; falta autorizar la regla para aplicarla. A veces el INEGI no publica el renglón
   de un estrato. Proponemos marcarlo con «—» (no hay unidades de ese tamaño) solo cuando los
   estratos que sí se publican suman exactamente las unidades económicas del Total, la unidad no
   trae un renglón de «Estratos Agrupados» y no hay otra inconsistencia. Por ejemplo, en la clase
   323111 los diez estratos publicados suman las 432 unidades del Total, así que el estrato «De
   501 y más» lleva «—». Si no suman, o si hay renglón agrupado (como en 4922, donde los estratos
   publicados suman 1 617, el grupo agrupado tiene 4 y el Total es 1 621), el estrato queda como
   no disponible y no se escribe ningún cero. Es la misma regla que ya usa el Word en las
   oraciones por unidad (PR #108). ¿La autoriza?
   **Respuesta (reunión del 3 dic 2026; notas de Lázaro en el Word de la reunión):** «No se pone el dato.» Lectura
   del equipo, junto con la de Hule (A-7): si la regla se cumple, el estrato no tiene unidades y
   el programa pone 0 en sus absolutos; si no se cumple (renglón agrupado, suma distinta del
   total), no se pone ningún dato. Por confirmar cómo se ven los porcentajes de un estrato sin
   unidades (G-5).

## G. Seguimiento de la reunión del 3 de diciembre

Las respuestas del 3 dic se anotaron a mano durante la reunión, en el documento que se le
presentó (`documentos/reuniones/2026-12-03_tutora/Avances_y_decisiones_2026-12-03.docx`). Antes de programarlas,
confirmamos con usted estos detalles. Mientras tanto, el programa no aplica ninguna lectura
dudosa.

1. **Tequila y Mezcal: «uno por separado».** ¿Quiere decir un documento de tequila (312144) y
   otro de mezcal (312145) en lo que publique cada clase (Censos y series), y la suma 312142
   solo donde no se pueda separar (la matriz no publica las dos clases)? ¿O un documento de la
   industria integrada, aparte de las 17? Su Planeación dice que esos dos códigos «no se suman»:
   ¿la actualiza usted con la autorización del 3 dic? Nosotros no modificamos las bases.
2. **Química por rama, «hasta donde llegue».** Las 15 clases están en seis ramas (3251, 3252,
   3253, 3254, 3255 y 3259), y esas ramas traen también clases que no son de la industria (la
   3254 trae la 325412, que es de Farmacéutica). Proponemos presentar cada rama por separado,
   con su nombre y una nota que diga que la cifra es de la rama completa y no solo de las clases
   de la industria, sin sumar las ramas. ¿Así, o prefiere otra forma?
3. **Tamaños ajustados por sector.** El acuerdo del Diario Oficial del 30 de junio de 2009
   corta por número de trabajadores así: micro hasta 10 en todos los sectores; pequeña de 11 a
   30 en comercio y de 11 a 50 en industria y servicios; mediana de 31 a 100 en comercio, de 51 a
   100 en servicios y de 51 a 250 en industria. El tamaño, además, combina trabajadores (10 %) y
   ventas anuales (90 %), y los Censos no publican las ventas por empresa. Construcción va como
   industria y no cambia; Restaurantes, Lavanderías, Mensajería y Autotransporte son servicios.
   Los tabulados temáticos solo traen cuatro cortes (hasta 10, 11 a 50, 51 a 250, 251 y más), así
   que en servicios el de 51 a 250 junta medianas y grandes y no se puede partir. En el tabulado
   37 sí hay cortes en 100. ¿Cómo nombramos ese estrato en servicios: «medianas y grandes (51 a
   250 personas)», solo el rango, u otra forma? ¿Y en el tabulado 37 cortamos en 100?
4. **Denominador cero, «no se pone».** Hoy la celda queda vacía, la pestaña «Fuente» del Excel
   explica por qué («sin universo, no aplica, no es 0 %») y la gráfica lleva una nota al pie.
   ¿Se conservan esas dos notas?
5. **Porcentajes de un estrato sin unidades.** Usted aprobó «—» el 13 de noviembre para ese
   caso, y hoy sale así en Mezcal (251 personas y más). Con «no se pone el dato», ¿esos
   porcentajes siguen con «—» o quedan vacíos como el denominador cero?

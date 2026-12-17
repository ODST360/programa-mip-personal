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
   **Atendida (15 dic 2026, revisión de Alejandro):** la maqueta VF de Calzado no trae esa frase; si
   ninguna actividad es 100 % nacional, la frase no aplica, se omite y la consola lo avisa, como las
   notas «no aplica». Ya no va [PENDIENTE]. No hace falta preguntarla a la tutora.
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
   Chocolate, Juguete y Textil (D-2, atendida el 15 dic: la frase se omite con aviso).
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

## H. Lista para la reunión del 11 de diciembre (propuesta)

Junta en una sola lista lo que sigue abierto de las secciones anteriores (F-4, G-1, G-2, G-5),
las preguntas del diseño de estados e históricos (T-1 a T-10, `documentos/Diseno_estados_e_historicos_CE_2026-12-07.md`),
la S-12 y lo que salió del 9 al 11 de diciembre: las maquetas nuevas (`prompts/referencias/maquetas_2026-12-09/`)
y los puntos de Alejandro (base de 6 industrias, maqueta de Hule, S6 en Cemento, precios, S7 y S8).
Armada por Lázaro y revisada con Alejandro para mandar una sola lista. Las ★ son las que más frenan
el cierre. Las respuestas se anotan debajo de cada pregunta después de la reunión.

**Censos**

1. ★ Química, temas que solo se publican por rama (tecnología digital, ventas por internet,
   financiamiento y discapacidad): ¿presentamos cada rama por separado, aclarando que la cifra es
   de la rama completa, o sumamos las ramas como total? (G-2)
2. ★ La clase 325411 aparece en Química y en Farmacéutica: ¿en cuál va?
3. ★ Estrato sin unidades: ¿celda vacía y la frase «Esta clase de actividad no tiene unidades
   económicas grandes», como en sus maquetas? ¿También en las 12 industrias que ya corren? (G-5)
4. Porcentaje con denominador cero: celda vacía, ¿con nota al pie o sin nada? (G-4)
5. Hule 326212: su maqueta dice que se concentra en medianas y grandes, pero esa clase no tiene
   unidades de 251 y más. ¿Corregimos la frase?
6. ★ Tamaños en Restaurantes, Lavanderías, Mensajería y Autotransporte: el acuerdo del Diario
   Oficial pone las medianas de servicios entre 51 y 100 personas, pero los tabulados solo traen
   el estrato de 51 a 250. ¿Cómo nombramos ese estrato? (G-3)
7. Tequila y Mezcal: cuando dijo «el objetivo es hacer uno por separado», ¿se refería a un
   documento de tequila y otro de mezcal? Su Planeación dice que las dos clases «no se suman»;
   ¿la actualiza con lo que autorizó el 3 de diciembre? (G-1)
8. Personal informal por sexo (lámina 26 de la maqueta de Lavanderías): ¿qué porcentaje quiere?
   (a) Reparto: mujeres entre el total del personal informal; mujeres y hombres suman 100 (en
   Gráfica, 35.4 % y 64.6 %). (b) Tasa: mujeres informales entre el total de mujeres ocupadas en
   la industria, y lo mismo para hombres; no suman 100. (F-4)
9. ★ Base de 6 industrias (Hule, Restaurantes, Lavanderías, Juguete, Tequila y Mezcal): las
   columnas F, G, AH, AI y AJ (producción, remuneraciones e ingresos) vienen en miles de pesos
   con rótulo de millones, y el reparto de ventas por internet no coincide con el tabulado 25
   (Hule 3262: 21.4 % según el tabulado, contra el 100 % que sale con la base). ¿De qué tabulado
   se armó la base? Alejandro tiene el detalle de cada celda.

**Estados e históricos (páginas 8 a 20, 44 a 46 y 78 a 81)**

10. ★ Reprodujimos sus cifras de Calzado con los Datos Abiertos de los Censos Económicos del
    INEGI. ¿Es la fuente que usó? Sus tablas de estados traen cifras de 11 estados que el INEGI
    publica en blanco por confidencialidad (Aguascalientes, Baja California, Chiapas, Coahuila,
    Querétaro, Quintana Roo, San Luis Potosí, Tabasco, Tamaulipas, Tlaxcala y Zacatecas). ¿Las
    ponemos como «n.d.» o hay otra fuente que podamos usar? (T-1)
11. Cuando por esos estados confidenciales no se puede asegurar cuáles son las seis entidades
    principales, ¿omitimos la oración «se concentró en seis entidades» o la escribimos con las
    publicadas y una nota? (T-2)
12. Si el sexto y el séptimo lugar empatan (pasa seguido al contar unidades económicas), ¿qué
    entidad va, las dos, o se omite la oración? (T-9)
13. «Representaron el X %»: en su maqueta de Cerveza (p. 20) se suman los porcentajes ya
    redondeados (51.5); sumando las cifras da 51.3. ¿Cuál usamos? (T-10)
14. En Química, Juguete y Automotriz casi todos los estados son confidenciales. ¿Presentamos la
    sección con «n.d.», solo por clase, o la omitimos? (T-6)
15. Página 20: las maquetas 26 solo dicen «DENUE», pero la de Cerveza 25 trae unidades por
    estado de los Censos 2024. ¿Cuál quiere? (T-5)
16. Páginas 44 a 46: la gráfica junta los Censos (2003 a 2023) y el DENUE (2025), que no se
    levantan igual. ¿La dejamos así, con la nota, o llega a 2023? (T-8)
17. Página 78: ¿«servicios» incluye transportes y servicios financieros? En las industrias que no
    son manufacturas, ¿contra qué grupo se compara? (T-3)
18. ¿Cuántos decimales en las tablas de estados? (T-4)

**Maquetas y formato**

19. Maquetas 25 (Cerveza, Chocolate, Automotriz, Construcción): ¿siguen siendo la base? Para las
    industrias sin maqueta, ¿usamos la estructura de Calzado, Cemento y Hule 26?
20. ¿El cuadro de clientes va en rosa o en azul? ¿La infografía de la página 1 es obligatoria?
21. Su maqueta de la matriz trae frases que solo valen para la cerveza («canales de venta de
    botella cerrada…»). Las maquetas 26 no traen esas oraciones. ¿Nos da esas frases para cada
    industria, o las quitamos? (D-1)
22. En las maquetas sin revisar, Hule dice «Cámara Nacional de la Industria del hule (CANAICAL)»
    y Juguete «Cámara Nacional de la Industria Hulera (CNIH)». ¿Cuál es el organismo correcto de
    cada una?
23. Las unidades bajo los títulos de las gráficas: en las maquetas 26 van entre paréntesis,
    «(Porcentaje)», y en su maqueta de la matriz del 24 de noviembre sin paréntesis. ¿Todo el
    documento con paréntesis? (Hoy el Word los pone en todas las gráficas, #162.)
24. En su maqueta de Calzado, las páginas 76 y 91 dicen «mismo mes de año anterior» y las
    páginas 5, 92 y 94 «mismo mes del año anterior». Hoy el Word dice «del» en todas. ¿Así?
25. Maqueta de Hule: sus páginas de remuneraciones (S8, p. 90, y S6, p. 91) traen las cifras de
    Calzado (7,650 pesos; 3.8, 3.5 y 5.1 %). ¿Usamos las que calcula el programa para Hule?

**Series del INEGI**

26. Personal ocupado por clase (página 76): el Banco de Indicadores solo publica la EMIM hasta
    subsector y nosotros usamos los tabulados de la EMIM por clase. ¿Es la misma fuente que usó?
27. Índice de precios de la industria gráfica: ¿qué genérico del INPC le corresponde?
28. Página 7: sus maquetas usan dos versiones distintas de los datos de 2024 y la que publica hoy
    el INEGI es una tercera (los lugares coinciden, pero cambian algunos porcentajes; Cemento da
    1.7 % en vez de 1.8 %). ¿Qué fecha de consulta usamos? (S-12)
29. Página 91 (S6): en la maqueta de Cemento anotó «poner aquí mejor los índices», y en las de
    Farmacéutica y Hule pregunta por qué ahí se usan cifras mensuales y no el índice. Hoy la página
    va en pesos de 2018 (remuneraciones entre personal, deflactadas con el INPC, método de
    Cemento). ¿Pesos, como su página, o índices?
30. Precios (INPC e INPP, páginas 92 a 95): cuando dijo «dejarlo como está», ¿significa conservar
    las páginas como están ahora?
31. Puestos y remuneraciones anuales (S7 y S8, páginas 75 y 90): ¿usamos el último año publicado
    (2025, preliminar) o nos quedamos en 2024?

## I. Lo que contestó la tutora en la reunión del 11 de diciembre (instrucciones)

Anotado por Lázaro a partir de la reunión (Natalia, Alejandro y Lázaro). Aquí solo va lo que
quedó claro; lo que no, se marca como dudoso para confirmarlo con ella. En la reunión no se recorrió la lista H pregunta por pregunta: se acordó mandársela
por escrito (I-9). Estas instrucciones valen desde el 11 dic 2026.

1. **Estados con cifras confidenciales (H-10, T-1).** Los Datos Abiertos traen muchas celdas en
   blanco porque son confidenciales; sus cifras de esos estados no salen de ahí (su maqueta de
   Cerveza 25 lo anota: «son los enviados por el área de los CE»). Instrucción: el programa
   **detecta cuando las entidades publicadas no suman el total nacional**, lo **reporta**, y queda
   **documentado** para que quien lo use pida esa información al área por correo. Pasa en unas
   variables y en otras no (en producción, a veces, el dato viene completo). Lectura de Alejandro
   (revisión del #150, 11 dic): el aviso no escribe cuánto pesan las entidades confidenciales,
   porque con una sola confidencial esa cifra queda al descubierto (es lectura de Alejandro, no
   instrucción de ella). Mientras no llegue el dato del área, los estados confidenciales van en la
   tabla, al final, con «n.d.» (marcas aprobadas el 13 nov; indicación del 10 dic de distinguir
   cero, ausencia y confidencial); ella no dijo que se omitan. H-11 y H-14 no se contestaron.
2. **Notas dentro de las maquetas.** Son personales y **no van al Word**. Cuáles son:
   `documentos/Notas_tutora_en_maquetas_2026-12-11.md`.
3. **Fuentes con nombre exacto y enlace.** Cada dato lleva el nombre preciso de su fuente (por
   ejemplo, Banco de Indicadores, Sistema de Cuentas Nacionales de México) y la **dirección
   (enlace)** de donde se baja, documentado para que la persona que reciba el proyecto lo pueda
   rehacer sin preguntar.
4. **Automático o manual.** Distinguir qué series se actualizan solas (IQY: Banco de Indicadores,
   precios) y cuáles a mano (hoy, la EMIM en Excel). La meta es que todas sean automáticas; la que
   no se pueda, se reporta como manual. Se acordó revisar si hay otra vía de descarga (ella
   mencionó la API); queda por decidir en el equipo.
5. **EMIM y Cuentas Nacionales (H-26, H-29 en parte).** En la EMIM, **producción y personal
   ocupado son índices** y están en otra parte del sitio. Empleo y remuneraciones se publican en
   las dos fuentes: Cuentas Nacionales (anual, solo hasta rama) y la EMIM (mensual). **Se bajan
   las dos**; no tienen que dar los mismos números, porque se levantan distinto. Si H-29 va en
   pesos o en índice no quedó claro (dudoso).
6. **Prioridad: coyuntura.** Producción, empleo (puestos de trabajo), remuneraciones y, si se
   puede, precios y comercio exterior. Que se actualice de forma automática con un módulo o
   botón aparte («actualízame») que traiga cada serie según su frecuencia (mensual, trimestral,
   anual) **sin volver a calcular** la matriz ni los Censos, que cambian cada cinco años.
7. **Año de los Censos.** Los Censos 2024 reportan el año 2023 (las empresas informan con su año
   contable ya cerrado); igual 2019 → 2018, 2014 → 2013, 2009 → 2008.
8. **Revisión humana.** Comparar página por página el Word contra su maqueta para que no falte
   ninguna; la IA sirve de apoyo, pero la revisión la hacen personas.
9. **Preguntas pendientes.** Las de la lista H que no se vieron se le mandan por escrito, junto
   con el documento de la reunión, para que las conteste. La lista por escrito incluye también
   H-31 (año de S7 y S8: 2024 o 2025), T-4 (decimales de las tablas de estados), T-5 (p. 20),
   T-8 (pp. 44 a 46 con el dato de 2025 del DENUE), H-30 («dejarlo como está» en precios) y la
   prioridad de comercio exterior (I-6 contra la sección E, que lo dejaba para la versión 2).
10. **Entrega del servicio social de Lázaro (termina el 18 dic).** Informe de 3 a 6 cuartillas,
    práctico y sin tecnicismos. Entrega a Alejandro ordenada, pensando que quien la reciba no sabe
    nada del proyecto (llega una persona nueva al equipo); limpiar los documentos que ya pasaron.
11. **Puestos de trabajo (S7).** Sí sale: en el Word de Calzado del 11 dic está en la p. 88, con
    2025. Lo pendiente es el lugar y el año. El lugar sigue su maqueta: en el Word va después de
    «Personal ocupado» (p. 75). El año (H-31, 2024 o 2025) va en la lista por escrito (I-9);
    mientras, 2025 marcado como preliminar.

**Indicaciones del 10 de diciembre** (anotadas el 14 dic para que quien herede el programa las
encuentre; no estaban en el repositorio):

- DENUE: se queda como en la maqueta.
- Confidencialidad: detectar y avisar; no publicar ni deducir la cifra confidencial; distinguir
  cero, ausencia y confidencial, según la fuente.
- Comercio exterior y precios: se quedan como están.

## J. Respuestas de la tutora a las 19 preguntas (reunión del 16 de diciembre)

Anotado a partir del resumen de Alejandro y de las notas de Lázaro (las notas de Lázaro empiezan en
la pregunta 5; de la 1 a la 4 va el resumen de Alejandro). Lo que no quedó claro se marca como
dudoso. Numeración: la del documento `documentos/reuniones/2026-12-11_tutora/Preguntas_pendientes_Natalia_2026-12-11.docx`.
Estas instrucciones valen desde el 16 dic 2026.

1. **Química, temas que solo se publican por rama (1) y clase 325411 (2).** Presentar hasta el
   nivel de desagregación disponible y construir los totales solo con las clases delimitadas.
   Confirmado entre Lázaro y Alejandro (16 dic): en Censos, los totales solo con las clases
   delimitadas; en las series, hasta donde llegue la fuente, con nota (#175). Dudoso: el caso de
   la clase 325411, por confirmar con la Lic. Aplicado: temas por rama en Química (#151).
2. **Denominador cero y estratos sin unidades (3).** Se omiten, sin nota. Por confirmar si el «—»
   aprobado el 13 nov también se quita. Lo programa el EQUIPO EXCEL (`graficas_ce.py`,
   `generar_indicadores_SELECTOR.py`).
3. **Tamaños en servicios (4).** El estrato de 51 a 250 se llama «Medianas», como en la industria.
   Ya era así (C-10 del prompt 05 resuelta).
4. **Tequila y Mezcal (5).** Un solo documento, «bebidas de agave». Donde la fuente los separa
   (Censos), separados; donde vienen juntos (matriz, EMIM), juntos. Al inicio, una nota que lo
   explique, escrita a mano, no en el programa. Pendiente: darlo de alta en el catálogo (la matriz
   de 2018 trae la clase 312142, las dos juntas).
5. **Base de las 6 industrias (6).** La tutora entiende que ya está corregida con el archivo nuevo
   y ofreció mandar uno con las 12 industrias. Alejandro le escribió el 16 dic porque las versiones
   que tenemos siguen con la diferencia de Hule.
6. **Estados (7 y 10).** Las entidades de mayor a menor hasta donde pesan 1 % o más; lo demás (las
   de menos de 1 % y las confidenciales) en «Resto de las entidades federativas» = total − suma de
   las que se muestran. La misma solución para los confidenciales y para los muchos decimales. Sin
   número fijo: «yo nunca hice seis». También mencionó pedir al área de Censos los porcentajes por
   correo, pero dijo que la mejor solución es el «Resto». Aplicado: rama `estados-resto-2026-12-16`.
7. **DENUE (8 y 9).** Lo que se publica es el DENUE, más actual (2026); los Censos sirven como
   referencia y comparación. Felipe tiene un programa en Python que baja el DENUE (unidades,
   personal y mapa); pedírselo. Dudoso, no es instrucción: si en las pp. 44 a 46 va el dato de
   2025 del DENUE, como su maqueta (Lázaro lo anotó como «entiendo»; Alejandro tiene pendiente
   recuperar su respuesta sobre la comparación histórica). Hoy esas páginas salen de los Censos
   2003-2023 (#157) y no se cambian hasta confirmarlo con ella.
8. **Servicios en la p. 78 (11).** Del 48-49 al 81, sin comercios, que van aparte. Confirma lo que
   ya hace el programa (#171).
9. **Organismos (12).** Se conservan los de las maquetas; los que faltan los agrega ella a mano
   (a veces es una decisión política: qué cámaras participan), también la cámara correcta que
   nombró en la reunión. En el programa: sin organismo, la oración de la Delimitación se omite y la
   consola avisa que va en la p. 2 (rama `word-organismo-omitir-2026-12-17`).
10. **EMIM por clase (13).** Usar las variaciones porcentuales que publica el INEGI, no calcularlas;
    la encuesta corrige cifras hacia atrás y la variación publicada ya trae el ajuste.
11. **Remuneraciones (15).** En pesos constantes, deflactadas con el INPC general. Producción y
    personal ocupado de la EMIM, siempre en índices. Su nota de «mejor índices» quedó descartada.
12. **Año de puestos y remuneraciones (16).** El último dato disponible de cada fuente. Cuentas
    Nacionales llega a 2025 y la EMIM complementa con lo mensual más reciente.
13. **INPC, precios y comercio exterior (14, 17 y 18): para enero.** Dejarlo preparado:
    - INPC: la Clasificación del consumo individual por finalidades (CCIF), mensual, a 3 dígitos
      (por ejemplo, «servicios de alimentos y bebidas» para restaurantes, «prendas de vestir» para
      textil y confección, calzado 3.2). Buscar cómo bajarla toda y luego identificar los
      genéricos de cada industria.
    - Comercio exterior: los cubos de la balanza comercial desde enero de 2023 (o 2024), por
      fracción arancelaria y NICO, con la tabla de correlación TIGIE–SCIAN para delimitar cada
      industria.
    - La tutora pidió buscar la API del INEGI para estas descargas. Queda por decidir en el
      equipo, porque hasta hoy el proyecto no usa la API.
14. **Pregunta 19 (clase 323120).** No se vio en la reunión.

**Pedido general:** dejar organizado lo que queda para enero (qué falta, en qué nos equivocamos y
qué sigue), para que Alejandro arranque con eso al regresar.

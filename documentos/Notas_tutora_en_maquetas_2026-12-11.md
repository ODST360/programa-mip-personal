# Notas escritas dentro de las maquetas de la tutora (11 dic 2026)

**Para qué sirve.** En la reunión del 11 dic 2026 la tutora aclaró que las anotaciones que traen
sus maquetas son personales y **no van al Word**. Este documento dice cuáles son, para que nadie las copie al reporte y para que quien
herede el Word sepa distinguirlas del texto que sí se reproduce.

**Qué se revisó.** Las diez maquetas de `prompts/referencias/maquetas_2026-12-09/` (ocho
revisadas y dos sin revisar). Ninguna trae comentarios de Word ni control de cambios: todas las
notas van **resaltadas en amarillo** dentro del texto (unas pocas en cian, verde o letra roja), por
eso se confunden con el reporte. Las páginas son aproximadas (se contaron por saltos de página).

**Quién las escribió.** No se sabe nota por nota: no son comentarios de Word ni van con
control de cambios, así que el archivo no guarda autor ni fecha de cada una. Solo consta quién
guardó cada maqueta por última vez: Eduardo (Automotriz, Cerveza, Construcción, Textil, Hule y
Juguete, de marzo a septiembre de 2026) y Natalia, la tutora (Calzado, Chocolate, Farmacéutica y
Cemento, de mayo a octubre de 2026). Varias notas van dirigidas a Felipe, Jorge o Eduardo. Por eso
ninguna se toma como instrucción para el programa; solo se registran para no copiarlas.

**Cómo se buscó.** Se leyó el XML de cada `.docx` y se listó todo texto con resaltado o con letra
de color; después se clasificó a mano en los tres grupos de abajo.

## 1. Notas personales (NO van al Word)

| Maqueta | Notas |
|---|---|
| Automotriz 25 | «SE VAN A HACER CAMBIOS DE LOS ESTADOS Y LAS PRECISIONES DE LOS ESTRATOS» · «Felipe este es nuevo texto» · «Felipe; esta es otra tabla» · «¿Felipe, esto cómo lo pondrías?» · «Felipe cuánto tiempo te llevaría hacer esta gráfica en combo?» · «Felipe: esto es nuevo» · «Falta poner el Mapa mental» · «Se debe eliminar esta tabla de los Impactos» · «2024 eliminar el año» · «Eliminar lo amarillo en paréntesis» |
| Cerveza 25 | «FALTA UNA TARJETA FELIPE» · «EN EL SISTEMA SE PUSO VALOR DE LA PRODUCCIÓN Y SE DEBE CAMBIAR AL ÍNDICE» · «Ya se cambiaron las gráficas y los textos con los nuevos datos NAQ» · «FELIPE OJO estos datos son los enviados por el área de los CE no son del DENUE…» · «DISCUTIR CON EDUARDO EN CHOCOLATE DICE VENTAS POR INTERNET» · «ESTA GRÁFICA SE SUSTITUYÓ POR LA CORRECTA» · «FIJO se está trabajando para hacer esta sección automatizada» · «FIJO se tiene que trabajar en esta gráfica…» · «¿ESTO SE QUEDA O SE QUITA?» |
| Chocolate 25 | «Jorge: Felipe si no tienes esta información nos la pides, por favor pones los porcentajes no valores absolutos.» · «En los combos dice Industria debe decir Chocolate y confitería» · «Cambiar:» · «AQUÍ ME QUEDÉ LUNES 27 DE JULIO DE 2026» |
| Construcción 25 | «ESTA TABLA SE VA A ACTUALIZAR EL 15 DE FEBRERO CON LOS DATOS DEL 2025» · «PENDIENTE DENUE» · «JORGE: ESTO LO HICIMOS DIFERENTE A COMO ESTÁ EN EL CHOCOLATE» · «FELIPE: EN EL BIE ESTÁ PUBLICADO ESTE ÍNDICE» · «Y LAS TASAS YA ESTÁN CORREGIDAS» |
| Farmacéutica 26 | «PENDIENTE DE REVISAR LOS DATOS ORIGINALES EN EL EXCEL (FALTA DE DATOS POR CONFIDENCIALIDAD)» · «PENDIENTE DE REVISAR LOS DATOS ORIGINALES» · «¿POR QUÉ SE CAMBIÓ DE DATOS ANUALES A DATOS MENSUALES? O ¿POR QUÉ AQUÍ NO SE USÓ EL ÍNDICE COMO LO HICIMOS EN LOS OTROS DOS DATOS DE LA EMIM (PRODUCCIÓN Y PERSONAL OCUPADO)?» |
| Hule 26 (sin revisar) | La misma pregunta de Farmacéutica sobre datos anuales o mensuales y el índice de la EMIM |
| Cemento 26 | «SUGIERO ELIMINAR» (junto a la nota de demanda final) · «SUGERENCIA: PONER AQUÍ MEJOR LOS ÍNDICES PORQUE LOS ABSOLUTOS YA ESTÁN EN LA GRÁFICA ANTERIOR» |
| Textil y Confección 26 | «PENDIENTE DENUE» |

Comprobado el 11 dic 2026: ninguna de estas notas aparece en el código del Word (`word/`,
`reporte_mip.py`) ni en `motores/`.

## 2. Texto del reporte resaltado (SÍ va al Word)

Aquí el resaltado solo marca que el texto es nuevo o que la cifra cambió:

- «Esta clase de actividad no tiene unidades económicas grandes.» (Calzado p. 47, Cemento p. 47,
  Hule p. 42). Ya se usa en `word/censos.py` como rasgo.
- «Porcentajes respecto al total de cada estrato» y «, por estrato de personal» (Automotriz,
  Chocolate). Ya se usan en `word/censos.py`.
- «En estos estudios, se utilizan de manera indistinta los términos de unidad económica y
  establecimiento.» (Automotriz p. 2). No está en el Word.
- Cifras en letra roja de Construcción (6.8, 5.5, 94.5…) y el 1.8 % de Farmacéutica: cifras
  actualizadas, no notas.
- «DENUE» suelto en la p. 20 de Calzado y Cemento (p. 18 de Hule, p. 15 de Farmacéutica): es la
  pregunta 8 de la reunión del 11 dic.
- Cerveza: «(Índice de volumen físico de la producción, base 2018=100)», «Miles Hectolitros»,
  «Principales proveedores de insumos: nacionales e importados», «Componentes del valor de la
  producción».
- Chocolate y Juguete: «datos anuales deflactados» de remuneraciones.

## 3. Ambiguas (piden algo sobre el texto del reporte; no se tocan)

| Maqueta | Qué dice | Qué hace hoy el programa | Quién |
|---|---|---|---|
| Cemento 26, p. 36 | «* La demanda final está integrada por…» + «SUGIERO ELIMINAR» | El Word la imprime (`reporte_mip.py`, `nota_pie(doc, NOTA_DF)`). Calzado, Textil, Farmacéutica, Construcción y Hule la conservan sin nota. | Preguntar a la tutora; no se toca mientras tanto |
| Juguete 26 (sin revisar) | «valor o del volumen», «tres de las cuatro clases» | Son dudas escritas dentro del texto. | Esperar a que la revise |

## Lo que confirman las notas

- **EMIM, producción y personal ocupado van en índice** (pregunta 11, p. 76). Farmacéutica y Hule:
  «el índice como lo hicimos en los otros dos datos de la EMIM (producción y personal ocupado)»;
  Cerveza: «se debe cambiar al índice (volumen físico, base 2018 = 100)». Coincide con lo que dijo
  la tutora en la reunión del 11 dic.
- **Remuneraciones de la p. 91** (pregunta 13): la sugerencia de Cemento es poner índices porque los
  absolutos ya están en la gráfica anterior; Chocolate y Juguete dicen «datos anuales deflactados».
  Queda abierta la duda, escrita en Farmacéutica y Hule, sobre datos anuales o mensuales.

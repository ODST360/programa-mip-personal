# Preguntas para la responsable del proyecto

3 de octubre de 2026 · Lázaro (EQUIPO WORD) y Alejandro (EQUIPO EXCEL)

El programa ya genera el capítulo de cadenas de valor (Matriz de Insumo-Producto) para 15
industrias y el de Censos Económicos para 6. Para seguir avanzando necesitamos su decisión
en los puntos de abajo. Van en orden de urgencia; cada uno trae un ejemplo con cifras de
los resultados actuales y, cuando la tenemos, nuestra propuesta.

## A. Urgentes

### 1. Demanda final cuando la inversión pesa mucho

Hoy la sección "Componentes de la demanda final" reparte la demanda final solo entre
consumo privado y de gobierno y exportaciones. Deja fuera la inversión (formación bruta de
capital fijo, FBKF) y la variación de existencias. En casi todas las industrias eso no
cambia nada, pero en tres sí:

| Industria | Consumo privado y de gobierno | Inversión (FBKF) | Variación de existencias | Exportaciones |
|---|---|---|---|---|
| Construcción | 0.8 % | 99.2 % | 0.0 % | 0.0 % |
| Autotransporte de carga | 58.6 % | 14.6 % | 0.0 % | 26.8 % |
| Automotriz | 18.5 % | 12.8 % | 0.7 % | 68.0 % |

Porcentajes de la demanda final, agregado de cada industria.

En Construcción el Word dice hoy que la demanda final "correspondió en su totalidad al
consumo privado y de gobierno", cuando casi toda es inversión. Es un error en un texto que
ya se genera.

Opciones:
- a) Mostrar siempre los cuatro componentes (ya están calculados en el Excel). Nada se
  descarta y la oración nombra los que pesen.
- b) Mantener consumo y exportaciones y agregar una nota con lo que queda fuera.
- c) Elegir los componentes con una regla por umbral (lo que hace el programa de la
  tutora). No la recomendamos: en Automotriz descarta un 21.8 % de inversión de la rama
  3361.

**Propuesta: a).**

### 2. Reglas para las ocho oraciones comparativas de Censos

En el capítulo de Censos, ocho oraciones comparan los tamaños de establecimiento o eligen
el dato mayor. Decidimos que las escriba el programa de Excel con reglas fijas, iguales
para todas las industrias, para que nadie tenga que redactarlas a mano. Hoy esas oraciones
salen como [PENDIENTE]. Necesitamos que apruebe o cambie estas reglas:

| Sección | Qué dice la oración | Regla que proponemos |
|---|---|---|
| Tamaño | En qué tamaños se concentran la producción y el personal | El tamaño con mayor porcentaje de producción bruta y el de mayor personal ocupado, con su cifra |
| Uso de tecnología digital | Cómo cambia según el tamaño | "Aumenta con el tamaño" si cada tamaño es mayor o igual que el anterior; "disminuye" si es al revés; si no, el tamaño más alto y el más bajo con su cifra |
| Tipo de tecnología | La más utilizada | La primera de la tabla y su porcentaje; si la segunda está a menos de 1 punto, se nombran las dos |
| Ventas por internet | Qué tamaños venden más por internet | Igual que tecnología digital |
| Financiamiento | Cómo cambia según el tamaño | Igual que tecnología digital |
| Fuentes de financiamiento | Las principales | Las dos primeras de la tabla con su porcentaje |
| Personal por sexo y tamaño | Dónde participan más las mujeres | El tamaño con mayor y con menor participación de mujeres, con su cifra |
| Personal con discapacidad | Cómo cambia según el tamaño | Igual que tecnología digital |

Dos preguntas más sobre estas reglas:
- ¿Diferencias menores a 1 punto porcentual se tratan como iguales?
- ¿Se compara por los cuatro tamaños (micro, pequeña, mediana y grande) o por los seis
  estratos de personal ocupado?

### 3. Código rector de la industria

Hoy, cuando una industria está formada por varias clases, el programa las suma. La tutora
usa el código de nivel superior cuando existe en la Matriz ("código rector") y trata las
clases como desglose. Comprobamos que el total coincide exactamente en estas industrias:

| Industria | Clases o ramas que hoy se suman | Código rector |
|---|---|---|
| Calzado | 5 clases 3162xx | Rama 3162 |
| Cemento | 5 clases 3273xx | Rama 3273 |
| Hule | 4 clases 3262xx | Rama 3262 |
| Farmacéutica | 325411 y 325412 | Rama 3254 |
| Restaurantes | 7223, 7224 y 7225 | Subsector 722 |
| Mensajería | 4921 y 4922 | Subsector 492 |
| Construcción | 236, 237 y 238 | Sector 23 |

Las cifras de la industria no cambian. Lo que cambia es la lista de los diez principales
proveedores y clientes, que pasa a leerse al nivel del código rector. Alejandro le llevará
las tablas de antes y después. **Necesitamos su visto bueno antes de cambiarlas.**

## B. Para decidir pronto

### 4. Nombres de las industrias en el texto

Decidimos usar un nombre fijo por industria en lugar del que se arma hoy a partir del
archivo ("la industria Calzado"). Proponemos esta lista; corríjala donde haga falta:

| Industria | Nombre propuesto |
|---|---|
| Automotriz | la industria automotriz |
| Autotransporte de carga | el autotransporte de carga general |
| Calzado | la industria del calzado |
| Cemento | la industria del cemento y productos de concreto |
| Cerveza | la industria de la cerveza |
| Chocolate y confitería | la industria del chocolate y la confitería |
| Construcción | la industria de la construcción |
| Farmacéutica | la industria farmacéutica |
| Hule | la industria del hule |
| Juguetes | la industria del juguete |
| Lavanderías | los servicios de lavandería y tintorería |
| Mensajería | los servicios de mensajería y paquetería |
| Química | la industria química |
| Restaurantes | los servicios de preparación de alimentos y bebidas |
| Textil y confección | la industria textil y de la confección |

### 5. Páginas por unidad SCIAN

Hoy el Word presenta solo el agregado de la industria. La tutora agrega, después del
agregado, una página por cada rama o clase en proveedores, origen y clientes. ¿Lo quiere?

Si sí, el documento crece tres páginas por unidad. Por ejemplo, Química tiene 15 clases (45
páginas más), Calzado y Cemento tienen 5 (15 más cada una), Hule 4 y Automotriz,
Construcción, Restaurantes y Textil 3. Una alternativa es hacerlo solo en las industrias
con pocas unidades.

### 6. Orden de los tres proveedores destacados (sección de integración nacional)

Hoy se citan en el orden de la tabla, es decir, por valor de compra. Antes iban de mayor a
menor contenido nacional. Los proveedores y las cifras son los mismos; solo cambia el
orden. En Cerveza, hoy: envases de vidrio (93.4 %), envases metálicos (90.0 %) y cebada
(100.0 %). ¿Prefiere el orden por contenido nacional?

### 7. Tabla de tamaños fuera de la manufactura

La tabla de rangos de tamaño (micro hasta 10 personas, pequeñas de 11 a 50, medianas de 51
a 250 y grandes de 251 y más) es la de la industria manufacturera. Para comercio y
servicios el acuerdo del Diario Oficial de 2009 usa otros cortes. Cuando haya industrias de
servicios con Censos (Restaurantes, Lavanderías), ¿se usa la misma tabla, se ajusta por
sector o se omite?

## C. Pendientes anteriores que siguen abiertos

8. **Definición del consumo.** Cambiamos el rótulo a "consumo privado y de gobierno",
   porque la cifra incluye los dos. La definición de la sección de demanda final quedó así:
   "El consumo privado y de gobierno comprende el gasto en bienes y servicios de consumo
   final que realizan las familias y el gobierno". ¿Está de acuerdo? Y en la sección de
   destino de la producción, la maqueta dice que la demanda final va "directamente al
   consumidor", aunque también incluye exportaciones e inversión. ¿Se ajusta?
9. **Mapa de la maqueta de cerveza.** El mapa dice Consumo privado 43.8 % y Exportaciones
   56.3 %, pero el texto y la gráfica dicen 41.7 % y 58.3 %. El programa usa 41.7 y 58.3.
   ¿Es correcto?
10. **Mapa de encadenamientos.** ¿Le sirve el esquema de tres columnas que dibuja el
    programa, o prefiere su propia ilustración?
11. **Clientes.** La maqueta muestra 14 clientes más el resto; el programa muestra 10.
    ¿Cuál se queda?
12. **Gráficas y colores.** ¿Le parece bien el aspecto actual de las gráficas y la paleta?
13. **Nota metodológica y nombre del archivo.** ¿Agregamos una página final de nota
    metodológica y fuente? El archivo Word se llama hoy "…_Reporte_graficas_estilo_Automotriz";
    ¿lo renombramos?
14. **Base de Censos de seis industrias.** Juguete, Tequila, Mezcal, Lavanderías, Hule y
    Restaurantes siguen sin capítulo de Censos porque su base trae errores: columnas Sí/No
    idénticas en tecnología digital, ventas por internet al parecer invertidas y montos que
    parecen venir en miles de pesos aunque el encabezado dice millones. ¿Hay una versión
    corregida?

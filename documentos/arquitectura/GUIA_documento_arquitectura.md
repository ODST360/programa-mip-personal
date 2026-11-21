# Guía común para el documento de arquitectura del equipo

Versión 1, 18 nov 2026. Acuerdo Lázaro–Alejandro (reunión del 18 nov 2026; PLAN_EQUIPO.md,
sección 6.5). Encargo de la tutora: el equipo hace su propio documento de arquitectura y de
revisiones, de forma crítica; no se copia el de ella.

Esta guía fija **el índice, los criterios y las reglas de evidencia**, no las conclusiones.
Cada quien escribe su documento con su propia IA, sin ver el del otro; después se comparan
y el equipo arma el documento definitivo.

## 1. Reglas del ejercicio

1. **Independencia.** Cada documento se escribe sin leer el del otro ni su borrador. Se
   suben al repositorio hasta que los dos estén terminados (sección 6).
2. **Se parte del programa, no del documento de la tutora.** Primero se describe lo que el
   programa hace hoy (código, `PLAN_EQUIPO.md`, prompts 01 a 07, corridas); después se
   evalúa cada regla de la tutora contra eso.
3. **Toda afirmación lleva evidencia.** "Lo hacemos" o "no lo hacemos" se respalda con al
   menos una de: archivo y función (`motores/generar_indicadores_SELECTOR.py`,
   `verificar_ce`), sección del plan o de un prompt, o una corrida con su resultado. Lo que
   no se pudo comprobar se escribe como **"sin verificar"**.
4. **Se distingue lo que existe de lo que se propone.** Cada apartado separa "Hoy" de
   "Propuesta".
5. **Cada dictamen lleva su razón**: económica (qué cifra o qué lectura protege) o técnica
   (qué falla evita, cuánto cuesta mantenerlo para un equipo de dos personas).
6. **Mismo punto de partida.** Los dos revisan el mismo commit de `main` (el que quede
   al cerrar 9.54: PR pendientes fusionados, base nueva de la industria gráfica ya en
   `datos/` y corrida completa) y lo anotan en la ficha.

## 2. Índice obligatorio

Los dos documentos llevan estas secciones, con estos números, aunque alguna quede corta.

0. **Ficha.** Autor, IA usada, fecha, commit de `main` revisado, documentos de la tutora
   revisados (Arquitectura v4.3 y CCR-1.2).
1. **Propósito y alcance.** Qué produce el sistema, para quién y qué NO hace.
2. **El sistema como sistema (teoría de sistemas).** Marco con fuentes citadas y su
   aplicación al programa: entorno, frontera, entradas, subsistemas y procesos, salidas,
   control y retroalimentación, y cómo se adapta cuando cambia el entorno (por ejemplo,
   cuando el INEGI publica un tema con otro desglose). Diagrama.
3. **Arquitectura actual.** Etapas, programas, módulos y carpetas; dueño de cada pieza;
   flujo de los datos de la fuente al producto. Diagrama.
4. **Contratos entre etapas.** Entrada (bases), resultados (Excel), presentación (Word,
   CSV): qué fija cada contrato y cómo se comprueba.
5. **Calidad y trazabilidad del dato.** Estados del dato y sus marcas, origen de cada
   cifra, cifras derivadas y cómo se señalan.
6. **Verificación, pruebas y auditoría.** Qué se comprueba hoy y en qué momento; qué no.
   Incluye la revisión desde la consola de Windows (CMD; tutora, 18 nov 2026): qué
   revisiones se pueden correr hoy con un comando, qué dice cada una y cuáles convendría
   agregar.
7. **Revisión crítica de los documentos de la tutora.** Tabla de la sección 3 de esta guía,
   un renglón por regla.
8. **Riesgos y debilidades del programa actual**, encontrados sin partir de la tutora.
9. **Propuesta.** Arquitectura objetivo y hoja de ruta por pasos, con prioridad y costo.
10. **Decisiones abiertas** para el equipo y para la tutora.
11. **Anexo de evidencia.** Archivos, funciones, corridas y commits citados.

## 3. Tabla de revisión crítica (sección 7 de cada documento)

Un renglón por cada regla o apartado de los documentos de la tutora. Lista mínima:

- Arquitectura v4.3: 1 propósito y productos; 2 DA-16 (cálculo y validación únicos); 3
  motor y arquitectura modular; 4.1 contrato de entrada; 4.2 contrato común de resultados;
  4.3 CCR-1.2; 5 calendarios oficiales y registro maestro; 6 ACT-01 (comparación histórica);
  7 matriz de dependencias y actualización selectiva; 8 OBS-01 (diagrama de dependencias);
  9 OBS-02 (registro de errores); 10 observabilidad con DA-16 y ACT-01; 11 protección,
  pruebas y autorización; 12 hoja de ruta; 13 registro de decisiones.
- CCR-1.2: 2 identidad y granularidad; 3 los seis bloques del registro; 4 estados; 5
  confidencialidad y comparabilidad; 6 cálculos y dependencias; 7 versionamiento; 8
  catálogos; 9 reglas de aceptación y bloqueo; 10 pruebas de aceptación por fuente.

| Regla | Qué pide (una frase) | ¿Lo hacemos hoy? | Evidencia | Dictamen | Razón | Costo | Prioridad |
|---|---|---|---|---|---|---|---|
| | | Sí / Parcial / No | archivo, función, sección o corrida | ver abajo | económica o técnica | bajo / medio / alto | alta / media / baja |

Dictámenes (uno por renglón):

- **Adoptar:** se toma tal cual.
- **Adaptar:** la idea sirve, pero se cambia para este programa; decir qué se cambia y por qué.
- **Ya cubierto:** el programa ya lo hace de otra forma; citar dónde.
- **Diferir:** sirve, pero no ahora; decir qué tendría que pasar para hacerlo.
- **Descartar:** no sirve aquí; decir por qué (no aplica, cuesta más de lo que protege,
  contradice un acuerdo vigente).

## 4. Instrucciones de arranque para la IA (igual para los dos)

Pegar al inicio de la conversación con la IA, completando los corchetes:

> Vas a ayudarme a escribir mi documento de arquitectura del programa de este repositorio.
> Sigue `documentos/arquitectura/GUIA_documento_arquitectura.md`: su índice, su tabla y sus
> reglas de evidencia. Revisa el commit [commit de main] y los documentos de la tutora
> [ruta de Arquitectura v4.3 y CCR-1.2]. Primero describe lo que el programa hace hoy con
> evidencia (archivo y función, sección del plan o corrida); después evalúa cada regla de la
> tutora contra eso, de forma crítica, con dictamen y razón. No copies su texto. No leas
> documentos de arquitectura de otros miembros del equipo. Marca "sin verificar" lo que no
> puedas comprobar. Escribe en español, para quien no programa.

## 5. Auditoría cruzada (acuerdo del 18 nov; PLAN 9.55)

- **Sobre `main` ya estabilizado** (después de 9.54), no sobre ramas.
- **Cada quien audita el lado del otro:** Lázaro audita el motor (`ejecutar.py`,
  `motores/`, `generar_base_limpia.py`) y las series; Alejandro audita el revisor
  (`revisar_variables_ce.py`), el Word (`reporte_mip.py`, `word/`) y `exportar_csv.py`.
- **Método:** recalcular desde la fuente con un lector propio y comparar celda por celda
  (prompt 04; antecedentes: auditoría MIP del 17 sep 2026 y recálculo de la industria
  gráfica del 17 nov 2026). No se versiona un programa de auditoría (decisión del 18 sep).
- **Prioridad:** lo más reciente (cero falso, marcas, "0 a 10", "Hasta 5", orden del 09) y
  los casos raros (Hule 326212, Cemento, industria integrada Tequila y Mezcal).
- **Resultado:** hallazgos en `PLAN_EQUIPO.md` (9.55) y en la sección 6 de cada documento.

## 6. Comparación y documento definitivo

1. Cuando los dos terminen, se suben a `documentos/arquitectura/` como
   `Arquitectura_Lazaro.md` y `Arquitectura_Alejandro.md`.
2. Se arma una tabla con los dos dictámenes por regla: donde coinciden, pasa al definitivo;
   donde difieren, se discute con la evidencia de cada uno y se anota la decisión y su razón.
3. El documento definitivo (`Arquitectura_Equipo.md`, y su versión en Word para la tutora)
   sigue el mismo índice; su sección 10 lleva lo que el equipo no pudo decidir.
4. "CMD" (PLAN 9.57, resuelto): es la consola de Windows; va en la sección 6 del índice.

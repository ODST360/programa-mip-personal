# pruebas/ — scripts de comprobación, fuera del programa

Aquí viven dos scripts que **no forman parte del programa**. El proyecto sigue
siendo dos pasos y nada más:

    python3 ejecutar.py      cálculos + Excel
    python3 reporte_mip.py   reporte Word

Nada de esta carpeta se ejecuta solo, nada escribe archivos y nada viaja en la
entrega: `empaquetar.py` arma el ZIP con una lista fija de archivos de raíz y de
carpetas, y `pruebas/` no está en ninguna de las dos.

## Qué hay aquí y de dónde salió

| Archivo | Autor | Fecha | Para qué se escribió |
|---|---|---|---|
| `probar_comparativos.py` | Alejandro Acosta | 2026-09-11 | Averiguar qué sectores SCIAN forman cada agregado del bloque B de Comparativos, comparando contra `prompts/referencias/Componentes_VBP_Cerv.xlsx` |
| `prueba_bloque_a.py` | Alejandro Acosta | 2026-09-17 | Comprobar el bloque A de Comparativos contra la maqueta y la regla de celda vacía |

Los dos nacieron como scripts de un solo uso, mientras se resolvía el pendiente
9.3 de `PLAN_EQUIPO.md` (qué sectores forman "Servicios", "Comercios",
"Industrias manufactureras" y "Economía nacional"). Sus propios encabezados
decían que no debían subirse al repositorio, pero se fueron pegados a los
commits del trabajo bueno y quedaron sueltos en la raíz. El 24 de septiembre de
2026 se movieron aquí para que la raíz vuelva a tener solo los dos programas.
Al moverlos solo se corrigió la ruta a la raíz del proyecto y la línea de uso;
su lógica no se tocó.

## Cómo se corren

Desde la raíz del proyecto:

    python3 pruebas/prueba_bloque_a.py
    python3 pruebas/probar_comparativos.py

## Qué dan hoy (comprobado el 24 de septiembre de 2026)

- `prueba_bloque_a.py`: **5 de 5 filas coinciden** con la maqueta y la regla de
  celda vacía funciona. Sigue alineado con el motor.
- `probar_comparativos.py`: **4 de 5**, marca "Servicios" como NO. **Esto no
  significa que el motor esté mal.** El script trae su propia copia de las
  agrupaciones, distinta de la del motor:

  | | Servicios |
  |---|---|
  | `motores/comparativos.py` | 48, 51 a 81 y 93; **sin** el 22 |
  | `pruebas/probar_comparativos.py` | **con** el 22 y **sin** el 93 |

  La auditoría independiente del 17 de septiembre (pendiente 9.15 del plan)
  demostró que la agrupación del motor reproduce exacto la maqueta y
  `Componentes_VBP_Cerv.xlsx`, y que la del script no. Es decir: **la copia del
  script quedó obsoleta**. Quien lo corra sin leer esto puede creer que hay que
  "arreglar" el motor, y sería al revés.

## Pendiente

Decidir con el EQUIPO EXCEL, dueño de estos archivos, si:

1. se borran, porque la pregunta que respondían ya está cerrada; o
2. se conservan como comprobación, y entonces hay que quitarles las constantes
   duplicadas para que importen las del motor y no puedan volver a contradecirlo.

Mientras tanto quedan aquí, apartados y documentados.

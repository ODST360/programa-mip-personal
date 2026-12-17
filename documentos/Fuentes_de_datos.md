# De dónde sale cada dato del reporte (fuentes, enlaces y actualización)

Para quien reciba el proyecto: qué fuente del INEGI alimenta cada parte del Word, dónde se
consigue, si el programa la baja solo o hay que bajarla a mano, y cada cuándo cambia. Lo pidió la
tutora en la reunión del 11 de diciembre de 2026 (sección I de `Preguntas_tutora_2026-11-24.md`).

- **El paso a paso** para bajar cada base de series está en `datos/series/comunes/INSTRUCCIONES.md`
  (el programa muestra esa misma tarjeta en pantalla cuando falta un archivo).
- **El origen de cada cifra** (archivo, hoja, columna, fórmula) está en los prompts de cada etapa:
  `prompts/01` (MIP), `prompts/05` (Censos), `prompts/07` (series) y `prompts/03` (Word).
- **Automático** = el programa trae las cifras nuevas cada vez que corre (consulta guardada IQY o
  descarga pública), sin token ni registro. **Manual** = alguien descarga el archivo y lo deja en
  la carpeta indicada.

## 1. Tabla por parte del Word

| Parte del Word (maqueta de Calzado) | Fuente exacta | Dónde se consigue | Cómo llega al programa | Cada cuándo cambia |
|---|---|---|---|---|
| Cadenas de valor: proveedores, origen nacional e importado, valor agregado, demanda y clientes (pp. 21 a 43) | Matriz de Insumo-Producto 2018 (Sistema de Cuentas Nacionales de México) | https://www.inegi.org.mx/programas/mip/2018/ | **Manual**, una vez: `datos/MIP18Completa.xlsx` | Cada cinco años (nueva matriz) |
| Tamaño, tecnología, internet, financiamiento, informalidad, sexo y discapacidad por estrato (pp. 47 a 89); importancia de las clases (p. 3) | Censos Económicos 2024, tabulados temáticos y base de variables de la tutora | https://www.inegi.org.mx/programas/ce/2024/ (pestaña Tabulados) | **Manual**: bases `datos/VariablesCE_*.xlsx` que arma el equipo (`generar_base_limpia.py`, `generar_libro_ce.py`) | Cada cinco años (próximo censo, 2029) |
| La industria en los estados (pp. 8 a 20); unidades económicas 2003 a 2023 (pp. 44 a 46); mujeres en la industria y en la economía (pp. 78 a 81) | Censos Económicos 2004 a 2024, Conjunto de Datos Abiertos (un archivo por entidad y uno nacional) | https://www.inegi.org.mx/programas/ce/2024/ (pestaña Datos abiertos); la dirección de descarga está en `herramientas/datos_abiertos_ce.txt` | **Automático**: `herramientas/bajar_datos_abiertos_ce.py` los baja fuera del repositorio; `motores/estados_ce.py --datos <carpeta>` arma el libro | Cada cinco años |
| PIB trimestral de la industria (p. 4) y participación en las manufacturas o en la economía total (p. 6) | Sistema de Cuentas Nacionales de México: PIB trimestral base 2018, a precios de 2018 y a precios corrientes | Banco de Indicadores: https://www.inegi.org.mx/app/indicadores/ | **Automático** (IQY): `datos/series/comunes/S1_S2_*.iqy` y `S2_*corrientes*.iqy` | Trimestral (unos 55 días después del trimestre) |
| Lugar de la industria entre las ramas manufactureras (p. 7) | SCNM, Cuentas de bienes y servicios: valor agregado bruto por rama, a precios corrientes | Banco de Indicadores | **Automático** (IQY): `S3_vab_anual_ramas_corrientes.iqy` | Anual |
| Puestos de trabajo (p. 75) | SCNM, Cuentas de bienes y servicios, insumos de mano de obra: puestos dependientes y no dependientes | Banco de Indicadores | **Automático** (IQY): `S7_puestos_*.iqy` | Anual (el año nuevo sale hacia septiembre u octubre; el último es preliminar) |
| Remuneración media anual (p. 90) | SCNM: remuneración media anual por puesto, deflactada con el INPC general | Banco de Indicadores (y el INPC, abajo) | **Automático** (IQY): `S8_remuneracion_media_*.iqy` | Anual |
| Producción (p. 5) y personal ocupado (p. 76) | Encuesta Mensual de la Industria Manufacturera (EMIM), índices base 2018 = 100, con sus variaciones | Tabulados de la EMIM: https://www.inegi.org.mx/programas/emim/2018/ | **Manual**: `datos/series/comunes/EMIM_indices_*.xlsx` (el INEGI no ofrece consulta guardada para la EMIM por clase) | **Mensual**: es lo único que hay que renovar a mano cada mes |
| Remuneraciones medias mensuales (p. 91) | EMIM, valores absolutos del personal dependiente, deflactados con el INPC general | Tabulados de la EMIM (misma página) | **Manual**: `datos/series/comunes/EMIM_dependiente_*.xlsx` | Mensual |
| Precios al consumidor (pp. 92 y 93) | Índice Nacional de Precios al Consumidor (INPC), general y genérico de la industria, base segunda quincena de julio de 2018 | Índices de precios: https://www.inegi.org.mx/app/indicesdeprecios/ | **Automático** (IQY): `S9_inpc_*.iqy` | Mensual |
| Precios al productor (pp. 94 y 95) | Índice Nacional de Precios Productor (INPP), general, rama y clases | Índices de precios (misma página) | **Automático** (IQY): `S10_inpp_*.iqy` | Mensual |
| Delimitación y clasificadores (pp. 2 y 97) | Planeación de las 17 industrias de la tutora y el SCIAN 2023 | `datos/Planeacion_17_Industrias_para Python.xlsx`; catálogo `motores/catalogo_industrias.py` | **Manual** (lo decide la tutora) | Cuando se agrega una industria |
| Organismo con el que se acordó la industria (p. 2) | Maqueta revisada de cada industria | `prompts/referencias/maquetas_2026-12-09/` → `word/textos_industria.py` | **Manual** (lo da la tutora; a veces es una decisión política) | Por industria |

## 2. Lo único manual cada mes

La **EMIM** (pp. 5, 76 y 91). Cada mes, cuando el INEGI publica el nuevo mes, se bajan de nuevo
los dos tabulados (`EMIM_indices_*.xlsx` y `EMIM_dependiente_*.xlsx`) y se dejan en
`datos/series/comunes/` con la fecha en el nombre; el programa toma el más reciente. Cómo se baja:
`datos/series/comunes/INSTRUCCIONES.md`, sección EMIM.

Todo lo demás de series lo trae el programa solo al correr `python3 ejecutar_series.py`. Si el
INEGI no responde, usa la última copia CSV fechada que guardó en la misma carpeta.

## 3. Pendiente para enero de 2027 (respuestas de la tutora del 16 dic, sección J)

| Qué | Fuente | Estado |
|---|---|---|
| Directorio por estado (p. 20) | DENUE: https://www.inegi.org.mx/app/mapa/denue/ | La tutora indicó usar el DENUE (más actual). Felipe tiene un programa en Python que lo baja; falta pedírselo e integrarlo |
| Unidades económicas de 2025 (pp. 44 a 46) | DENUE: https://www.inegi.org.mx/app/mapa/denue/ | Por confirmar con la Lic. (sección J, punto 7): hoy salen de los Censos 2003 a 2023 y no se cambian hasta confirmarlo |
| Genérico del INPC de cada industria | INPC por la Clasificación del consumo individual por finalidades (CCIF), mensual, a 3 dígitos | Por automatizar: bajar la clasificación completa e identificar los genéricos de cada industria |
| Comercio exterior (p. 96) | Balanza comercial de mercancías de México (cubos por fracción arancelaria y NICO, desde enero de 2023) y la tabla de correlación TIGIE–SCIAN | Por hacer; dirección exacta de los cubos por documentar al empezar |
| Uso de la API del INEGI | — | La tutora pidió buscarla para el INPC y comercio exterior; hasta hoy el proyecto no la usa (solo descargas públicas sin registro). Lo decide el equipo |

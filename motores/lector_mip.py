# -*- coding: utf-8 -*-
"""
LECTOR DE LA MATRIZ INSUMO-PRODUCTO (biblioteca interna)
=========================================================
Este archivo NO se ejecuta solo: lo importa motores/mip_por_industria.py, que
a su vez es llamado por ejecutar.py (único punto de entrada del proyecto).

QUÉ RESUELVE
    Leer una hoja de datos/MIP18Completa.xlsx sin asumir NUNCA posiciones fijas
    de fila o columna: detecta por contenido la fila de encabezados, la columna
    de conceptos, las columnas por código SCIAN y el cierre contable de la hoja.
    Así el programa sigue funcionando aunque el archivo del INEGI cambie de
    diseño (las hojas Total traen una columna índice extra que las otras no).

QUÉ EXPONE
    MIPMatrix(path, hoja)   lector de una hoja de la MIP. Métodos principales:
        column_for(code)      columna del código SCIAN (empata por prefijo)
        denominador(code)     valor del cierre contable de esa columna
        valor_proveedor(p, c) celda proveedor x consumidor
        insumos(code)         ranking de proveedores de esa unidad
        agregados_fila(code)  DI, DF y sus componentes (CP, CG, P.51b, P.52, P.6)
        clientes(code)        a quién le vende esa unidad
        fila_de(code)         fila del código en el bloque de demanda intermedia
        resumen()             una línea con lo detectado (informativo; hoy no lo llama nadie)
    es_comercio(cod)        regla de comercio: sectores SCIAN 43 (mayoreo) y 46
                            (menudeo), identificados por código, nunca por
                            posición. mip_por_industria.py la usa para excluir
                            el comercio del ranking y del denominador.

CIERRES CONTABLES QUE DETECTA
    UETONI (matriz Total) | UON (Doméstica) | UOIET (Importada).
    Está prohibido usar filas posteriores al cierre: la detección se corta ahí.

IDENTIDADES VERIFICADAS EN LOS DATOS
  Matriz Total (834 clases, tolerancia 0.01)
    UTPB = DI + DF               se cumple en las 834 clases
    DF   = suma de componentes   se cumple en las 834 clases
    Total = Nacional + Importado se cumple proveedor por proveedor
    OJO: P.7 (importaciones) viene con signo NEGATIVO, ya neteado en DF; por eso
    la composición porcentual se calcula sobre "DF ajustada" = DF - P.7.
  Matrices Doméstica (comprobado el 2026-10-20, tolerancia 0.01, PLAN_EQUIPO 9.22 m;
  DomésticaSector/Subsector/Rama/Clase: 20/78/263/834 filas, todas las filas)
    UPPB = DI + DF
    DF   = suma de componentes (CP, CG, P.51b, P.52, P.6, YA0)
    DI   = suma del bloque de columnas SCIAN
    UPPB = DI + CP + CG + P.51b + P.52 + P.6   (la suma que usa Demandas)
    Confirman que las dos columnas que siguen a Concepto, leídas por posición
    (ver _detectar, paso 3), son UPPB y el total de DI en las cuatro hojas.
"""

import os
import re

import openpyxl


# =============================================================================
# REGLA DE COMERCIO
# =============================================================================

def es_comercio(cod):
    """Comercio en cualquier nivel SCIAN: sectores 43 (mayoreo) y 46 (menudeo)."""
    c = str(cod).strip()
    return c[:2] in ("43", "46")


# =============================================================================
# LECTOR DE LA MIP (detección dinámica)
# =============================================================================

# Acepta códigos SCIAN de 2 a 6 dígitos: sector (2), subsector (3), rama (4), clase (6)
_SCIAN_RE = re.compile(r"^\s*(\d{2,6})\s*-")


def _norm(x):
    return str(x).strip() if x is not None else ""


def scian_code(x):
    m = _SCIAN_RE.match(_norm(x))
    return m.group(1) if m else None


def _limpia_nombre(x):
    return _SCIAN_RE.sub("", _norm(x)).strip(" -")


class MIPMatrix:
    """Hoja 'Tabulado' de la MIP con estructura detectada dinamicamente.

    Absorbe las diferencias reales entre los tres archivos de INEGI:
      - La matriz Total trae una columna extra de indice; las otras dos no.
        Por eso la columna 'Concepto' se BUSCA, nunca se asume.
      - Sigla del denominador: UTPB (Total) / UPPB (Domestica) / UIPB (Importada).
      - Fila de cierre: UETONI / UON / UOIET.
    Indices internos 0-based.
    """

    def __init__(self, path, hoja="Tabulado"):
        self.path = path
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if hoja not in wb.sheetnames:
            hoja = wb.sheetnames[0]
        ws = wb[hoja]
        self.grid = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        self._detectar()

    # ------------------------------------------------------------------
    def _detectar(self):
        g = self.grid

        # 1) Fila de encabezado = primera que contiene la celda "Concepto".
        self.hdr_row = self.concept_col = None
        for i, row in enumerate(g[:20]):
            for j, c in enumerate(row):
                if _norm(c).lower() == "concepto":
                    self.hdr_row, self.concept_col = i, j
                    break
            if self.hdr_row is not None:
                break
        if self.hdr_row is None:
            raise ValueError(f"No se encontro la fila 'Concepto' en {self.path}")

        # 2) Fila siguiente = codigos SCIAN de cada columna.
        self.code_row = self.hdr_row + 1

        # 3) Columnas clave, relativas a Concepto (PLAN_EQUIPO 9.22 m).
        # denom_col y di_total_col se leen POR POSICIÓN (Concepto+1 y
        # Concepto+2), no por su encabezado. Solo DomésticaClase trae los
        # rótulos "UPPB - ..." y "DI - ..." en la fila de códigos ("Concepto"
        # aparece en sus dos filas de encabezado); DomésticaRama y las demás
        # hojas los traen en la fila Concepto. Por eso en DomésticaClase
        # denom_label queda vacío y denom_sigla cae a "UTPB": son informativos,
        # ningún cálculo los usa. Que la posición es la correcta lo comprueban
        # las identidades de las hojas Doméstica (docstring del módulo).
        # Salvaguarda en cada corrida: el bloque B de Demandas (DI y DF sobre
        # UPPB) debe cerrar en 100 y verificar_excel avisa si se aleja más de
        # 0.1; si estas columnas se movieran, dejaría de cerrar. El bloque A no
        # sirve de control: su base es DI + CP + CG + P.6 y suma 100 por
        # construcción.
        self.denom_col = self.concept_col + 1
        self.di_total_col = self.concept_col + 2
        self.first_scian_col = self.concept_col + 3
        self.denom_label = _norm(g[self.hdr_row][self.denom_col])
        self.denom_sigla = self.denom_label.split("-")[0].strip() or "UTPB"

        # 4) Bloque contiguo de columnas SCIAN (demandantes).
        j = self.first_scian_col
        fila_cod = g[self.code_row]
        while j < len(fila_cod) and scian_code(fila_cod[j]):
            j += 1
        self.last_scian_col = j - 1

        self.col_by_code = {}
        for k in range(self.first_scian_col, self.last_scian_col + 1):
            cod = scian_code(fila_cod[k])
            if cod:
                self.col_by_code.setdefault(cod, k)

        # 5) Bloque de Demanda Final (rotulado "DA - Demanda agregada").
        # La detección reconoce solo el rótulo exacto "Total". En DomésticaRama
        # y DomésticaClase el total de DF viene rotulado "a Total":
        # df_total_col queda en None, agregados_fila devuelve 0.0 para "df" y
        # "a Total" entra en df_components como un componente más. No altera
        # cifras: ningún cálculo lee ag["df"] (Demandas suma la DF desde sus
        # componentes) y componentes_df de mip_por_industria.py no toma ese
        # "Total".
        self.df_total_col = None
        self.df_components = []          # [(sigla, etiqueta, col), ...]
        for k in range(j, len(fila_cod)):
            lbl = _norm(fila_cod[k])
            if not lbl:
                continue
            if self.df_total_col is None and lbl.lower() == "total":
                self.df_total_col = k
            else:
                sigla = re.sub(r"^[ab]\s+", "", lbl.split("-")[0]).strip()
                self.df_components.append((sigla, lbl, k))

        # 6) Filas SCIAN (proveedores) y fila de cierre contable.
        self.first_data_row = self.last_data_row = None
        self.closure_row = self.closure_label = None
        for i in range(self.hdr_row + 2, len(g)):
            v = g[i][self.concept_col]
            if scian_code(v):
                if self.first_data_row is None:
                    self.first_data_row = i
                self.last_data_row = i
            elif self.last_data_row is not None and self.closure_row is None and _norm(v):
                self.closure_row = i
                self.closure_label = _norm(v)
                break
        if self.closure_row is None:
            raise ValueError(f"No se detecto cierre (UETONI/UON/UOIET) en {self.path}")
        self.closure_sigla = self.closure_label.split("-")[0].strip()

        self.row_by_code = {}
        for i in range(self.first_data_row, self.last_data_row + 1):
            cod = scian_code(g[i][self.concept_col])
            if cod:
                self.row_by_code.setdefault(cod, i)

    # ------------------------------------------------------------------
    # Lectura VERTICAL: la clase como consumidora (sus insumos / proveedores)
    # ------------------------------------------------------------------
    def column_for(self, code):
        if code not in self.col_by_code:
            raise KeyError(f"Clase {code} no existe como columna en {self.path}")
        return self.col_by_code[code]

    def denominador(self, code):
        """Valor de la fila de cierre en la columna de la clase."""
        return self.grid[self.closure_row][self.column_for(code)]

    def valor_proveedor(self, cod_prov, code):
        """Valor de un proveedor concreto; None si no existe el desglose en la matriz."""
        r = self.row_by_code.get(cod_prov)
        if r is None:
            return None
        v = self.grid[r][self.column_for(code)]
        return float(v) if isinstance(v, (int, float)) else None

    def insumos(self, code, incluir_ceros=False):
        """[(codigo, denominacion, valor), ...] en orden original de la matriz."""
        col = self.column_for(code)
        out = []
        for i in range(self.first_data_row, self.last_data_row + 1):
            cod = scian_code(self.grid[i][self.concept_col])
            if not cod:
                continue
            val = self.grid[i][col]
            val = float(val) if isinstance(val, (int, float)) else 0.0
            if incluir_ceros or val != 0:
                out.append((cod, _limpia_nombre(self.grid[i][self.concept_col]), val))
        return out

    # ------------------------------------------------------------------
    # Lectura HORIZONTAL: la clase como proveedora (sus clientes / demanda)
    # ------------------------------------------------------------------
    def fila_de(self, code):
        if code not in self.row_by_code:
            raise KeyError(f"Clase {code} no existe como fila en {self.path}")
        return self.row_by_code[code]

    def _num(self, r, c):
        v = self.grid[r][c]
        return float(v) if isinstance(v, (int, float)) else 0.0

    def agregados_fila(self, code):
        """Devuelve dict con el denominador de fila, DI total, DF total y componentes."""
        r = self.fila_de(code)
        comps = [(s, l, self._num(r, c)) for s, l, c in self.df_components]
        return {
            "denom": self._num(r, self.denom_col),          # UTPB / UPPB / UIPB
            "denom_label": self.denom_label,
            "di": self._num(r, self.di_total_col),
            "df": self._num(r, self.df_total_col) if self.df_total_col is not None else 0.0,
            "componentes": comps,
        }

    def clientes(self, code):
        """Demandantes intermedios de la clase: [(codigo, denominacion, valor), ...].

        Estrictamente dentro del bloque DI. Excluye DF y todo lo posterior.
        """
        r = self.fila_de(code)
        out = []
        for c in range(self.first_scian_col, self.last_scian_col + 1):
            cod = scian_code(self.grid[self.code_row][c])
            if not cod:
                continue
            val = self._num(r, c)
            if val != 0:
                out.append((cod, _limpia_nombre(self.grid[self.code_row][c]), val))
        return out

    def resumen(self):
        return (
            f"{os.path.basename(self.path)}: Concepto col {self.concept_col} | "
            f"{self.denom_sigla} | {len(self.col_by_code)} clases | "
            f"cierre {self.closure_sigla} (fila {self.closure_row}) | "
            f"DF comps: {len(self.df_components)}"
        )


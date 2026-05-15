"""Genera el Excel de salida con formulas y formato profesional."""
from __future__ import annotations

import logging
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

from config import AFAC_COLUMNAS, TRSM_CODIGO_MC, TSERV_CONCEPTOS, VARIABLES_OUTPUT
from models import AdjustmentPair, MonthResult

logger = logging.getLogger(__name__)


FMT_MC = '_-* #,##0.000000_-;[Red]-* #,##0.000000_-;_-* "-"??????_-;_-@_-'
FMT_PESOS = '_-"$ "* #,##0_-;[Red]-"$ "* #,##0_-;_-"$ "* "-"_-;_-@_-'

NAVY = "1F3864"
NAVY_LIGHT = "2F5597"
BLUE_SOFT = "D9E1F2"
ORANGE_STRONG = "ED7D31"
ORANGE_SOFT = "FCE4D6"
YELLOW_SOFT = "FFF2CC"
GREEN_SOFT = "E2EFDA"
RED_SOFT = "FCE4E4"
GRAY_BORDER = "BFBFBF"
WHITE = "FFFFFF"

WHITE_BOLD = Font(name="Calibri", color=WHITE, bold=True, size=11)
WHITE_BIG = Font(name="Calibri", color=WHITE, bold=True, size=14)
BOLD = Font(name="Calibri", bold=True, size=11)
BIG_BOLD = Font(name="Calibri", bold=True, size=12)
TITLE_FONT = Font(name="Calibri", bold=True, size=20, color=NAVY)
SUBTITLE_FONT = Font(name="Calibri", bold=True, size=11, color=NAVY_LIGHT)
MUTED = Font(name="Calibri", italic=True, color="595959", size=10)

FILL_HEADER = PatternFill("solid", fgColor=NAVY)
FILL_SUBHEADER = PatternFill("solid", fgColor=NAVY_LIGHT)
FILL_ORANGE = PatternFill("solid", fgColor=ORANGE_STRONG)
FILL_ORANGE_SOFT = PatternFill("solid", fgColor=ORANGE_SOFT)
FILL_BLUE_SOFT = PatternFill("solid", fgColor=BLUE_SOFT)
FILL_YELLOW = PatternFill("solid", fgColor=YELLOW_SOFT)
FILL_GREEN = PatternFill("solid", fgColor=GREEN_SOFT)
FILL_RED = PatternFill("solid", fgColor=RED_SOFT)

THIN = Side(border_style="thin", color=GRAY_BORDER)
MEDIUM = Side(border_style="medium", color=NAVY)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_BOLD = Border(left=MEDIUM, right=MEDIUM, top=MEDIUM, bottom=MEDIUM)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", indent=1)
RIGHT = Alignment(horizontal="right", vertical="center")


def _fmt(var: str) -> str:
    return FMT_MC if var == "MC" else FMT_PESOS


# -------------------------------------------------------------------------
#  HOJA 1: Resumen
# -------------------------------------------------------------------------

def _build_resumen(ws, result: MonthResult, contexto: dict, formula_refs: Dict[str, str]) -> None:
    """Portada ejecutiva: titulo, periodo, totales destacados con formula que referencia Detalle."""
    ws.sheet_view.showGridLines = False

    # Banner
    ws.merge_cells("B2:H3")
    cell = ws["B2"]
    cell.value = "CALCULADORA DE AJUSTES ASIC / XM"
    cell.font = TITLE_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("B4:H4")
    sub = ws["B4"]
    sub.value = f"{contexto.get('razon_social', 'BIA Energy')}  ·  Agente {contexto.get('agente', 'BIAC')}  ·  Periodo {contexto.get('periodo', '')}"
    sub.font = SUBTITLE_FONT
    sub.alignment = Alignment(horizontal="left", vertical="center")

    # Meta box
    meta = [
        ("Periodo de liquidacion", contexto.get("periodo", "")),
        ("Carpeta de insumos", contexto.get("carpeta_origen", "")),
        ("Fecha de generacion", contexto.get("fecha_generacion", "")),
        ("Numero de ajustes", str(len(result.ajustes))),
    ]
    start_row = 6
    for i, (label, value) in enumerate(meta):
        r = start_row + i
        c_lbl = ws.cell(row=r, column=2, value=label)
        c_lbl.font = BOLD
        c_lbl.fill = FILL_BLUE_SOFT
        c_lbl.border = BORDER
        c_lbl.alignment = LEFT
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        c_val = ws.cell(row=r, column=3, value=value)
        c_val.alignment = LEFT
        c_val.border = BORDER
        for col in (4, 5):
            ws.cell(row=r, column=col).border = BORDER

    # Lista de ajustes
    row = start_row + len(meta) + 1
    ws.cell(row=row, column=2, value="Ajustes incluidos").font = BOLD
    row += 1
    headers = ["#", "Mes del ajuste", "Version nueva", "Version base"]
    for j, h in enumerate(headers, start=2):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = FILL_HEADER
        c.font = WHITE_BOLD
        c.alignment = CENTER
        c.border = BORDER
    row += 1
    for pair in result.ajustes:
        for j, val in enumerate(
            [pair.ajuste_num, pair.mes_label, pair.version_nueva.upper(), pair.version_base.upper()],
            start=2,
        ):
            c = ws.cell(row=row, column=j, value=val)
            c.alignment = CENTER
            c.border = BORDER
        row += 1

    # Tabla de totales (con formulas hacia Detalle)
    row += 2
    title_row = row
    ws.merge_cells(start_row=title_row, start_column=2, end_row=title_row, end_column=4)
    t = ws.cell(row=title_row, column=2, value="Δ A CARGAR del mes")
    t.font = Font(name="Calibri", bold=True, size=14, color=WHITE)
    t.fill = FILL_ORANGE
    t.alignment = CENTER
    t.border = BORDER_BOLD
    for col in (3, 4):
        ws.cell(row=title_row, column=col).fill = FILL_ORANGE
        ws.cell(row=title_row, column=col).border = BORDER_BOLD
    ws.row_dimensions[title_row].height = 26

    row += 1
    # header
    for j, h in enumerate(["Variable", "Δ A CARGAR", "Unidad"], start=2):
        c = ws.cell(row=row, column=j, value=h)
        c.fill = FILL_HEADER
        c.font = WHITE_BOLD
        c.alignment = CENTER
        c.border = BORDER
    row += 1

    unidades = {"MC": "COP/kWh", "Restricciones Aliviadas": "$ COP", "Rentas en Congestion": "$ COP",
                "Ventas en Desviacion": "$ COP", "CND": "$ COP", "SIC": "$ COP", "IVA": "$ COP"}
    for var in VARIABLES_OUTPUT:
        ws.cell(row=row, column=2, value=var).font = BOLD
        ws.cell(row=row, column=2).border = BORDER
        ws.cell(row=row, column=2).alignment = LEFT

        # Formula que apunta a Detalle!B<fila_total_var>
        ref = formula_refs[var]
        c = ws.cell(row=row, column=3, value=f"={ref}")
        c.number_format = _fmt(var)
        c.font = BIG_BOLD
        c.fill = FILL_ORANGE_SOFT
        c.alignment = RIGHT
        c.border = BORDER

        c_u = ws.cell(row=row, column=4, value=unidades[var])
        c_u.alignment = CENTER
        c_u.border = BORDER
        c_u.font = MUTED
        row += 1

    # Anchos
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 4
    ws.column_dimensions["H"].width = 4


# -------------------------------------------------------------------------
#  HOJA 2: Detalle
# -------------------------------------------------------------------------

def _build_detalle(ws, result: MonthResult) -> Dict[str, str]:
    """
    Layout:
      Fila 1: titulo grande (merged)
      Fila 2: subtitulo
      Fila 3: encabezado nivel 1 (Ajs. #N <mes> <ver>) — merged 3 cols
      Fila 4: subencabezados (nueva / base / ajuste mes)
      Filas 5..11: variables. Col A = nombre, col B = total (formula =F+J+N+...),
                   col C spacer, luego bloques de 3+1 cols por ajuste.

    Retorna { variable: 'Detalle!$B$5' } para usar en la hoja Resumen.
    """
    ws.sheet_view.showGridLines = False

    # Titulo
    last_col = 3 + len(result.ajustes) * 4
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    t = ws.cell(row=1, column=1, value=f"Detalle de Ajustes — {result.mes_label}")
    t.font = TITLE_FONT
    t.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    sub = ws.cell(row=2, column=1, value="Δ A CARGAR = suma de los delta de cada ajuste  ·  Verde: +  ·  Rojo: −")
    sub.font = MUTED
    sub.alignment = Alignment(horizontal="left", vertical="center")

    # Header col A
    c = ws.cell(row=3, column=1, value="Variable")
    c.fill = FILL_HEADER
    c.font = WHITE_BOLD
    c.alignment = CENTER
    c.border = BORDER
    ws.merge_cells(start_row=3, start_column=1, end_row=4, end_column=1)
    ws.cell(row=4, column=1).border = BORDER

    # Header col B (total)
    c = ws.cell(row=3, column=2, value="Δ A CARGAR del mes")
    c.fill = FILL_ORANGE
    c.font = WHITE_BIG
    c.alignment = CENTER
    c.border = BORDER_BOLD
    ws.merge_cells(start_row=3, start_column=2, end_row=4, end_column=2)
    ws.cell(row=4, column=2).border = BORDER_BOLD

    # Spacer col C
    ws.column_dimensions["C"].width = 2

    # Bloques por ajuste
    col = 4  # D
    delta_cols_by_var: Dict[int, List[str]] = {}  # row -> [letters of delta cols]
    for pair in result.ajustes:
        # Header nivel 1
        ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 2)
        h = ws.cell(row=3, column=col, value=pair.header_label)
        h.fill = FILL_HEADER
        h.font = WHITE_BOLD
        h.alignment = CENTER
        h.border = BORDER
        for offset in range(3):
            ws.cell(row=3, column=col + offset).border = BORDER

        # Header nivel 2
        labels = [pair.version_nueva.lower(), pair.version_base.lower(), "ajuste mes"]
        for offset, lbl in enumerate(labels):
            c2 = ws.cell(row=4, column=col + offset, value=lbl)
            c2.fill = FILL_SUBHEADER
            c2.font = WHITE_BOLD
            c2.alignment = CENTER
            c2.border = BORDER

        col += 4

    # Data
    formula_refs: Dict[str, str] = {}
    for i, var in enumerate(VARIABLES_OUTPUT):
        row = 5 + i
        fmt = _fmt(var)

        # Col A: nombre
        cA = ws.cell(row=row, column=1, value=var)
        cA.font = BOLD
        cA.alignment = LEFT
        cA.border = BORDER

        # Cols por ajuste
        delta_cells: List[str] = []
        col = 4
        for pair in result.ajustes:
            v_nueva = pair.values_nueva.get(var, 0.0)
            v_base = pair.values_base.get(var, 0.0)

            letter_nueva = get_column_letter(col)
            letter_base = get_column_letter(col + 1)
            letter_delta = get_column_letter(col + 2)

            cn = ws.cell(row=row, column=col, value=v_nueva)
            cn.fill = FILL_YELLOW
            cn.number_format = fmt
            cn.alignment = RIGHT
            cn.border = BORDER

            cb = ws.cell(row=row, column=col + 1, value=v_base)
            cb.fill = FILL_YELLOW
            cb.number_format = fmt
            cb.alignment = RIGHT
            cb.border = BORDER

            # Formula del delta
            cd = ws.cell(
                row=row, column=col + 2,
                value=f"={letter_nueva}{row}-{letter_base}{row}",
            )
            cd.number_format = fmt
            cd.alignment = RIGHT
            cd.font = BOLD
            cd.border = BORDER

            delta_cells.append(f"{letter_delta}{row}")
            col += 4

        # Col B: total con formula =F5+J5+N5+...
        formula = "=" + "+".join(delta_cells) if delta_cells else "=0"
        cB = ws.cell(row=row, column=2, value=formula)
        cB.fill = FILL_ORANGE_SOFT
        cB.font = BIG_BOLD
        cB.number_format = fmt
        cB.alignment = RIGHT
        cB.border = BORDER_BOLD

        formula_refs[var] = f"Detalle!$B${row}"
        delta_cols_by_var[row] = delta_cells

    # Anchos
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 22
    col = 4
    for _ in result.ajustes:
        for offset in range(3):
            ws.column_dimensions[get_column_letter(col + offset)].width = 16
        ws.column_dimensions[get_column_letter(col + 3)].width = 2
        col += 4

    ws.row_dimensions[3].height = 32
    ws.row_dimensions[4].height = 20
    for i in range(len(VARIABLES_OUTPUT)):
        ws.row_dimensions[5 + i].height = 22

    # Freeze panes: filas/columnas fijas
    ws.freeze_panes = "D5"

    # Conditional formatting para columnas delta y total
    # cols delta (F, J, N, ...) y col B
    delta_letters = []
    col = 4
    for _ in result.ajustes:
        delta_letters.append(get_column_letter(col + 2))
        col += 4
    rows_start, rows_end = 5, 5 + len(VARIABLES_OUTPUT) - 1
    rangos = [f"B{rows_start}:B{rows_end}"]
    for L in delta_letters:
        rangos.append(f"{L}{rows_start}:{L}{rows_end}")
    for rng in rangos:
        ws.conditional_formatting.add(
            rng,
            CellIsRule(operator="lessThan", formula=["0"],
                       fill=FILL_RED, font=Font(color="9C0006", bold=True)),
        )
        ws.conditional_formatting.add(
            rng,
            CellIsRule(operator="greaterThan", formula=["0"],
                       fill=FILL_GREEN, font=Font(color="006100", bold=True)),
        )

    return formula_refs


# -------------------------------------------------------------------------
#  HOJA 3: Fuentes
# -------------------------------------------------------------------------

def _build_fuentes(ws, result: MonthResult, agente: str) -> None:
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:I1")
    t = ws["A1"]
    t.value = f"Trazabilidad de Fuentes — {result.mes_label}"
    t.font = TITLE_FONT
    t.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = ["Ajuste", "Mes", "Variable", "Valor TX_nueva", "Valor TX_base",
               "Δ", "Archivo nueva", "Archivo base", "Filtro aplicado"]
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=j, value=h)
        c.fill = FILL_HEADER
        c.font = WHITE_BOLD
        c.alignment = CENTER
        c.border = BORDER
    ws.row_dimensions[3].height = 28

    afac_filtro = f"col1 == '{agente}'"
    trsm_filtro = f"CODIGO == '{TRSM_CODIGO_MC}'"
    tserv_filtro = f"AGENTE == '{agente}' y CONCEPTO == '{{}}'"

    fuentes_map = {
        "MC": ("trsm", trsm_filtro),
        "Restricciones Aliviadas": ("afac", afac_filtro + f" / col {AFAC_COLUMNAS['Restricciones Aliviadas']}"),
        "Rentas en Congestion": ("afac", afac_filtro + f" / col {AFAC_COLUMNAS['Rentas en Congestion']}"),
        "Ventas en Desviacion": ("afac", afac_filtro + f" / col {AFAC_COLUMNAS['Ventas en Desviacion']}"),
        "CND": ("tserv", tserv_filtro.format(TSERV_CONCEPTOS["CND"])),
        "SIC": ("tserv", tserv_filtro.format(TSERV_CONCEPTOS["SIC"])),
        "IVA": ("tserv", tserv_filtro.format(TSERV_CONCEPTOS["IVA"])),
    }

    row = 4
    for pair in result.ajustes:
        path_map = {
            "afac": (pair.afac_nueva, pair.afac_base),
            "trsm": (pair.trsm_nueva, pair.trsm_base),
            "tserv": (pair.tserv_nueva, pair.tserv_base),
        }
        for var in VARIABLES_OUTPUT:
            tipo, filtro = fuentes_map[var]
            nueva_path, base_path = path_map.get(tipo, (None, None))
            fmt = _fmt(var)

            v_n = pair.values_nueva.get(var, 0.0)
            v_b = pair.values_base.get(var, 0.0)

            ws.cell(row=row, column=1, value=f"Ajs. #{pair.ajuste_num}").alignment = CENTER
            ws.cell(row=row, column=2, value=pair.mes_label).alignment = CENTER
            cv = ws.cell(row=row, column=3, value=var)
            cv.font = BOLD

            cN = ws.cell(row=row, column=4, value=v_n)
            cN.number_format = fmt
            cB_ = ws.cell(row=row, column=5, value=v_b)
            cB_.number_format = fmt

            cD = ws.cell(row=row, column=6, value=f"=D{row}-E{row}")
            cD.number_format = fmt
            cD.font = BOLD

            ws.cell(row=row, column=7, value=nueva_path.name if nueva_path else "")
            ws.cell(row=row, column=8, value=base_path.name if base_path else "")
            ws.cell(row=row, column=9, value=filtro).font = MUTED

            for col in range(1, 10):
                ws.cell(row=row, column=col).border = BORDER
            row += 1

    # auto filter
    ws.auto_filter.ref = f"A3:I{row-1}"
    ws.freeze_panes = "A4"

    widths = [10, 16, 24, 18, 18, 18, 28, 28, 55]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # zebra striping
    for r in range(4, row):
        if r % 2 == 0:
            for col in range(1, 10):
                cell = ws.cell(row=r, column=col)
                if cell.fill.fgColor.rgb in (None, "00000000"):
                    cell.fill = PatternFill("solid", fgColor="F2F2F2")


# -------------------------------------------------------------------------
#  Entry
# -------------------------------------------------------------------------

def write_excel(
    result: MonthResult,
    output_path: str | Path,
    contexto: Optional[dict] = None,
) -> Path:
    """Genera el Excel con 3 hojas: Resumen, Detalle, Fuentes."""
    output_path = Path(output_path)
    contexto = contexto or {}
    wb = Workbook()

    ws_detalle = wb.active
    ws_detalle.title = "Detalle"
    formula_refs = _build_detalle(ws_detalle, result)

    ws_resumen = wb.create_sheet("Resumen", 0)
    _build_resumen(ws_resumen, result, contexto, formula_refs)

    ws_fuentes = wb.create_sheet("Fuentes")
    _build_fuentes(ws_fuentes, result, contexto.get("agente", "BIAC"))

    # Activar Resumen al abrir
    wb.active = 0

    wb.save(output_path)
    logger.info("Excel generado: %s", output_path)
    return output_path

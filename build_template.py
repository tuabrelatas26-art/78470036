# -*- coding: utf-8 -*-
"""
Generador de plantilla de Backtesting en Excel (dinámica, sin macros).
Usa Tablas de Excel + fórmulas estándar (COUNTIFS/SUMIFS/AVERAGEIFS/MAXIFS/
MINIFS/EDATE/INDEX/MATCH). Compatible con Excel 2016 en adelante y con
LibreOffice Calc. No depende de funciones de matriz dinámica (UNIQUE/SORT/
FILTER), que solo existen en Excel 365/2021+.
"""
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, PieChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.drawing.colors import ColorChoice

# ---------------------------------------------------------------------------
# Paleta de colores
# ---------------------------------------------------------------------------
NAVY = "1F2A44"
BLUE = "2E5AAC"
LIGHT_BLUE = "DCE6F5"
GREEN = "2E8B57"
LIGHT_GREEN = "D9F2E3"
RED = "C0392B"
LIGHT_RED = "FBE0DE"
GREY = "F2F2F2"
DARK_GREY = "6B6B6B"
WHITE = "FFFFFF"
GOLD = "C9A227"

FONT_TITLE = Font(name="Calibri", size=18, bold=True, color=WHITE)
FONT_SUBTITLE = Font(name="Calibri", size=11, italic=True, color=WHITE)
FONT_SECTION = Font(name="Calibri", size=13, bold=True, color=WHITE)
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color=WHITE)
FONT_KPI_LABEL = Font(name="Calibri", size=10, bold=True, color=DARK_GREY)
FONT_KPI_VALUE = Font(name="Calibri", size=20, bold=True, color=NAVY)
FONT_NORMAL = Font(name="Calibri", size=10, color="000000")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_BLUE = PatternFill("solid", fgColor=BLUE)
FILL_LIGHT_BLUE = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_GREY = PatternFill("solid", fgColor=GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)
FILL_GOLD = PatternFill("solid", fgColor=GOLD)

THIN = Side(style="thin", color="B7C3D9")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")

wb = Workbook()
wb.remove(wb.active)

# ===========================================================================
# HOJA 1: OPERACIONES
# ===========================================================================
ws = wb.create_sheet("Operaciones")

N_ROWS = 1000  # capacidad de operaciones (filas 2..1001)
LAST_ROW = 1 + N_ROWS

headers = [
    "Nº", "Fecha", "Día", "Activo", "Tipo", "% Resultado", "Resultado",
    "Comentario", "Acumulado %", "Año", "Mes", "Semana", "MesNombre",
]
ws.append(headers)

for r in range(2, LAST_ROW + 1):
    ws.cell(r, 1, f'=IF($B{r}="","",ROW()-1)')                                   # Nº
    # B Fecha -> input usuario
    ws.cell(r, 3, f'=IF($B{r}="","",CHOOSE(WEEKDAY($B{r},2),"Lunes","Martes","Miércoles","Jueves","Viernes","Sábado","Domingo"))')  # Día (independiente del idioma de Excel)
    # D Activo -> input usuario
    # E Tipo -> input usuario (validación)
    # F % Resultado -> input usuario
    ws.cell(r, 7, f'=IF($F{r}="","",IF($F{r}>0,"Ganancia",IF($F{r}<0,"Pérdida","Empate")))')  # Resultado
    # H Comentario -> input usuario
    ws.cell(r, 9, f'=IF($B{r}="",NA(),SUM($F$2:$F{r}))')                         # Acumulado %
    ws.cell(r, 10, f'=IF($B{r}="","",YEAR($B{r}))')                             # Año
    ws.cell(r, 11, f'=IF($B{r}="","",DATE(YEAR($B{r}),MONTH($B{r}),1))')        # Mes (1er día del mes)
    ws.cell(r, 12, f'=IF($B{r}="","",$B{r}-WEEKDAY($B{r},3))')                  # Semana (lunes)
    ws.cell(r, 13, f'=IF($B{r}="","",CHOOSE(MONTH($B{r}),"enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"))')  # MesNombre (independiente del idioma)

    ws.cell(r, 2).number_format = "dd/mm/yyyy"
    ws.cell(r, 6).number_format = "0.00%"
    ws.cell(r, 9).number_format = "0.00%"
    ws.cell(r, 11).number_format = "mmm-yyyy"
    ws.cell(r, 12).number_format = "dd/mm/yyyy"

# Encabezados estilo
for c in range(1, len(headers) + 1):
    cell = ws.cell(1, c)
    cell.font = FONT_HEADER
    cell.fill = FILL_NAVY
    cell.alignment = CENTER
    cell.border = BORDER_ALL

# Anchos de columna
widths = {"A": 6, "B": 12, "C": 12, "D": 14, "E": 10, "F": 12, "G": 12, "H": 28,
          "I": 12, "J": 8, "K": 12, "L": 12, "M": 12}
for col, w in widths.items():
    ws.column_dimensions[col].width = w

# Ocultar columnas auxiliares (no editar)
for col in ["I", "J", "K", "L", "M"]:
    ws.column_dimensions[col].hidden = True

# Tabla de Excel
tbl_ref = f"A1:M{LAST_ROW}"
tabla = Table(displayName="TblOperaciones", ref=tbl_ref)
tabla.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
    showRowStripes=True, showColumnStripes=False
)
ws.add_table(tabla)

# Validación de datos: Tipo
dv = DataValidation(type="list", formula1='"Compra,Venta"', allow_blank=True, showDropDown=False)
dv.error = "Selecciona Compra o Venta"
dv.prompt = "Elige Compra o Venta"
ws.add_data_validation(dv)
dv.add(f"E2:E{LAST_ROW}")

# Formato condicional en Resultado (G) y % Resultado (F)
green_fill = PatternFill("solid", fgColor=LIGHT_GREEN)
red_fill = PatternFill("solid", fgColor=LIGHT_RED)
ws.conditional_formatting.add(
    f"G2:G{LAST_ROW}",
    FormulaRule(formula=[f'$G2="Ganancia"'], fill=green_fill)
)
ws.conditional_formatting.add(
    f"G2:G{LAST_ROW}",
    FormulaRule(formula=[f'$G2="Pérdida"'], fill=red_fill)
)
ws.conditional_formatting.add(
    f"F2:F{LAST_ROW}",
    CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill)
)
ws.conditional_formatting.add(
    f"F2:F{LAST_ROW}",
    CellIsRule(operator="lessThan", formula=["0"], fill=red_fill)
)

ws.freeze_panes = "A2"
ws.sheet_view.showGridLines = False

# Nota de ayuda arriba de la tabla (fila insertada visualmente vía comentario en H1 ya usado).
ws["O1"] = "Instrucciones rápidas:"
ws["O1"].font = FONT_BOLD
ws["O2"] = "1) Rellena Fecha, Activo, Tipo (Compra/Venta) y % Resultado (ej: 2.5 = 2.5%, -1.3 = -1.3%)."
ws["O3"] = "2) Todo lo demás (Día, Resultado, Win rate, gráficos...) se calcula solo."
ws["O4"] = "3) No borres ni muevas las columnas ocultas (I:M), son auxiliares para los gráficos."
ws.column_dimensions["O"].width = 90
for rr in (1, 2, 3, 4):
    ws.cell(rr, 15).font = FONT_NORMAL

# ===========================================================================
# HOJA 2: ANÁLISIS
# ===========================================================================
an = wb.create_sheet("Análisis")
an.sheet_view.showGridLines = False
an.column_dimensions["A"].width = 3
an.column_dimensions["B"].width = 16
for c in "CDEFGH":
    an.column_dimensions[c].width = 14

def section_title(ws_, row, text, span="B:H"):
    ws_.merge_cells(f"B{row}:H{row}")
    cell = ws_.cell(row, 2, text)
    cell.font = FONT_SECTION
    cell.fill = FILL_BLUE
    cell.alignment = CENTER
    for cc in range(2, 9):
        ws_.cell(row, cc).fill = FILL_BLUE

def header_row(ws_, row, labels, start_col=2):
    for i, lab in enumerate(labels):
        cell = ws_.cell(row, start_col + i, lab)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = CENTER
        cell.border = BORDER_ALL

an.merge_cells("B1:H1")
an["B1"] = "Análisis de Resultados"
an["B1"].font = Font(name="Calibri", size=16, bold=True, color=NAVY)
an["B1"].alignment = CENTER

# --- Sección 1: Día de la semana --------------------------------------------------
section_title(an, 3, "Rendimiento por Día de la Semana")
header_row(an, 4, ["Día", "Nº Operaciones", "Ganadas", "Perdidas", "Win Rate", "Rend. Promedio", "Rend. Total"])
dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
r0 = 5
for i, dia in enumerate(dias):
    r = r0 + i
    an.cell(r, 2, dia).font = FONT_NORMAL
    an.cell(r, 3, f'=COUNTIFS(TblOperaciones[Día],$B{r})')
    an.cell(r, 4, f'=COUNTIFS(TblOperaciones[Día],$B{r},TblOperaciones[Resultado],"Ganancia")')
    an.cell(r, 5, f'=COUNTIFS(TblOperaciones[Día],$B{r},TblOperaciones[Resultado],"Pérdida")')
    an.cell(r, 6, f'=IFERROR(D{r}/C{r},0)')
    an.cell(r, 7, f'=IFERROR(AVERAGEIFS(TblOperaciones[% Resultado],TblOperaciones[Día],$B{r}),0)')
    an.cell(r, 8, f'=IFERROR(SUMIFS(TblOperaciones[% Resultado],TblOperaciones[Día],$B{r}),0)')
    an.cell(r, 6).number_format = "0.0%"
    an.cell(r, 7).number_format = "0.00%"
    an.cell(r, 8).number_format = "0.00%"
    for cc in range(2, 9):
        an.cell(r, cc).border = BORDER_ALL
r_end_dias = r0 + len(dias) - 1  # 11

an.cell(13, 2, "Mejor día operativo:").font = FONT_BOLD
an.cell(13, 3, f'=IF(SUM($C${r0}:$C${r_end_dias})=0,"Sin datos",IFERROR(INDEX($B${r0}:$B${r_end_dias},MATCH(_xlfn.MAXIFS($F${r0}:$F${r_end_dias},$C${r0}:$C${r_end_dias},">0"),$F${r0}:$F${r_end_dias},0)),"Sin datos"))')
an.cell(13, 3).font = Font(bold=True, color=GREEN)
an.cell(14, 2, "Peor día operativo:").font = FONT_BOLD
an.cell(14, 3, f'=IF(SUM($C${r0}:$C${r_end_dias})=0,"Sin datos",IFERROR(INDEX($B${r0}:$B${r_end_dias},MATCH(_xlfn.MINIFS($F${r0}:$F${r_end_dias},$C${r0}:$C${r_end_dias},">0"),$F${r0}:$F${r_end_dias},0)),"Sin datos"))')
an.cell(14, 3).font = Font(bold=True, color=RED)

# --- Sección 2: Mes del año (histórico, todos los años) ---------------------------
section_title(an, 16, "Rendimiento por Mes del Año (histórico, todos los años)")
header_row(an, 17, ["Mes", "Nº Operaciones", "Ganadas", "Perdidas", "Win Rate", "Rend. Promedio", "Rend. Total"])
meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
r0m = 18
for i, mes in enumerate(meses):
    r = r0m + i
    an.cell(r, 2, mes).font = FONT_NORMAL
    an.cell(r, 3, f'=COUNTIFS(TblOperaciones[MesNombre],$B{r})')
    an.cell(r, 4, f'=COUNTIFS(TblOperaciones[MesNombre],$B{r},TblOperaciones[Resultado],"Ganancia")')
    an.cell(r, 5, f'=COUNTIFS(TblOperaciones[MesNombre],$B{r},TblOperaciones[Resultado],"Pérdida")')
    an.cell(r, 6, f'=IFERROR(D{r}/C{r},0)')
    an.cell(r, 7, f'=IFERROR(AVERAGEIFS(TblOperaciones[% Resultado],TblOperaciones[MesNombre],$B{r}),0)')
    an.cell(r, 8, f'=IFERROR(SUMIFS(TblOperaciones[% Resultado],TblOperaciones[MesNombre],$B{r}),0)')
    an.cell(r, 6).number_format = "0.0%"
    an.cell(r, 7).number_format = "0.00%"
    an.cell(r, 8).number_format = "0.00%"
    for cc in range(2, 9):
        an.cell(r, cc).border = BORDER_ALL
r_end_meses = r0m + len(meses) - 1  # 29

an.cell(31, 2, "Mejor mes histórico:").font = FONT_BOLD
an.cell(31, 3, f'=IF(SUM($C${r0m}:$C${r_end_meses})=0,"Sin datos",IFERROR(INDEX($B${r0m}:$B${r_end_meses},MATCH(_xlfn.MAXIFS($F${r0m}:$F${r_end_meses},$C${r0m}:$C${r_end_meses},">0"),$F${r0m}:$F${r_end_meses},0)),"Sin datos"))')
an.cell(31, 3).font = Font(bold=True, color=GREEN)
an.cell(32, 2, "Peor mes histórico:").font = FONT_BOLD
an.cell(32, 3, f'=IF(SUM($C${r0m}:$C${r_end_meses})=0,"Sin datos",IFERROR(INDEX($B${r0m}:$B${r_end_meses},MATCH(_xlfn.MINIFS($F${r0m}:$F${r_end_meses},$C${r0m}:$C${r_end_meses},">0"),$F${r0m}:$F${r_end_meses},0)),"Sin datos"))')
an.cell(32, 3).font = Font(bold=True, color=RED)

# --- Sección 3: Rendimiento mensual cronológico (dinámico) ------------------------
# Nota: en vez de usar funciones de matriz dinámica (UNIQUE/SORT/FILTER), que solo
# están disponibles en Excel 365/2021+ y pueden dar problemas al escribirse por
# código, generamos la secuencia de meses de forma incremental con EDATE anclada
# al primer mes con datos. Así funciona en CUALQUIER versión de Excel.
section_title(an, 34, "Rendimiento Mensual (cronológico)")
header_row(an, 35, ["Mes", "Nº Operaciones", "Win Rate", "Rendimiento Total", "Acumulado"])
b_top = 36
b_bottom = 275  # 240 meses de capacidad (20 años)
an.cell(b_top, 2, '=IF(COUNT(TblOperaciones[Mes])=0,"",MIN(TblOperaciones[Mes]))')
for r in range(b_top + 1, b_bottom + 1):
    prev = r - 1
    an.cell(r, 2, f'=IF($B{prev}="","",IF(EDATE($B{prev},1)>MAX(TblOperaciones[Mes]),"",EDATE($B{prev},1)))')
for r in range(b_top, b_bottom + 1):
    an.cell(r, 2).number_format = "mmm-yyyy"
    an.cell(r, 3, f'=IF($B{r}="","",COUNTIFS(TblOperaciones[Mes],$B{r}))')
    an.cell(r, 4, f'=IF($B{r}="",NA(),IFERROR(COUNTIFS(TblOperaciones[Mes],$B{r},TblOperaciones[Resultado],"Ganancia")/COUNTIFS(TblOperaciones[Mes],$B{r}),0))')
    an.cell(r, 5, f'=IF($B{r}="",NA(),SUMIFS(TblOperaciones[% Resultado],TblOperaciones[Mes],$B{r}))')
    an.cell(r, 6, f'=IF($B{r}="",NA(),SUM($E${b_top}:E{r}))')
    an.cell(r, 4).number_format = "0.0%"
    an.cell(r, 5).number_format = "0.00%"
    an.cell(r, 6).number_format = "0.00%"

# --- Sección 4: Rendimiento anual (dinámico, generado con secuencia de años) ------
section_title(an, 278, "Rendimiento Anual")
header_row(an, 279, ["Año", "Nº Operaciones", "Win Rate", "Rendimiento Total", ""])
a_top = 280
a_bottom = 309  # 30 años de capacidad
an.cell(a_top, 2, '=IF(COUNT(TblOperaciones[Año])=0,"",MIN(TblOperaciones[Año]))')
for r in range(a_top + 1, a_bottom + 1):
    prev = r - 1
    an.cell(r, 2, f'=IF($B{prev}="","",IF($B{prev}+1>MAX(TblOperaciones[Año]),"",$B{prev}+1))')
for r in range(a_top, a_bottom + 1):
    an.cell(r, 3, f'=IF($B{r}="","",COUNTIFS(TblOperaciones[Año],$B{r}))')
    an.cell(r, 4, f'=IF($B{r}="",NA(),IFERROR(COUNTIFS(TblOperaciones[Año],$B{r},TblOperaciones[Resultado],"Ganancia")/COUNTIFS(TblOperaciones[Año],$B{r}),0))')
    an.cell(r, 5, f'=IF($B{r}="",NA(),SUMIFS(TblOperaciones[% Resultado],TblOperaciones[Año],$B{r}))')
    an.cell(r, 4).number_format = "0.0%"
    an.cell(r, 5).number_format = "0.00%"

# --- Sección 5: Rendimiento semanal (dinámico, generado con secuencia de semanas) -
section_title(an, 312, "Rendimiento Semanal")
header_row(an, 313, ["Semana (inicio)", "Nº Operaciones", "Win Rate", "Rendimiento Total", ""])
s_top = 314
s_bottom = 1363  # 1050 semanas de capacidad (~20 años)
an.cell(s_top, 2, '=IF(COUNT(TblOperaciones[Semana])=0,"",MIN(TblOperaciones[Semana]))')
for r in range(s_top + 1, s_bottom + 1):
    prev = r - 1
    an.cell(r, 2, f'=IF($B{prev}="","",IF($B{prev}+7>MAX(TblOperaciones[Semana]),"",$B{prev}+7))')
for r in range(s_top, s_bottom + 1):
    an.cell(r, 2).number_format = "dd/mm/yyyy"
    an.cell(r, 3, f'=IF($B{r}="","",COUNTIFS(TblOperaciones[Semana],$B{r}))')
    an.cell(r, 4, f'=IF($B{r}="",NA(),IFERROR(COUNTIFS(TblOperaciones[Semana],$B{r},TblOperaciones[Resultado],"Ganancia")/COUNTIFS(TblOperaciones[Semana],$B{r}),0))')
    an.cell(r, 5, f'=IF($B{r}="",NA(),SUMIFS(TblOperaciones[% Resultado],TblOperaciones[Semana],$B{r}))')
    an.cell(r, 4).number_format = "0.0%"
    an.cell(r, 5).number_format = "0.00%"

an.freeze_panes = "A2"

# ===========================================================================
# HOJA 3: DASHBOARD
# ===========================================================================
db = wb.create_sheet("Dashboard", 0)
db.sheet_view.showGridLines = False
db.column_dimensions["A"].width = 2
for col in "BCDEFGHIJKLMNOPQ":
    db.column_dimensions[col].width = 13

db.merge_cells("B2:Q3")
db["B2"] = "📊  DASHBOARD DE BACKTESTING"
db["B2"].font = Font(name="Calibri", size=22, bold=True, color=WHITE)
db["B2"].alignment = CENTER
for row in (2, 3):
    for c in range(2, 18):
        db.cell(row, c).fill = FILL_NAVY

def kpi_card(ws_, row, col, label, formula, fmt=None, value_color=NAVY, width=2):
    c1 = get_column_letter(col)
    c2 = get_column_letter(col + width - 1)
    ws_.merge_cells(f"{c1}{row}:{c2}{row}")
    lab = ws_.cell(row, col, label)
    lab.font = FONT_KPI_LABEL
    lab.alignment = CENTER
    lab.fill = FILL_LIGHT_BLUE
    for c in range(col, col + width):
        ws_.cell(row, c).fill = FILL_LIGHT_BLUE
    ws_.merge_cells(f"{c1}{row+1}:{c2}{row+1}")
    val = ws_.cell(row + 1, col, formula)
    val.font = Font(name="Calibri", size=18, bold=True, color=value_color)
    val.alignment = CENTER
    val.fill = FILL_WHITE
    if fmt:
        val.number_format = fmt
    for c in range(col, col + width):
        ws_.cell(row + 1, c).fill = FILL_WHITE
        ws_.cell(row, c).border = BORDER_ALL
        ws_.cell(row + 1, c).border = BORDER_ALL

KROW = 5
kpi_card(db, KROW, 2, "Total Operaciones", "=COUNT(TblOperaciones[Fecha])")
kpi_card(db, KROW, 4, "Compras", '=COUNTIF(TblOperaciones[Tipo],"Compra")')
kpi_card(db, KROW, 6, "Ventas", '=COUNTIF(TblOperaciones[Tipo],"Venta")')
kpi_card(db, KROW, 8, "Ganadoras", '=COUNTIF(TblOperaciones[Resultado],"Ganancia")', value_color=GREEN)
kpi_card(db, KROW, 10, "Perdedoras", '=COUNTIF(TblOperaciones[Resultado],"Pérdida")', value_color=RED)
kpi_card(db, KROW, 12, "Win Rate", '=IFERROR(COUNTIF(TblOperaciones[Resultado],"Ganancia")/COUNT(TblOperaciones[Fecha]),0)', fmt="0.0%", value_color=GOLD)
kpi_card(db, KROW, 14, "Rendimiento Total", "=SUM(TblOperaciones[% Resultado])", fmt="0.00%")
kpi_card(db, KROW, 16, "Rendimiento Promedio", "=IFERROR(AVERAGE(TblOperaciones[% Resultado]),0)", fmt="0.00%")

KROW2 = 8
kpi_card(db, KROW2, 2, "Mejor Operación", "=IFERROR(MAX(TblOperaciones[% Resultado]),0)", fmt="0.00%", value_color=GREEN)
kpi_card(db, KROW2, 4, "Peor Operación", "=IFERROR(MIN(TblOperaciones[% Resultado]),0)", fmt="0.00%", value_color=RED)
kpi_card(db, KROW2, 6, "Mejor Día Operativo", "='Análisis'!C13", value_color=GREEN)
kpi_card(db, KROW2, 8, "Peor Día Operativo", "='Análisis'!C14", value_color=RED)
kpi_card(db, KROW2, 10, "Mejor Mes Histórico", "='Análisis'!C31", value_color=GREEN)
kpi_card(db, KROW2, 12, "Peor Mes Histórico", "='Análisis'!C32", value_color=RED)
kpi_card(db, KROW2, 14, "Nº Operaciones Ganadas/Perdidas", '=COUNTIF(TblOperaciones[Resultado],"Ganancia")&" / "&COUNTIF(TblOperaciones[Resultado],"Pérdida")')
kpi_card(db, KROW2, 16, "Compras / Ventas", '=COUNTIF(TblOperaciones[Tipo],"Compra")&" / "&COUNTIF(TblOperaciones[Tipo],"Venta")')

for r in (KROW, KROW + 1, KROW2, KROW2 + 1):
    db.row_dimensions[r].height = 28

# Helper tables (pequeñas) para pie charts
db["S1"] = "AUX (no borrar)"
db["S1"].font = FONT_NORMAL
db["S2"], db["T2"] = "Ganancia", '=COUNTIF(TblOperaciones[Resultado],"Ganancia")'
db["S3"], db["T3"] = "Pérdida", '=COUNTIF(TblOperaciones[Resultado],"Pérdida")'
db["S5"], db["T5"] = "Compra", '=COUNTIF(TblOperaciones[Tipo],"Compra")'
db["S6"], db["T6"] = "Venta", '=COUNTIF(TblOperaciones[Tipo],"Venta")'
db.column_dimensions["S"].width = 10
db.column_dimensions["T"].width = 8

# ---------------------------------------------------------------------------
# GRÁFICOS
# ---------------------------------------------------------------------------

def style_chart(chart, title, height=8, width=16):
    chart.title = title
    chart.height = height
    chart.width = width
    chart.style = 10
    if hasattr(chart, "x_axis") and chart.x_axis is not None:
        chart.x_axis.delete = False
    if hasattr(chart, "y_axis") and chart.y_axis is not None:
        chart.y_axis.delete = False

# 1) Curva de capital (equity curve)
line1 = LineChart()
cats = Reference(ws, min_col=2, min_row=2, max_row=LAST_ROW)
data = Reference(ws, min_col=9, min_row=1, max_row=LAST_ROW)
line1.add_data(data, titles_from_data=True)
line1.set_categories(cats)
line1.series[0].smooth = False
line1.series[0].graphicalProperties.line.width = 20000
line1.series[0].graphicalProperties.line.solidFill = BLUE
style_chart(line1, "Curva de Capital Acumulado (%)")
db.add_chart(line1, "B12")

# 2) Pie: Ganancia vs Pérdida
pie1 = PieChart()
pdata = Reference(db, min_col=20, min_row=2, max_row=3)
pcats = Reference(db, min_col=19, min_row=2, max_row=3)
pie1.add_data(pdata, titles_from_data=False)
pie1.set_categories(pcats)
pie1.dataLabels = DataLabelList()
pie1.dataLabels.showPercent = True
style_chart(pie1, "Operaciones Ganadas vs Perdidas", height=8, width=10)
db.add_chart(pie1, "K12")

# 3) Pie: Compra vs Venta
pie2 = PieChart()
pdata2 = Reference(db, min_col=20, min_row=5, max_row=6)
pcats2 = Reference(db, min_col=19, min_row=5, max_row=6)
pie2.add_data(pdata2, titles_from_data=False)
pie2.set_categories(pcats2)
pie2.dataLabels = DataLabelList()
pie2.dataLabels.showPercent = True
style_chart(pie2, "Compras vs Ventas", height=8, width=10)
db.add_chart(pie2, "N12")

# 4) Barras: rendimiento promedio por día de la semana
bar1 = BarChart()
bar1.type = "col"
cats4 = Reference(an, min_col=2, min_row=r0, max_row=r_end_dias)
data4 = Reference(an, min_col=7, min_row=4, max_row=r_end_dias)  # incluye header fila4
bar1.add_data(data4, titles_from_data=True)
bar1.set_categories(cats4)
style_chart(bar1, "Rendimiento Promedio por Día de la Semana")
db.add_chart(bar1, "B29")

# 5) Barras: win rate por día de la semana
bar1b = BarChart()
bar1b.type = "col"
data4b = Reference(an, min_col=6, min_row=4, max_row=r_end_dias)
bar1b.add_data(data4b, titles_from_data=True)
bar1b.set_categories(cats4)
style_chart(bar1b, "Win Rate por Día de la Semana")
db.add_chart(bar1b, "K29")

# 6) Barras: rendimiento por mes del año (histórico)
bar2 = BarChart()
bar2.type = "col"
cats6 = Reference(an, min_col=2, min_row=r0m, max_row=r_end_meses)
data6 = Reference(an, min_col=8, min_row=17, max_row=r_end_meses)
bar2.add_data(data6, titles_from_data=True)
bar2.set_categories(cats6)
style_chart(bar2, "Rendimiento Total por Mes del Año (histórico)", width=22)
db.add_chart(bar2, "B46")

# 7) Barras: rendimiento mensual cronológico
bar3 = BarChart()
bar3.type = "col"
cats7 = Reference(an, min_col=2, min_row=b_top, max_row=b_bottom)
data7 = Reference(an, min_col=5, min_row=b_top - 1, max_row=b_bottom)
bar3.add_data(data7, titles_from_data=True)
bar3.set_categories(cats7)
style_chart(bar3, "Rendimiento Mensual (cronológico)", width=22)
db.add_chart(bar3, "B63")

# 8) Barras: rendimiento anual
bar4 = BarChart()
bar4.type = "col"
cats8 = Reference(an, min_col=2, min_row=a_top, max_row=a_bottom)
data8 = Reference(an, min_col=5, min_row=a_top - 1, max_row=a_bottom)
bar4.add_data(data8, titles_from_data=True)
bar4.set_categories(cats8)
style_chart(bar4, "Rendimiento Anual", width=16)
db.add_chart(bar4, "K46")

# 9) Línea: rendimiento semanal
line2 = LineChart()
cats9 = Reference(an, min_col=2, min_row=s_top, max_row=s_bottom)
data9 = Reference(an, min_col=5, min_row=s_top - 1, max_row=s_bottom)
line2.add_data(data9, titles_from_data=True)
line2.set_categories(cats9)
style_chart(line2, "Rendimiento Semanal", width=22)
db.add_chart(line2, "B80")

db.sheet_properties.tabColor = NAVY
an.sheet_properties.tabColor = BLUE
ws.sheet_properties.tabColor = GREEN

# ===========================================================================
# HOJA 4: INSTRUCCIONES
# ===========================================================================
ins = wb.create_sheet("Instrucciones")
ins.sheet_view.showGridLines = False
ins.column_dimensions["A"].width = 2
ins.column_dimensions["B"].width = 100
ins.merge_cells("B2:B2")
ins["B2"] = "Cómo usar esta plantilla de Backtesting"
ins["B2"].font = Font(size=16, bold=True, color=NAVY)

texto = [
    "",
    "1. Ve a la hoja 'Operaciones' y empieza a rellenar tus operaciones desde la fila 2:",
    "   • Fecha: fecha de la operación (formato dd/mm/aaaa).",
    "   • Activo: el instrumento operado (ej: EUR/USD, BTC, AAPL). Campo libre, opcional.",
    "   • Tipo: elige Compra o Venta con el desplegable.",
    "   • % Resultado: el % ganado o perdido en esa operación. Escribe 2.5 para +2.5% o -1.3 para -1.3%.",
    "   • Comentario: notas libres, opcional.",
    "",
    "2. Todo lo demás se calcula automáticamente:",
    "   • Día de la semana, si fue Ganancia/Pérdida/Empate, el acumulado, y las columnas ocultas",
    "     (I:M) que alimentan los gráficos. No las borres ni las muevas.",
    "",
    "3. La hoja 'Análisis' contiene las tablas dinámicas de apoyo (día de la semana, mes del año,",
    "   rendimiento mensual/anual/semanal cronológico). Se actualizan solas al añadir operaciones.",
    "",
    "4. La hoja 'Dashboard' muestra los KPIs principales (Win Rate, rendimiento total, mejor/peor",
    "   día y mes, etc.) y todos los gráficos: curva de capital, ganadas vs perdidas, compras vs",
    "   ventas, rendimiento por día de semana, por mes, mensual cronológico, anual y semanal.",
    "",
    "IMPORTANTE:",
    "   • Esta plantilla usa fórmulas estándar de Excel (COUNTIFS, SUMIFS, MAXIFS, MINIFS,",
    "     EDATE, INDEX/MATCH). Es compatible con Excel 2016 en adelante y también con",
    "     LibreOffice Calc, sin necesidad de Excel 365.",
    "   • Capacidad: hasta 1000 operaciones, 240 meses (20 años), 30 años y ~1050 semanas",
    "     (~20 años) de historial. Si necesitas más, dime y amplío los rangos.",
]
for i, line in enumerate(texto, start=4):
    cell = ins.cell(i, 2, line)
    if line.startswith(("1.", "2.", "3.", "4.", "IMPORTANTE")):
        cell.font = FONT_BOLD
    else:
        cell.font = FONT_NORMAL
    cell.alignment = Alignment(wrap_text=True, vertical="top")

wb.active = wb.sheetnames.index("Dashboard")
wb.save("/projects/sandbox/Plantilla_Backtesting.xlsx")
print("OK - archivo generado")

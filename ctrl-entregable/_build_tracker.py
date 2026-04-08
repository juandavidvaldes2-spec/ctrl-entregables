"""Build CTRL_KPIs_Tracker.xlsx — 4 hojas (Guía, Metas trimestrales, Datos mensuales, Dashboard)."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule
from openpyxl.chart import LineChart, Reference, BarChart
from openpyxl.chart.marker import Marker
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

OUT = "/Users/juandavaldes/Desktop/CLAUDE/CTRL/ctrl-entregable/CTRL_KPIs_Tracker.xlsx"

# Brand colors (from HTMLs)
NAVY = "1E2A44"
TEAL = "5EBFB5"
TEAL_DARK = "3F8F89"
BG_SOFT = "F6F7F9"
INK = "1A1A1A"
MUTED = "8A8A8A"
LINE = "E4E6EA"
GREEN = "C6EFCE"   # Excel standard
GREEN_TXT = "006100"
AMBER = "FFEB9C"
AMBER_TXT = "9C5700"
RED = "FFC7CE"
RED_TXT = "9C0006"

thin = Side(border_style="thin", color=LINE)
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

navy_fill = PatternFill("solid", fgColor=NAVY)
teal_fill = PatternFill("solid", fgColor=TEAL)
softbg_fill = PatternFill("solid", fgColor=BG_SOFT)
white_fill = PatternFill("solid", fgColor="FFFFFF")

title_font = Font(name="Calibri", size=20, bold=True, color="FFFFFF")
h2_font = Font(name="Calibri", size=14, bold=True, color=NAVY)
header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
body_font = Font(name="Calibri", size=11, color=INK)
muted_font = Font(name="Calibri", size=10, italic=True, color=MUTED)
label_font = Font(name="Calibri", size=9, bold=True, color=TEAL_DARK)

center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)
left_top = Alignment(horizontal="left", vertical="top", wrap_text=True)

wb = Workbook()

# ============================================================
# HOJA 1 — GUÍA DE USO
# ============================================================
ws1 = wb.active
ws1.title = "Guía de uso"
ws1.sheet_view.showGridLines = False

ws1.column_dimensions["A"].width = 2
ws1.column_dimensions["B"].width = 28
ws1.column_dimensions["C"].width = 80
ws1.column_dimensions["D"].width = 2

# Banner
ws1.merge_cells("B2:C3")
ws1["B2"] = "CTRL · Tracker de KPIs"
ws1["B2"].font = title_font
ws1["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws1["B2"].fill = navy_fill
for r in range(2, 4):
    for c in range(2, 4):
        ws1.cell(row=r, column=c).fill = navy_fill

ws1.merge_cells("B4:C4")
ws1["B4"] = "Preparado por EnLínea Solutions · Guía de uso del tracker"
ws1["B4"].font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
ws1["B4"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws1["B4"].fill = PatternFill("solid", fgColor=TEAL_DARK)
ws1.cell(row=4, column=3).fill = PatternFill("solid", fgColor=TEAL_DARK)

ws1.row_dimensions[2].height = 28
ws1.row_dimensions[3].height = 24
ws1.row_dimensions[4].height = 22

def section(ws, row, title, body):
    ws.cell(row=row, column=2, value=title).font = h2_font
    ws.cell(row=row, column=2).alignment = left_top
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=3)
    ws.cell(row=row, column=3, value=body).font = body_font
    ws.cell(row=row, column=3).alignment = left_top
    ws.row_dimensions[row].height = max(20, 15 * (body.count("\n") + 1 + len(body)//90))

r = 6
content = [
    ("¿Qué es este archivo?",
     "Es el tracker de KPIs de CTRL. Tiene 4 hojas: esta guía, las metas trimestrales, los datos mensuales (donde se llenan los números) y un dashboard con gráficos automáticos. Todos los datos que llenes en 'Datos mensuales' se reflejan solos en el Dashboard."),
    ("¿Quién lo llena?",
     "Cada KPI tiene un responsable. El Project Manager es quien centraliza la actualización al cierre de cada mes: recoge los números de Administración, Dirección Creativa y Community Managers, y los carga en la hoja 'Datos mensuales'."),
    ("Ritmo de revisión",
     "SEMANAL — el PM revisa en las reuniones semanales los KPIs de ritmo diario (tablero, respuesta a clientes, decisiones trancadas).\nMENSUAL — en la reunión del 1° del mes se abre la hoja 'Dashboard' y se revisan los 5 KPIs de empresa + los de cada rol.\nTRIMESTRAL — cada 3 meses se ajustan las metas en la hoja 'Metas trimestrales'."),
    ("Semáforo de colores",
     "En la hoja 'Datos mensuales' cada celda se pinta sola según el resultado vs. la meta del trimestre:\n  VERDE — cumple o supera la meta\n  AMARILLO — entre 80% y 99% de la meta\n  ROJO — menos del 80% de la meta"),
    ("Regla de oro",
     "Un KPI que no se mide en el ritmo acordado deja de existir. Si un mes nadie llena la fila del KPI X, ese KPI se borra del tracker o se cambia por uno que sí se pueda medir. No se arrastran KPIs muertos en este archivo."),
    ("Contacto",
     "Cualquier duda sobre cómo usar este tracker o cómo ajustar los KPIs: Juan David Valdés · EnLínea Solutions · juandavidvaldes2@gmail.com"),
]
for title, body in content:
    section(ws1, r, title, body)
    r += 2

# ============================================================
# HOJA 2 — METAS TRIMESTRALES
# ============================================================
ws2 = wb.create_sheet("Metas trimestrales")
ws2.sheet_view.showGridLines = False

ws2.column_dimensions["A"].width = 2
ws2.column_dimensions["B"].width = 8
ws2.column_dimensions["C"].width = 48
ws2.column_dimensions["D"].width = 14
ws2.column_dimensions["E"].width = 22
for col in ["F", "G", "H", "I"]:
    ws2.column_dimensions[col].width = 12

ws2.merge_cells("B2:I3")
ws2["B2"] = "Metas trimestrales · CTRL"
ws2["B2"].font = title_font
ws2["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
for r in range(2, 4):
    for c in range(2, 10):
        ws2.cell(row=r, column=c).fill = navy_fill

ws2.merge_cells("B4:I4")
ws2["B4"] = "Ajustar cada 3 meses en la reunión de dirección. Si un KPI lleva 3 meses en verde, subir la meta."
ws2["B4"].font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
ws2["B4"].alignment = Alignment(horizontal="left", indent=1)
ws2.cell(row=4, column=9).fill = PatternFill("solid", fgColor=TEAL_DARK)
for c in range(2, 10):
    ws2.cell(row=4, column=c).fill = PatternFill("solid", fgColor=TEAL_DARK)

ws2.row_dimensions[2].height = 20
ws2.row_dimensions[3].height = 20
ws2.row_dimensions[4].height = 22

# Headers
headers = ["#", "KPI", "Unidad", "Responsable", "Q1", "Q2", "Q3", "Q4"]
for i, h in enumerate(headers, start=2):
    cell = ws2.cell(row=6, column=i, value=h)
    cell.font = header_font
    cell.fill = PatternFill("solid", fgColor=TEAL_DARK)
    cell.alignment = center
    cell.border = border_all
ws2.row_dimensions[6].height = 24

# Data — KPIs and default goals
# Each row: (id, name, unit, owner, q1, q2, q3, q4, is_percent_or_count, direction: "higher"/"lower")
kpis = [
    # group label
    ("GROUP", "EMPRESA — estructura organizacional"),
    ("E1", "Tiempo de socios en estrategia (vs. operación)", "%", "Socios", 0.50, 0.55, 0.60, 0.60, "pct", "higher"),
    ("E2", "Decisiones trancadas por contradicción entre socios", "semanal", "Project Manager", 2, 1, 0, 0, "int", "lower"),
    ("E3", "Proyectos activos cargados en el tablero", "%", "Project Manager", 0.80, 0.95, 1.00, 1.00, "pct", "higher"),
    ("E4", "Tiempo de respuesta a clientes (operativo)", "horas", "Project Manager", 48, 36, 24, 24, "hrs", "lower"),
    ("E5", "Asistencia a reuniones fijas del mes", "%", "Project Manager", 0.90, 0.95, 1.00, 1.00, "pct", "higher"),

    ("GROUP", "SOCIOS — José y Valeria"),
    ("S1", "Nuevas cuentas cerradas en el trimestre", "cuentas", "Valeria", 2, 3, 3, 4, "int", "higher"),
    ("S2", "Margen promedio por proyecto", "%", "Valeria", 0.25, 0.28, 0.30, 0.30, "pct", "higher"),
    ("S3", "Clientes recurrentes (retención)", "%", "José", 0.75, 0.80, 0.80, 0.85, "pct", "higher"),

    ("GROUP", "DIRECCIÓN CREATIVA — Fiorella"),
    ("DC1", "Piezas aprobadas a la primera revisión", "%", "Dirección Creativa", 0.60, 0.65, 0.70, 0.75, "pct", "higher"),
    ("DC2", "Calendarios creativos cerrados antes del día 25", "%", "Dirección Creativa", 0.80, 0.90, 1.00, 1.00, "pct", "higher"),
    ("DC3", "Reuniones creativas semanales cumplidas", "%", "Dirección Creativa", 0.90, 1.00, 1.00, 1.00, "pct", "higher"),

    ("GROUP", "PROJECT MANAGER — Laura"),
    ("PM1", "Proyectos entregados en fecha comprometida", "%", "Project Manager", 0.85, 0.90, 0.95, 0.95, "pct", "higher"),
    ("PM2", "Proyectos dentro del presupuesto operativo", "%", "Project Manager", 0.80, 0.85, 0.90, 0.90, "pct", "higher"),
    ("PM3", "Tiempo promedio de respuesta a clientes", "horas", "Project Manager", 48, 36, 24, 24, "hrs", "lower"),
    ("PM4", "Tablero de proyectos actualizado al día", "%", "Project Manager", 0.90, 1.00, 1.00, 1.00, "pct", "higher"),

    ("GROUP", "ADMINISTRACIÓN — Nueva contratación"),
    ("AD1", "Días promedio de cobro (DSO)", "días", "Administración", 45, 35, 30, 30, "days", "lower"),
    ("AD2", "Pagos a proveedores en fecha", "%", "Administración", 0.90, 0.95, 1.00, 1.00, "pct", "higher"),
    ("AD3", "Entregables al Drive del cliente en <48h", "%", "Administración", 0.85, 0.95, 1.00, 1.00, "pct", "higher"),
    ("AD4", "Cierre financiero semanal entregado", "%", "Administración", 0.90, 1.00, 1.00, 1.00, "pct", "higher"),

    ("GROUP", "COMMUNITY MANAGERS — Valeria CM + equipo"),
    ("CM1", "Publicaciones entregadas según calendario", "%", "CM por cuenta", 0.95, 1.00, 1.00, 1.00, "pct", "higher"),
    ("CM2", "Tiempo de respuesta a DMs y comentarios", "horas", "CM por cuenta", 24, 18, 12, 12, "hrs", "lower"),
    ("CM3", "Engagement promedio por cuenta", "%", "CM por cuenta", 0.03, 0.035, 0.04, 0.045, "pct", "higher"),
    ("CM4", "Reporte mensual entregado antes del día 5", "%", "CM por cuenta", 0.90, 1.00, 1.00, 1.00, "pct", "higher"),
]

row = 7
kpi_rows_on_metas = {}  # id -> row in metas sheet
for item in kpis:
    if item[0] == "GROUP":
        ws2.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        cell = ws2.cell(row=row, column=2, value=item[1])
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for c in range(2, 10):
            ws2.cell(row=row, column=c).fill = PatternFill("solid", fgColor=NAVY)
        ws2.row_dimensions[row].height = 22
        row += 1
        continue
    id_, name, unit, owner, q1, q2, q3, q4, kind, direction = item
    ws2.cell(row=row, column=2, value=id_).font = Font(name="Calibri", size=10, bold=True, color=TEAL_DARK)
    ws2.cell(row=row, column=2).alignment = center
    ws2.cell(row=row, column=3, value=name).font = body_font
    ws2.cell(row=row, column=3).alignment = left
    ws2.cell(row=row, column=4, value=unit).font = muted_font
    ws2.cell(row=row, column=4).alignment = center
    ws2.cell(row=row, column=5, value=owner).font = body_font
    ws2.cell(row=row, column=5).alignment = left
    for i, q in enumerate([q1, q2, q3, q4]):
        c = ws2.cell(row=row, column=6+i, value=q)
        c.font = body_font
        c.alignment = center
        if kind == "pct":
            c.number_format = "0%"
        elif kind == "int":
            c.number_format = "0"
        else:
            c.number_format = "0"
    for c in range(2, 10):
        ws2.cell(row=row, column=c).border = border_all
        if row % 2 == 0:
            ws2.cell(row=row, column=c).fill = softbg_fill
    ws2.row_dimensions[row].height = 22
    kpi_rows_on_metas[id_] = row
    row += 1

# ============================================================
# HOJA 3 — DATOS MENSUALES
# ============================================================
ws3 = wb.create_sheet("Datos mensuales")
ws3.sheet_view.showGridLines = False

ws3.column_dimensions["A"].width = 2
ws3.column_dimensions["B"].width = 8
ws3.column_dimensions["C"].width = 44
ws3.column_dimensions["D"].width = 11
for i in range(5, 17):  # 12 months cols E..P
    ws3.column_dimensions[get_column_letter(i)].width = 10
ws3.column_dimensions["Q"].width = 13  # Meta Q vigente
ws3.column_dimensions["R"].width = 13  # Promedio

ws3.merge_cells("B2:R3")
ws3["B2"] = "Datos mensuales · CTRL"
ws3["B2"].font = title_font
ws3["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
for r in range(2, 4):
    for c in range(2, 19):
        ws3.cell(row=r, column=c).fill = navy_fill

ws3.merge_cells("B4:R4")
ws3["B4"] = "Llenar al cierre de cada mes. Los colores se pintan solos según la meta del trimestre (hoja 'Metas trimestrales')."
ws3["B4"].font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
ws3["B4"].alignment = Alignment(horizontal="left", indent=1)
for c in range(2, 19):
    ws3.cell(row=4, column=c).fill = PatternFill("solid", fgColor=TEAL_DARK)

ws3.row_dimensions[2].height = 20
ws3.row_dimensions[3].height = 20
ws3.row_dimensions[4].height = 22

months = ["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"]
headers3 = ["#", "KPI", "Unidad"] + months + ["Meta Q actual", "Promedio anual"]
for i, h in enumerate(headers3, start=2):
    cell = ws3.cell(row=6, column=i, value=h)
    cell.font = header_font
    cell.fill = PatternFill("solid", fgColor=TEAL_DARK)
    cell.alignment = center
    cell.border = border_all
ws3.row_dimensions[6].height = 28

row = 7
kpi_rows_on_data = {}
for item in kpis:
    if item[0] == "GROUP":
        ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=18)
        cell = ws3.cell(row=row, column=2, value=item[1])
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for c in range(2, 19):
            ws3.cell(row=row, column=c).fill = PatternFill("solid", fgColor=NAVY)
        ws3.row_dimensions[row].height = 22
        row += 1
        continue
    id_, name, unit, owner, q1, q2, q3, q4, kind, direction = item
    ws3.cell(row=row, column=2, value=id_).font = Font(name="Calibri", size=10, bold=True, color=TEAL_DARK)
    ws3.cell(row=row, column=2).alignment = center
    ws3.cell(row=row, column=3, value=name).font = body_font
    ws3.cell(row=row, column=3).alignment = left
    ws3.cell(row=row, column=4, value=unit).font = muted_font
    ws3.cell(row=row, column=4).alignment = center
    # 12 monthly cells (empty, ready to fill)
    for m in range(12):
        c = ws3.cell(row=row, column=5+m)
        c.alignment = center
        c.border = border_all
        if kind == "pct":
            c.number_format = "0%"
        else:
            c.number_format = "0"
    # Meta Q actual — dynamic formula pulling from Metas based on current month
    meta_ref_row = kpi_rows_on_metas[id_]
    # CHOOSE(CEILING(MONTH(TODAY())/3,1), Q1, Q2, Q3, Q4)
    meta_formula = (
        f"=CHOOSE(CEILING(MONTH(TODAY())/3,1),"
        f"'Metas trimestrales'!F{meta_ref_row},"
        f"'Metas trimestrales'!G{meta_ref_row},"
        f"'Metas trimestrales'!H{meta_ref_row},"
        f"'Metas trimestrales'!I{meta_ref_row})"
    )
    mcell = ws3.cell(row=row, column=17, value=meta_formula)
    mcell.font = Font(name="Calibri", size=11, bold=True, color=NAVY)
    mcell.alignment = center
    mcell.border = border_all
    mcell.fill = PatternFill("solid", fgColor=TEAL_DARK)
    mcell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    if kind == "pct":
        mcell.number_format = "0%"
    else:
        mcell.number_format = "0"
    # Promedio anual
    avg_formula = f"=IFERROR(AVERAGE(E{row}:P{row}),\"\")"
    acell = ws3.cell(row=row, column=18, value=avg_formula)
    acell.font = body_font
    acell.alignment = center
    acell.border = border_all
    if kind == "pct":
        acell.number_format = "0%"
    else:
        acell.number_format = "0.0"
    # Row fill
    if row % 2 == 0:
        for c in range(2, 17):
            cell = ws3.cell(row=row, column=c)
            if cell.fill.fgColor.rgb not in ("00"+TEAL_DARK,):
                cell.fill = softbg_fill
    for c in range(2, 5):
        ws3.cell(row=row, column=c).border = border_all
    ws3.row_dimensions[row].height = 22
    kpi_rows_on_data[id_] = (row, direction, kind)
    row += 1

# Conditional formatting — apply per KPI row so meta reference is correct
for id_, (drow, direction, kind) in kpi_rows_on_data.items():
    data_range = f"E{drow}:P{drow}"
    meta_cell = f"$Q${drow}"
    if direction == "higher":
        green_rule = FormulaRule(
            formula=[f"AND(ISNUMBER(E{drow}),E{drow}>={meta_cell})"],
            fill=PatternFill("solid", fgColor=GREEN),
            font=Font(color=GREEN_TXT, bold=True),
        )
        amber_rule = FormulaRule(
            formula=[f"AND(ISNUMBER(E{drow}),E{drow}>={meta_cell}*0.8,E{drow}<{meta_cell})"],
            fill=PatternFill("solid", fgColor=AMBER),
            font=Font(color=AMBER_TXT, bold=True),
        )
        red_rule = FormulaRule(
            formula=[f"AND(ISNUMBER(E{drow}),E{drow}<{meta_cell}*0.8)"],
            fill=PatternFill("solid", fgColor=RED),
            font=Font(color=RED_TXT, bold=True),
        )
    else:  # lower is better
        green_rule = FormulaRule(
            formula=[f"AND(ISNUMBER(E{drow}),E{drow}<={meta_cell})"],
            fill=PatternFill("solid", fgColor=GREEN),
            font=Font(color=GREEN_TXT, bold=True),
        )
        amber_rule = FormulaRule(
            formula=[f"AND(ISNUMBER(E{drow}),E{drow}<={meta_cell}*1.25,E{drow}>{meta_cell})"],
            fill=PatternFill("solid", fgColor=AMBER),
            font=Font(color=AMBER_TXT, bold=True),
        )
        red_rule = FormulaRule(
            formula=[f"AND(ISNUMBER(E{drow}),E{drow}>{meta_cell}*1.25)"],
            fill=PatternFill("solid", fgColor=RED),
            font=Font(color=RED_TXT, bold=True),
        )
    ws3.conditional_formatting.add(data_range, green_rule)
    ws3.conditional_formatting.add(data_range, amber_rule)
    ws3.conditional_formatting.add(data_range, red_rule)

# Freeze header on data sheet
ws3.freeze_panes = "E7"

# ============================================================
# HOJA 4 — DASHBOARD
# ============================================================
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties

ws4 = wb.create_sheet("Dashboard")
ws4.sheet_view.showGridLines = False

# Column widths — 13 cols (B..N) for a clean 2-column card grid + charts
ws4.column_dimensions["A"].width = 1.5
col_widths = {"B":5,"C":16,"D":14,"E":5,"F":5,"G":16,"H":14,"I":5,"J":5,"K":16,"L":14,"M":5,"N":1.5}
for col, w in col_widths.items():
    ws4.column_dimensions[col].width = w

# Banner
ws4.merge_cells("B2:N2")
ws4["B2"] = "CTRL · Dashboard de KPIs"
ws4["B2"].font = Font(name="Calibri", size=22, bold=True, color="FFFFFF")
ws4["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=2)
for c in range(2, 15):
    ws4.cell(row=2, column=c).fill = navy_fill
ws4.row_dimensions[2].height = 40

ws4.merge_cells("B3:N3")
ws4["B3"] = "Preparado por EnLínea Solutions · Revisión mensual de dirección"
ws4["B3"].font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
ws4["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=2)
for c in range(2, 15):
    ws4.cell(row=3, column=c).fill = PatternFill("solid", fgColor=TEAL_DARK)
ws4.row_dimensions[3].height = 22

# Spacer
ws4.row_dimensions[4].height = 10

# Section: KPI cards
ws4.merge_cells("B5:N5")
ws4["B5"] = "LOS 5 KPIs DE EMPRESA"
ws4["B5"].font = Font(name="Calibri", size=11, bold=True, color=TEAL_DARK)
ws4["B5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws4.row_dimensions[5].height = 22

empresa_ids = ["E1", "E2", "E3", "E4", "E5"]
empresa_names = {
    "E1": "Tiempo socios en estrategia",
    "E2": "Decisiones trancadas",
    "E3": "Proyectos en tablero",
    "E4": "Tiempo respuesta clientes",
    "E5": "Asistencia a reuniones",
}
empresa_short = {
    "E1": "ESTRATEGIA",
    "E2": "DECISIONES",
    "E3": "TABLERO",
    "E4": "RESPUESTA",
    "E5": "REUNIONES",
}

# Card layout — 5 cards in a row: B:D, F:H, J:L then K row 2: B:D, F:H
# Card positions (top-left col, top-left row)
card_slots = [
    ("B", "D", 6),
    ("F", "H", 6),
    ("J", "L", 6),
    ("B", "D", 12),
    ("F", "H", 12),
]

def paint_card(ws, col_start, col_end, row_start, kid):
    """Render a KPI card: eyebrow label + big number + meta/estado footer."""
    drow, direction, kind = kpi_rows_on_data[kid]
    cs = col_start
    ce = col_end
    rs = row_start
    # Row 1 — eyebrow
    ws.merge_cells(f"{cs}{rs}:{ce}{rs}")
    cell = ws[f"{cs}{rs}"]
    cell.value = f"{kid}  ·  {empresa_short[kid]}"
    cell.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_idx in range(ord(cs)-64, ord(ce)-64+1):
        ws.cell(row=rs, column=c_idx).fill = navy_fill
    ws.row_dimensions[rs].height = 18

    # Row 2-3 — big number (último mes)
    ws.merge_cells(f"{cs}{rs+1}:{ce}{rs+2}")
    bignum = ws[f"{cs}{rs+1}"]
    bignum.value = f"=IFERROR(LOOKUP(2,1/('Datos mensuales'!E{drow}:P{drow}<>\"\"),'Datos mensuales'!E{drow}:P{drow}),\"—\")"
    bignum.font = Font(name="Calibri", size=28, bold=True, color=NAVY)
    bignum.alignment = Alignment(horizontal="center", vertical="center")
    if kind == "pct":
        bignum.number_format = "0%"
    else:
        bignum.number_format = "0"
    for c_idx in range(ord(cs)-64, ord(ce)-64+1):
        for rr in (rs+1, rs+2):
            cc = ws.cell(row=rr, column=c_idx)
            cc.fill = white_fill
    ws.row_dimensions[rs+1].height = 26
    ws.row_dimensions[rs+2].height = 22

    # Row 4 — label (nombre del KPI)
    ws.merge_cells(f"{cs}{rs+3}:{ce}{rs+3}")
    lbl = ws[f"{cs}{rs+3}"]
    lbl.value = empresa_names[kid]
    lbl.font = Font(name="Calibri", size=10, color=INK, italic=True)
    lbl.alignment = Alignment(horizontal="center", vertical="center")
    for c_idx in range(ord(cs)-64, ord(ce)-64+1):
        ws.cell(row=rs+3, column=c_idx).fill = white_fill
    ws.row_dimensions[rs+3].height = 18

    # Row 5 — footer: Meta | Estado
    meta_cell_ref = f"'Datos mensuales'!Q{drow}"
    ws.merge_cells(f"{cs}{rs+4}:{cs}{rs+4}")  # left part = meta
    # Split footer into 2 parts: left col = "Meta" text, right col = estado
    # Use cs as "Meta: X" and ce as estado
    meta_footer = ws[f"{cs}{rs+4}"]
    meta_footer.value = f"=\"Meta Q: \"&TEXT({meta_cell_ref},IF({meta_cell_ref}<1,\"0%\",\"0\"))"
    meta_footer.font = Font(name="Calibri", size=9, color="FFFFFF", bold=True)
    meta_footer.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # Middle col = empty spacer with same fill
    mid_col = chr(ord(cs)+1)
    ws[f"{mid_col}{rs+4}"].fill = PatternFill("solid", fgColor=TEAL_DARK)

    # Right col = estado
    est_cell = ws[f"{ce}{rs+4}"]
    # last value ref via same lookup pattern
    last_val = f"IFERROR(LOOKUP(2,1/('Datos mensuales'!E{drow}:P{drow}<>\"\"),'Datos mensuales'!E{drow}:P{drow}),\"\")"
    if direction == "higher":
        est_formula = (
            f"=IF(NOT(ISNUMBER({last_val})),\"—\","
            f"IF({last_val}>={meta_cell_ref},\"● OK\","
            f"IF({last_val}>={meta_cell_ref}*0.8,\"● WARN\",\"● FAIL\")))"
        )
    else:
        est_formula = (
            f"=IF(NOT(ISNUMBER({last_val})),\"—\","
            f"IF({last_val}<={meta_cell_ref},\"● OK\","
            f"IF({last_val}<={meta_cell_ref}*1.25,\"● WARN\",\"● FAIL\")))"
        )
    est_cell.value = est_formula
    est_cell.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    est_cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)

    for c_idx in range(ord(cs)-64, ord(ce)-64+1):
        ws.cell(row=rs+4, column=c_idx).fill = PatternFill("solid", fgColor=TEAL_DARK)
    ws.row_dimensions[rs+4].height = 18

# Paint all 5 cards
for kid, (cs, ce, rs) in zip(empresa_ids, card_slots):
    paint_card(ws4, cs, ce, rs, kid)

# Conditional formatting on card estado cells (pill text)
for kid, (cs, ce, rs) in zip(empresa_ids, card_slots):
    est_ref = f"{ce}{rs+4}"
    ws4.conditional_formatting.add(
        est_ref,
        FormulaRule(formula=[f'ISNUMBER(SEARCH("OK",{est_ref}))'],
                    fill=PatternFill("solid", fgColor=GREEN),
                    font=Font(color=GREEN_TXT, bold=True, size=9))
    )
    ws4.conditional_formatting.add(
        est_ref,
        FormulaRule(formula=[f'ISNUMBER(SEARCH("WARN",{est_ref}))'],
                    fill=PatternFill("solid", fgColor=AMBER),
                    font=Font(color=AMBER_TXT, bold=True, size=9))
    )
    ws4.conditional_formatting.add(
        est_ref,
        FormulaRule(formula=[f'ISNUMBER(SEARCH("FAIL",{est_ref}))'],
                    fill=PatternFill("solid", fgColor=RED),
                    font=Font(color=RED_TXT, bold=True, size=9))
    )

# Spacer
ws4.row_dimensions[17].height = 12
ws4.row_dimensions[18].height = 12

# Section header — Evolución mensual
ws4.merge_cells("B19:N19")
ws4["B19"] = "EVOLUCIÓN MENSUAL"
ws4["B19"].font = Font(name="Calibri", size=11, bold=True, color=TEAL_DARK)
ws4["B19"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws4.row_dimensions[19].height = 22

# 5 line charts — 2x3 grid below cards (anchored in rows 20+)
chart_positions = ["B20", "F20", "J20", "B36", "F36"]

for i, kid in enumerate(empresa_ids):
    drow, direction, kind = kpi_rows_on_data[kid]
    chart = LineChart()
    chart.title = empresa_names[kid]
    chart.style = 2
    chart.y_axis.title = None
    chart.x_axis.title = None
    chart.height = 6.5
    chart.width = 10.5
    chart.legend = None

    data_ref = Reference(ws3, min_col=5, min_row=drow, max_col=16, max_row=drow)
    cats_ref = Reference(ws3, min_col=5, min_row=6, max_col=16, max_row=6)
    chart.add_data(data_ref, titles_from_data=False)
    chart.set_categories(cats_ref)

    s = chart.series[0]
    s.graphicalProperties = GraphicalProperties(solidFill=TEAL_DARK)
    s.graphicalProperties.line = LineProperties(solidFill=TEAL_DARK, w=22000)

    ws4.add_chart(chart, chart_positions[i])

# Spacer before summary
for rr in range(50, 54):
    ws4.row_dimensions[rr].height = 8

# Summary table — Detalle por KPI
r_summary = 54
ws4.merge_cells(start_row=r_summary, start_column=2, end_row=r_summary, end_column=14)
ws4.cell(row=r_summary, column=2, value="DETALLE · ÚLTIMO MES CON DATOS").font = Font(name="Calibri", size=11, bold=True, color=TEAL_DARK)
ws4.cell(row=r_summary, column=2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws4.row_dimensions[r_summary].height = 22

# Merge summary columns into logical groups
# B = ID (narrow), C:D = KPI name, E:F = Responsable, G = Meta, H = Último, I = Prom, J:K = Estado
sum_header_map = [
    ("B", "B", "ID"),
    ("C", "E", "KPI"),
    ("F", "G", "Responsable"),
    ("H", "H", "Meta Q"),
    ("I", "I", "Último"),
    ("J", "J", "Prom año"),
    ("K", "N", "Estado"),
]
hrow = r_summary + 1
for cs, ce, title in sum_header_map:
    ws4.merge_cells(f"{cs}{hrow}:{ce}{hrow}")
    cell = ws4[f"{cs}{hrow}"]
    cell.value = title
    cell.font = header_font
    cell.fill = PatternFill("solid", fgColor=TEAL_DARK)
    cell.alignment = center
    for c_idx in range(ord(cs)-64, ord(ce)-64+1):
        ws4.cell(row=hrow, column=c_idx).fill = PatternFill("solid", fgColor=TEAL_DARK)
        ws4.cell(row=hrow, column=c_idx).border = border_all
ws4.row_dimensions[hrow].height = 24

for i, kid in enumerate(empresa_ids):
    drow, direction, kind = kpi_rows_on_data[kid]
    rr = hrow + 1 + i

    ws4.merge_cells(f"B{rr}:B{rr}")
    ws4[f"B{rr}"] = kid
    ws4[f"B{rr}"].font = Font(name="Calibri", size=10, bold=True, color=TEAL_DARK)
    ws4[f"B{rr}"].alignment = center

    ws4.merge_cells(f"C{rr}:E{rr}")
    ws4[f"C{rr}"] = empresa_names[kid]
    ws4[f"C{rr}"].font = body_font
    ws4[f"C{rr}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws4.merge_cells(f"F{rr}:G{rr}")
    ws4[f"F{rr}"] = f"='Metas trimestrales'!E{kpi_rows_on_metas[kid]}"
    ws4[f"F{rr}"].font = body_font
    ws4[f"F{rr}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws4[f"H{rr}"] = f"='Datos mensuales'!Q{drow}"
    ws4[f"H{rr}"].alignment = center
    ws4[f"H{rr}"].font = Font(name="Calibri", size=11, bold=True, color=NAVY)

    ws4[f"I{rr}"] = f"=IFERROR(LOOKUP(2,1/('Datos mensuales'!E{drow}:P{drow}<>\"\"),'Datos mensuales'!E{drow}:P{drow}),\"—\")"
    ws4[f"I{rr}"].alignment = center
    ws4[f"I{rr}"].font = body_font

    ws4[f"J{rr}"] = f"='Datos mensuales'!R{drow}"
    ws4[f"J{rr}"].alignment = center
    ws4[f"J{rr}"].font = body_font

    ws4.merge_cells(f"K{rr}:N{rr}")
    # Estado pill
    if direction == "higher":
        estado_formula = (
            f"=IF(NOT(ISNUMBER(I{rr})),\"—\","
            f"IF(I{rr}>=H{rr},\"● CUMPLE META\","
            f"IF(I{rr}>=H{rr}*0.8,\"● CERCA (≥80%)\",\"● POR DEBAJO (<80%)\")))"
        )
    else:
        estado_formula = (
            f"=IF(NOT(ISNUMBER(I{rr})),\"—\","
            f"IF(I{rr}<=H{rr},\"● CUMPLE META\","
            f"IF(I{rr}<=H{rr}*1.25,\"● CERCA (≤125%)\",\"● POR DEBAJO (>125%)\")))"
        )
    ws4[f"K{rr}"] = estado_formula
    ws4[f"K{rr}"].font = Font(name="Calibri", size=10, bold=True)
    ws4[f"K{rr}"].alignment = center

    # Number formats
    if kind == "pct":
        ws4[f"H{rr}"].number_format = "0%"
        ws4[f"I{rr}"].number_format = "0%"
        ws4[f"J{rr}"].number_format = "0%"
    else:
        ws4[f"H{rr}"].number_format = "0"
        ws4[f"I{rr}"].number_format = "0"
        ws4[f"J{rr}"].number_format = "0.0"

    # Row styling — alternating fill + borders
    fill_color = BG_SOFT if i % 2 == 0 else "FFFFFF"
    for c_idx in range(2, 15):
        cell = ws4.cell(row=rr, column=c_idx)
        cell.border = border_all
        if cell.fill.fgColor.rgb in (None, "00000000"):
            cell.fill = PatternFill("solid", fgColor=fill_color)
    ws4.row_dimensions[rr].height = 24

# Conditional formatting on estado column K of summary (full merged range)
estado_range = f"K{hrow+1}:K{hrow+len(empresa_ids)}"
ws4.conditional_formatting.add(
    estado_range,
    FormulaRule(formula=[f'ISNUMBER(SEARCH("CUMPLE",K{hrow+1}))'],
                fill=PatternFill("solid", fgColor=GREEN),
                font=Font(color=GREEN_TXT, bold=True))
)
ws4.conditional_formatting.add(
    estado_range,
    FormulaRule(formula=[f'ISNUMBER(SEARCH("CERCA",K{hrow+1}))'],
                fill=PatternFill("solid", fgColor=AMBER),
                font=Font(color=AMBER_TXT, bold=True))
)
ws4.conditional_formatting.add(
    estado_range,
    FormulaRule(formula=[f'ISNUMBER(SEARCH("DEBAJO",K{hrow+1}))'],
                fill=PatternFill("solid", fgColor=RED),
                font=Font(color=RED_TXT, bold=True))
)

# Footer
r_foot = hrow + len(empresa_ids) + 3
ws4.merge_cells(f"B{r_foot}:N{r_foot}")
ws4[f"B{r_foot}"] = "Preparado por EnLínea Solutions · Juan David Valdés · juandavidvaldes2@gmail.com"
ws4[f"B{r_foot}"].font = Font(name="Calibri", size=9, italic=True, color=MUTED)
ws4[f"B{r_foot}"].alignment = Alignment(horizontal="center", vertical="center")

wb.save(OUT)
print(f"Saved {OUT}")

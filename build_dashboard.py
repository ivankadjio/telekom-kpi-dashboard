from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule

wb = Workbook()
ws = wb.active
ws.title = "Dashboard"
data = wb.create_sheet("Daten")

rows = [
["Anschluss_ID","Stadt","Technologie","Status","Bandbreite_Mbit"],
["ANS-001","Duisburg","Glasfaser","Aktiv",1000],
["ANS-002","Düsseldorf","Glasfaser","Aktiv",1000],
["ANS-003","Essen","DSL","Aktiv",250],
["ANS-004","Oberhausen","Glasfaser","Geplant",1000],
["ANS-005","Duisburg","Mobilfunk","Aktiv",300],
["ANS-006","Düsseldorf","Glasfaser","Störung",1000],
["ANS-007","Mülheim","DSL","Wartung",100],
["ANS-008","Duisburg","Kabel","Aktiv",500],
["ANS-009","Düsseldorf","Glasfaser","Geplant",1000],
["ANS-010","Essen","DSL","Aktiv",50],
["ANS-011","Duisburg","Glasfaser","Aktiv",1000],
["ANS-012","Düsseldorf","Mobilfunk","Aktiv",300],
["ANS-013","Essen","Glasfaser","Aktiv",1000],
["ANS-014","Oberhausen","DSL","Geplant",250],
["ANS-015","Duisburg","Glasfaser","Störung",1000],
["ANS-016","Duisburg","Glasfaser","Aktiv",1000],
["ANS-017","Düsseldorf","DSL","Aktiv",250],
["ANS-018","Essen","Mobilfunk","Aktiv",300],
["ANS-019","Duisburg","DSL","Wartung",100],
["ANS-020","Düsseldorf","Glasfaser","Aktiv",1000],
["ANS-021","Oberhausen","Glasfaser","Aktiv",1000],
["ANS-022","Mülheim","Glasfaser","Geplant",1000],
["ANS-023","Duisburg","Mobilfunk","Aktiv",300],
["ANS-024","Essen","Kabel","Aktiv",500],
["ANS-025","Düsseldorf","Kabel","Wartung",500],
["ANS-026","Duisburg","Glasfaser","Geplant",1000],
["ANS-027","Essen","Glasfaser","Störung",1000],
["ANS-028","Oberhausen","Mobilfunk","Aktiv",300],
["ANS-029","Düsseldorf","Glasfaser","Aktiv",1000],
["ANS-030","Mülheim","DSL","Aktiv",100],
]
for r in rows: data.append(r)
hdr = PatternFill("solid", fgColor="1F4E79")
for c in data[1]:
    c.fill = hdr; c.font = Font(bold=True, color="FFFFFF")
data.freeze_panes = "A2"
data.auto_filter.ref = f"A1:E{len(rows)}"
for col,w in zip("ABCDE",[14,16,14,12,16]): data.column_dimensions[col].width = w

n = len(rows)
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
ws.print_title_rows = '1:2'
for col,w in zip("ABCDEFGH",[26,16,4,26,16,4,26,16]): ws.column_dimensions[col].width = w

ws.merge_cells("A1:H1")
c = ws["A1"]; c.value = "Telekom KPI Dashboard"
c.font = Font(bold=True, size=18, color="1F4E79"); c.alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 30
ws.merge_cells("A2:H2")
ws["A2"] = "Alle Zahlen sind Excel-Formeln und aktualisieren sich automatisch, wenn sich die Daten ändern."
ws["A2"].font = Font(italic=True, color="595959")

thin = Border(*[Side(style="thin", color="B4C6E7")]*4)
def kpi(cell_label, cell_value, label, formula, fill, fmt=None):
    ws[cell_label] = label
    ws[cell_label].font = Font(bold=True, color="FFFFFF")
    ws[cell_label].fill = PatternFill("solid", fgColor=fill)
    ws[cell_label].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws[cell_label].border = thin
    ws[cell_value] = formula
    ws[cell_value].font = Font(bold=True, size=20, color="1F4E79")
    ws[cell_value].alignment = Alignment(horizontal="center", vertical="center")
    ws[cell_value].border = thin
    if fmt: ws[cell_value].number_format = fmt

ws.row_dimensions[4].height = 28; ws.row_dimensions[5].height = 36
kpi("A4","A5","Anschlüsse gesamt", f"=COUNTA(Daten!A2:A{n})", "1F4E79")
kpi("B4","B5","Aktiv", f'=COUNTIF(Daten!D2:D{n},"Aktiv")', "2E7D32")
kpi("D4","D5","Störung", f'=COUNTIF(Daten!D2:D{n},"Störung")', "C62828")
kpi("E4","E5","Geplant", f'=COUNTIF(Daten!D2:D{n},"Geplant")', "1565C0")
kpi("G4","G5","Ø Bandbreite (Mbit/s)", f"=ROUND(AVERAGE(Daten!E2:E{n}),0)", "6A1B9A")
kpi("H4","H5","Störungsquote", f'=COUNTIF(Daten!D2:D{n},"Störung")/COUNTA(Daten!A2:A{n})', "EF6C00", "0.0%")
# conditional formatting on fault rate
ws.conditional_formatting.add("H5", CellIsRule(operator="greaterThan", formula=["0.1"],
    fill=PatternFill("solid", fgColor="FCE4E4"), font=Font(bold=True, color="C62828", size=20)))

def table(start_row, title, items, formula_template):
    ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=13, color="1F4E79")
    r = start_row+1
    for name in items:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=formula_template.format(name=name))
        ws.cell(row=r, column=1).border = thin; ws.cell(row=r, column=2).border = thin
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="center")
        r += 1
    return start_row+1, r-1

s1,e1 = table(7, "Anschlüsse pro Stadt", ["Duisburg","Düsseldorf","Essen","Oberhausen","Mülheim"],
              '=COUNTIF(Daten!$B$2:$B$%d,"{name}")' % n)
# technologie table in D/E
ws.cell(row=7, column=4, value="Anschlüsse pro Technologie").font = Font(bold=True, size=13, color="1F4E79")
tech = ["Glasfaser","DSL","Mobilfunk","Kabel"]
for i,name in enumerate(tech):
    r = 8+i
    ws.cell(row=r, column=4, value=name).border = thin
    c = ws.cell(row=r, column=5, value=f'=COUNTIF(Daten!$C$2:$C${n},"{name}")')
    c.border = thin; c.alignment = Alignment(horizontal="center")
ws.cell(row=7, column=7, value="Ø Bandbreite pro Stadt").font = Font(bold=True, size=13, color="1F4E79")
for i,name in enumerate(["Duisburg","Düsseldorf","Essen","Oberhausen","Mülheim"]):
    r = 8+i
    ws.cell(row=r, column=7, value=name).border = thin
    c = ws.cell(row=r, column=8, value=f'=ROUND(AVERAGEIF(Daten!$B$2:$B${n},"{name}",Daten!$E$2:$E${n}),0)')
    c.border = thin; c.alignment = Alignment(horizontal="center")

chart = BarChart(); chart.type = "col"; chart.title = "Anschlüsse pro Stadt"
chart.y_axis.title = "Anzahl"; chart.legend = None; chart.height = 6.5; chart.width = 11
chart.add_data(Reference(ws, min_col=2, min_row=s1, max_row=e1), titles_from_data=False)
chart.set_categories(Reference(ws, min_col=1, min_row=s1, max_row=e1))
chart.shape = 4
ws.add_chart(chart, "A14")

pie = PieChart(); pie.title = "Anteil pro Technologie"; pie.height = 6.5; pie.width = 11
pie.add_data(Reference(ws, min_col=5, min_row=8, max_row=11), titles_from_data=False)
pie.set_categories(Reference(ws, min_col=4, min_row=8, max_row=11))
ws.add_chart(pie, "E14")

ws.merge_cells("A30:H31")
ws["A30"] = "So funktioniert es: Blatt „Daten“ ändern (z. B. einen Status auf „Störung“ setzen) → alle KPIs, Tabellen und Diagramme auf diesem Dashboard aktualisieren sich automatisch."
ws["A30"].alignment = Alignment(wrap_text=True, vertical="top")
ws["A30"].font = Font(italic=True, color="595959")

wb.save("/home/hatch/workspace/your_files/telekom-kpi-dashboard/Telekom-KPI-Dashboard.xlsx")
print("saved")

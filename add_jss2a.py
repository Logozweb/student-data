import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

wb_path = "Student_Data.xlsx"

if not os.path.exists(wb_path):
    wb = openpyxl.Workbook()
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])
else:
    wb = openpyxl.load_workbook(wb_path)

students_jss2a = [
    (1, "ADI FAVOUR", ""),
    (2, "ABANG ZACHARY", ""),
    (3, "ABUA SIMON", ""),
    (4, "AJIE ENOCH", ""),
    (5, "ACHUA GLORY", ""),
    (6, "AWA JANETH", ""),
    (7, "ATTA RUTH", ""),
    (8, "ASU CYRIQUE", ""),
    (9, "ATTA PROVIDENCE", ""),
    (10, "AKWA MAXWELL", ""),
    (11, "BANKONG GIFT", ""),
    (12, "EGBUDU JAMES", ""),
    (13, "EMU GODSTIME", ""),
    (14, "EDRAH PAULINA", ""),
    (15, "ENYIA MARY", ""),
    (16, "EWA PIUS", ""),
    (17, "EKECHI PEACE", ""),
    (18, "EJA KONO JOHN", ""),
    (19, "EJAH JULIET", ""),
    (20, "KAKWA FAVOUR", ""),
    (21, "KEKONG RAPHAEL", ""),
    (22, "KAKWA FORTUNE", ""),
    (23, "NCHA LEO OKIBE", ""),
    (24, "NCHA PURITY", ""),
    (25, "OSHITA TESTIMONY", ""),
    (26, "OWEH ASSURANCE", ""),
    (27, "OKPANDO GODSWILL", ""),
    (28, "OGBE GODWILL", ""),
    (29, "OTU PAUL", ""),
    (30, "OMINI SAMUEL", ""),
    (31, "OGAR PRAISEGOD", ""),
    (32, "ODU MARY", ""),
    (33, "OKAN REJOICE", ""),
    (34, "OBI PRAISE", ""),
    (35, "ODU NANIA", ""),
    (36, "ODU CHRISTIAN", ""),
    (37, "OBI POSSIBLE", ""),
    (38, "PETER ALICE", ""),
    (39, "SOLOMON NICE", ""),
    (40, "SAMUEL OSOWO-OKIBE", ""),
    (41, "OSANG COLLINS", "")
]

sheet_title = "JSS 2A"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "JSS 2A - CLASS REGISTER"
title_cell.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
title_cell.fill = PatternFill(start_color="1E4D2B", end_color="1E4D2B", fill_type="solid")
title_cell.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30

# Table Headers
headers = ["S/N", "NAMES", "SEX"]
for col_num, header in enumerate(headers, 1):
    cell = ws.cell(row=2, column=col_num)
    cell.value = header
    cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color="2D6A4F", end_color="2D6A4F", fill_type="solid")
    cell.alignment = Alignment(horizontal="center" if col_num != 2 else "left", vertical="center")
ws.row_dimensions[2].height = 24

# Thin border & zebra fill
thin = Side(border_style="thin", color="CCCCCC")
border = Border(top=thin, left=thin, right=thin, bottom=thin)
zebra_fill = PatternFill(start_color="F7FAF8", end_color="F7FAF8", fill_type="solid")

for r_idx, (sn, name, sex) in enumerate(students_jss2a, 3):
    ws.row_dimensions[r_idx].height = 20
    
    c1 = ws.cell(row=r_idx, column=1, value=sn)
    c2 = ws.cell(row=r_idx, column=2, value=name)
    c3 = ws.cell(row=r_idx, column=3, value=sex)
    
    c1.alignment = Alignment(horizontal="center", vertical="center")
    c2.alignment = Alignment(horizontal="left", vertical="center")
    c3.alignment = Alignment(horizontal="center", vertical="center")
    
    for c in [c1, c2, c3]:
        c.font = Font(name="Calibri", size=11)
        c.border = border
        if r_idx % 2 == 0:
            c.fill = zebra_fill

ws.column_dimensions['A'].width = 8
ws.column_dimensions['B'].width = 38
ws.column_dimensions['C'].width = 15

wb.save(wb_path)
print(f"Saved {len(students_jss2a)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

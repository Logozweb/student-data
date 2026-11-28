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

students_sss3_science = [
    (1, "ABANG PAULINA", ""),
    (2, "ABANG MAGDALENE", ""),
    (3, "ABANG GOODNESS KONO I", ""),
    (4, "ADAH WISDOM", ""),
    (5, "ADI GRACE", ""),
    (6, "AYI PRECIOUS", ""),
    (7, "AYIMBA PROSPER", ""),
    (8, "BASSEY FORTUNE", ""),
    (9, "BERNARD NEWJOHN", ""),
    (10, "DANIEL WISDOM", ""),
    (11, "EJAH MARIA", ""),
    (12, "EGEDE FAVOUR", ""),
    (13, "ENU JOSEPH", ""),
    (14, "ENYIA BERNARD", ""),
    (15, "ETTA JOSEPH", ""),
    (16, "EWA MONICA JIE", ""),
    (17, "EWA SARAH", ""),
    (18, "JAMES GLORY", ""),
    (19, "KEKONG ANTHONIA", ""),
    (20, "NKU REBECCA", ""),
    (21, "OBI JUSTINA", ""),
    (22, "ODU TREASURE", ""),
    (23, "OJONG COURAGE", ""),
    (24, "OSANG EMMANUELLA", ""),
    (25, "OSANG EMMANUEL", ""),
    (26, "OSHITA EXODUS", ""),
    (27, "ODEY FRANCIS", ""),
    (28, "OGAR PETER", ""),
    (29, "UBUA FAVOUR", ""),
    (30, "EWA MILDRED", ""),
    (31, "JOHN DESIRE", ""),
    (32, "ENYIA HANNAH", ""),
    (33, "OFRE BRIGHT", "")
]

sheet_title = "SSS 3 SCIENCE"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "SSS 3 SCIENCE - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_sss3_science, 3):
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
print(f"Saved {len(students_sss3_science)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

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

students_sss2b = [
    (1, "ABANG ALICE", ""),
    (2, "ABANG ANITA", ""),
    (3, "ABUA HONEST", ""),
    (4, "ACHUA GOODNESS", ""),
    (5, "AKAN KEN CHARLES", ""),
    (6, "DICKSON DESIRE", ""),
    (7, "DIWA ROSEMARY AKPE", ""),
    (8, "EDOR MARY-CARO KONO", ""),
    (9, "EDOR SUCCESS", ""),
    (10, "EDOR GRACE NKEM", ""),
    (11, "EGBOH CHRISTIANA", ""),
    (12, "EJAH SARAH", ""),
    (13, "KAYODE DOMINION USIE", ""),
    (14, "KEKONG DEVINE KENWA", ""),
    (15, "MKPE GODWIN OCHIM", ""),
    (16, "MKPE MARIA KONO", ""),
    (17, "NKU JAMES", ""),
    (18, "OBEY BLESSING", ""),
    (19, "OBI PROMISE UKI", ""),
    (20, "ODU PHILIP", ""),
    (21, "OFFRE DAVID UKI", ""),
    (22, "OFFRE THERESSA NJURE", ""),
    (23, "OKPANDO HENRY CHINEDU", ""),
    (24, "OBU THANKGOD MKPE", ""),
    (25, "OLUWATOSIN ELIZABETH DATUN", ""),
    (26, "ONABE BRIGHT KENWA", ""),
    (27, "ONABE GIFT OKA", ""),
    (28, "ONELE ESTHER", ""),
    (29, "OMANG MONALISA", ""),
    (30, "OSANG BLESSING NJURE", ""),
    (31, "EWA JULIET NJURE", ""),
    (32, "SUNDAY PROMISE UDUAK", ""),
    (33, "EDOR ANDREW GIFT", ""),
    (34, "EDOR MARTINS OBI", ""),
    (35, "ACHUA EMMANUEL OKIBE", "")
]

sheet_title = "SSS 2B"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "SSS 2B - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_sss2b, 3):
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
print(f"Saved {len(students_sss2b)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

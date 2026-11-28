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

students_jss2b = [
    (1, "ABANG JUDITH", ""),
    (2, "ABANG WILLIAM", ""),
    (3, "AGBOR SUCCESS", ""),
    (4, "ANTHONY SAMUEL AKPE", ""),
    (5, "ALABI EMMANUEL UFEH", ""),
    (6, "BISONG PAUL", ""),
    (7, "EMMANUEL POSSIBLE", ""),
    (8, "ENYIA GOD'STIME", ""),
    (9, "ENYIA MARTHA", ""),
    (10, "ENYIA NANCY", ""),
    (11, "EWA CHRISTABEL", ""),
    (12, "EWA FAVOUR", ""),
    (13, "FRED PRECIOUS", ""),
    (14, "KEKONG ANNABEL", ""),
    (15, "EWA GIFT", ""),
    (16, "KEKONG SUCCESS", ""),
    (17, "FABIAN PETER", ""),
    (18, "MKPAN MARIA", ""),
    (19, "OBI MARY", ""),
    (20, "ODEY PAUL", ""),
    (21, "ODOK DESIRE", ""),
    (22, "ODU ANTHONY", ""),
    (23, "ODU EMMANUEL", ""),
    (24, "OJONG BLESSING", ""),
    (25, "OGAR DESTINY", ""),
    (26, "ODEY GODWIN", ""),
    (27, "OMAH BRIGHT", ""),
    (28, "OSHITA DEBORAH", ""),
    (29, "OSHITA GODSWILL", ""),
    (30, "OWEH EMMANUEL", ""),
    (31, "OWEH KNOWLEDGE", ""),
    (32, "PROSPER PAUL", ""),
    (33, "EWA ZACHARY", ""),
    (34, "ABANG CORNELIA DELIGHT", ""),
    (35, "DIBANG DIVINE UFEH", ""),
    (36, "EGBORSIM CONFIDENCE", ""),
    (37, "EWA NELSON OKIBE", ""),
    (38, "EGBUDU GOODNESS KONO", ""),
    (39, "JOHN CHRISTABEL NKWA", ""),
    (40, "KEKONG ANTHONIA KIJIE", ""),
    (41, "WISDOM SUNDAY", ""),
    (42, "OMANG MICHAEL", ""),
    (43, "OTUKPA FIDELIS", ""),
    (44, "EDOR BLESSING", ""),
    (45, "EKWO ISSABELA KONO", "")
]

sheet_title = "JSS 2B"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "JSS 2B - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_jss2b, 3):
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
print(f"Saved {len(students_jss2b)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

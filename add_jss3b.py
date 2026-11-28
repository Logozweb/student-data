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

students_jss3b = [
    (1, "ABANG NVAMI NJURE", ""),
    (2, "ABANG THOMAS KENWA", ""),
    (3, "ABUA MICHAEL", ""),
    (4, "ACHUA ELIZABETH NJURE", ""),
    (5, "AGBOR GODSWILL KONO", ""),
    (6, "BANA TREASURE NJURE", ""),
    (7, "BRYAN OSANG USIE", ""),
    (8, "DAVID MONICA OTUWU-OTSI", ""),
    (9, "EBIATE SUNDAY OLOM", ""),
    (10, "EBU MONICA", ""),
    (11, "EKPO DANIEL OJO", ""),
    (12, "IYAH ANNA BLESSING", ""),
    (13, "ENYIA DESTINY OKIBE", ""),
    (14, "ENYIA JULIET", ""),
    (15, "ENYIA ROBERT SUCCESS", ""),
    (16, "ENYIA SOLOMON UFEH", ""),
    (17, "ENYIA VICTORY OKPUO", ""),
    (18, "ESHUA MARGARET ALOKA", ""),
    (19, "EWA JOSEPH OSIOPE", ""),
    (20, "EWA JOSHUA KENWA", ""),
    (21, "EWA MOSES KONO", ""),
    (22, "FESTUS MESHACH ELECHI", ""),
    (23, "GIDEON BANKONG EWAKU", ""),
    (24, "KIDZU SUCCESS AYOMIDE", ""),
    (25, "INNOCENT MIRACLE", ""),
    (26, "ISHADU EDWARD MOSES", ""),
    (27, "MBANG MELODY FEDRICK", ""),
    (28, "OBED SAMUEL NJURE", ""),
    (29, "OBI EMMANUEL BUBU", ""),
    (30, "ODU MIRACLE KIJIE", ""),
    (31, "ODU CHARITY MBUE", ""),
    (32, "OGAR GOODNESS KONO", ""),
    (33, "OSANG BLESSING NJURE", ""),
    (34, "OSANG BRIDGET ERUE", ""),
    (35, "OSANG CECILIA", ""),
    (36, "ONABE MARY EYERE", ""),
    (37, "OSANG JOHN VICTOR", ""),
    (38, "SIMILO JOHN UKI", ""),
    (39, "KAKWA HELEN UNYODITE", ""),
    (40, "JOHN BLESSING NJURE", ""),
    (41, "JOSEPH FAVOUR UZOMA", ""),
    (42, "OBEY ZEAL BENNFEH", ""),
    (43, "EWA JOSHUA KIJIE", ""),
    (44, "EDOR RAYMOND ESHIU", ""),
    (45, "ORIM GRACE", ""),
    (46, "EWA THERESA ZUMUNSHUA", ""),
    (47, "ABUA KELVIN", ""),
    (48, "ODU BELOVED OTU", ""),
    (49, "UBUA HENRY EYERE", ""),
    (50, "PATRICK BARNABAS EKWO-NJI", "")
]

sheet_title = "JSS 3B"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "JSS 3B - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_jss3b, 3):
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
print(f"Saved {len(students_jss3b)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

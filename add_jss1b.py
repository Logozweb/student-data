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

students_jss1b = [
    (1, "COLUMBA PRECIOUS", "FEMALE"),
    (2, "MICHEAL FAVOUR", "FEMALE"),
    (3, "OBI GOODNESS OKIBE", "FEMALE"),
    (4, "CHRISTOPHER FAITH", "FEMALE"),
    (5, "OWEH JULIANA", "FEMALE"),
    (6, "ENYIA PROSPER KIJI", "MALE"),
    (7, "AYI PURITY", "FEMALE"),
    (8, "OGAR FELICIA NJURE", "FEMALE"),
    (9, "APIE BLESSING NJURE", "FEMALE"),
    (10, "ESHUA JENIFERE", "FEMALE"),
    (11, "SAMUEL SALOME", "FEMALE"),
    (12, "BANKONG VICTORY", "FEMALE"),
    (13, "AYI BLESSING", "FEMALE"),
    (14, "EWA CHERISH K.", "FEMALE"),
    (15, "OSANG VIVIAN O.", "FEMALE"),
    (16, "OMAH PURITY KIJI", "MALE"),
    (17, "AYI KINDNESS KIJI", "MALE"),
    (18, "OTU PRAISE O.", "MALE"),
    (19, "MARIE MARVELOUS", "FEMALE"),
    (20, "EWA PETER AYI", "MALE"),
    (21, "SAMUEL HELEN A.", "FEMALE"),
    (22, "OBI DIVINE PAUL", "MALE"),
    (23, "NCHA ANTHONY K.", "MALE"),
    (24, "FREDALINE MICHEAL", "MALE"),
    (25, "OFRE SUCCESS", "MALE"),
    (26, "OBI PATRICK", "MALE"),
    (27, "KEKONG VICTORY", "FEMALE"),
    (28, "TAH CHOICE", "FEMALE"),
    (29, "JAMES OBI PROSPER", "MALE"),
    (30, "ODU ALBERT KONO", "MALE"),
    (31, "EWA BLESSING NJURE", "FEMALE"),
    (32, "OTUKPA PRAISE AKPE", "FEMALE"),
    (33, "ABANG JENETH AKPE", "FEMALE"),
    (34, "EWAH GIFT EYERE", "FEMALE"),
    (35, "EWAH LUCY KENWA", "FEMALE"),
    (36, "EDOR DAVID OSANG", "MALE"),
    (37, "ODEY LUCIA EYERE", ""),
    (38, "ODU DESMOND OBUO", ""),
    (39, "OFFRE DESTINY KENWA", ""),
    (40, "OKPATA BENEDICT APIE", ""),
    (41, "OKURIDI DOMINIC AKPE", ""),
    (42, "OFFRE HAPPINESS NKERE", ""),
    (43, "OMAH ROBERT USIE", ""),
    (44, "OJIE FRANCISCA ENNA", ""),
    (45, "OSANG BELIEVE ADA", ""),
    (46, "OSANG PIUS UFEH", ""),
    (47, "OSANG PRAISE AKPE", ""),
    (48, "OTU DIVINE VICTOR", ""),
    (49, "OTU EMMANUEL RANDY", ""),
    (50, "OWEH GRACE OTUWEOCHI", ""),
    (51, "OWEH MESHACK PHILIP", ""),
    (52, "AKAMBERE GODSWILL", ""),
    (53, "ABANG HAPPINESS ADA", ""),
    (54, "BANASON PURITY KENWA", "")
]

sheet_title = "JSS 1B"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "JSS 1B - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_jss1b, 3):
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
print(f"Saved {len(students_jss1b)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

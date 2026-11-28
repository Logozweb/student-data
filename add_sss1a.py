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

students_sss1a = [
    (1, "ADI AUGUSTINE OWOH", ""),
    (2, "ABUCI VERONICA CHELSEA", ""),
    (3, "ABANG FAVOUR OKIBE", ""),
    (4, "ABANG FAITHFULNESS", ""),
    (5, "BISONG PRECIOUS", ""),
    (6, "DIBANG ROSEMARY UFEH", ""),
    (7, "EDOR ESTHER OZIBE", ""),
    (8, "ESHUA PETER EYERE", ""),
    (9, "EDOR KLINNER KONO", ""),
    (10, "ESHUA PLEASANT KONO", ""),
    (11, "ENYIA CHARITY NJURE", ""),
    (12, "ENYIA VERONICA AKPE", ""),
    (13, "EWA SOPHIA OBU", ""),
    (14, "ENYIA ANNA KONO", ""),
    (15, "ENYIA JAMES CLEMENT", ""),
    (16, "EGEDE GRACE ROLAND", ""),
    (17, "ETEH FREEDOM KENWA", ""),
    (18, "EGEDE MIRACLE STEPHEN", ""),
    (19, "EJAH BENEDICT OJO", ""),
    (20, "EKWO FAVOUR KONO", ""),
    (21, "EJA MELCHIZEDEK OKARITIE", ""),
    (22, "EWA FAITH KYIE-OTU", ""),
    (23, "KEKONG GRACIOUS OKIBE", ""),
    (24, "MKPE DESMOND AKPE", ""),
    (25, "NKU GOODLUCK UFEH", ""),
    (26, "OTU BRIGHT KENWA", ""),
    (27, "OGAR MICHAEL ODEY", ""),
    (28, "OWEH PAUL UKI", ""),
    (29, "ONABE PROGRESS KONO", ""),
    (30, "OBI ELIZABETH NJURE", ""),
    (31, "ODAMA PETER KIJIE", ""),
    (32, "OSANG CECILIA AKPE", ""),
    (33, "OWEH FAVOUR KENWA", ""),
    (34, "ODU THERESA ZIMUNSHUA", ""),
    (35, "OTU CHRIST-ALTAR OGAR", ""),
    (36, "OCHANG FAVOUR KONO", ""),
    (37, "OSHITA PRAISE AKPE", ""),
    (38, "OMAH BLESSING ALOM", ""),
    (39, "OTUKPA ROSEMARY KONO", ""),
    (40, "OWEH GOODLUCK KONO", ""),
    (41, "BUBU FAITH OBUN", ""),
    (42, "JOHN SUCCESS ADA", ""),
    (43, "OTU PROSPER UFEH", ""),
    (44, "OBI EXCELLENCE", ""),
    (45, "DIBANG COURAGE", ""),
    (46, "COLUMBA LILIAN OKIBE", ""),
    (47, "SIMON MKPE OKI", ""),
    (48, "PHILEMON PAUL KENWA", ""),
    (49, "OSANG GODSWILL", ""),
    (50, "OKWAJIE BRIGHT URI", ""),
    (51, "OTU RICHARD UTU", ""),
    (52, "SUNDAY GODBLESS", ""),
    (53, "BINANG EMMANUELLA", ""),
    (54, "OTU ANDERSON", ""),
    (55, "OKOBUTU VICTORY", "")
]

sheet_title = "SSS 1A"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "SSS 1A - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_sss1a, 3):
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
print(f"Saved {len(students_sss1a)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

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

students_sss1b = [
    (1, "ABON COVENANT JOHN", ""),
    (2, "AGU PATRICK APAH", ""),
    (3, "AYIMBA RAPHELLA UNO", ""),
    (4, "AYIMBA REGINA OKA", ""),
    (5, "ASU ELIZABETH FAVOUR", ""),
    (6, "ASU ANTHONIA KENWA", ""),
    (7, "AKE AGNES UKI", ""),
    (8, "ABANG HOLINESS OSUSHUA", ""),
    (9, "ANTHONY KINDNESS BUSAOSOWO", ""),
    (10, "ADI PRECIOUS EGBEDE", ""),
    (11, "ADI CONFIDENCE MUEBE", ""),
    (12, "DIWA GOODNESS NKERE", ""),
    (13, "EWA VICTORY OTUPGO", ""),
    (14, "EBIKWE GRACIOUS OZIBE", ""),
    (15, "ETERE PETER ENU", ""),
    (16, "EMMANUEL OBI ANTHONY", ""),
    (17, "EDOR WISDOM OTUWESHI", ""),
    (18, "ENYIA BLESSING NJURE", ""),
    (19, "EWA MARIA KONO", ""),
    (20, "EDOR PEPERTUA MUEBE", ""),
    (21, "EBIKWE GRACE OKIBE", ""),
    (22, "KEKONG GRACE UNYONDITIE", ""),
    (23, "MKPE DESTINY KONO", ""),
    (24, "OGBE DIVINE ORIMASI", ""),
    (25, "OSANG CHRISTIANA AKPE", ""),
    (26, "OMAH MAGDALENE OKWOBE", ""),
    (27, "OBI COURAGE RITIEM", ""),
    (28, "ONABE PROGRESS KONO", ""),
    (29, "EKWO DESIRE", ""),
    (30, "OBI DAVID OSMAN", ""),
    (31, "ODEY LUCY MUEBE", ""),
    (32, "OGAR STEPHEN ODEY", ""),
    (33, "ODU EMMANUELLA NJURE", ""),
    (34, "OBULE DAVID ASHIHE", ""),
    (35, "OWEH TREASURE AKPAH", ""),
    (36, "ODU JOSEPH KONO", ""),
    (37, "ODEY EUNICE EYERE", ""),
    (38, "OBULE RICHARD UGBORO", ""),
    (39, "OSOBU JAMES OMURUKPA", ""),
    (40, "OBI RICHARD", ""),
    (41, "SUNDAY REJOICE KONO", ""),
    (42, "TAH MICHAEL", ""),
    (43, "WILLIAM LINA AJIJIE", ""),
    (44, "SARAH BASSEY ALO", ""),
    (45, "KEKONG LILIAN ENE", ""),
    (46, "KEKONG SUFFICIENT OKWE", ""),
    (47, "MODEY GOODNESS", ""),
    (48, "BUKIE VINCENT", ""),
    (49, "JOHN EVIDENCE", ""),
    (50, "OKWO CONVENANT", ""),
    (51, "ORI PROSPER", ""),
    (52, "OBI MICHAEL OKIBE", ""),
    (53, "OJIE ANGELICA AKE", "")
]

sheet_title = "SSS 1B"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "SSS 1B - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_sss1b, 3):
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
print(f"Saved {len(students_sss1b)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

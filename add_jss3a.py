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

students_jss3a = [
    (1, "ABUA DAVID", ""),
    (2, "ACHUA MARVELLOUS", ""),
    (3, "ADIYA PHENIX TEBAKISHOUR", ""),
    (4, "BIKOM PURITY", ""),
    (5, "BANKONG OLIVER OTU-OCHI", ""),
    (6, "BUKIE COURAGE DETIEM", ""),
    (7, "BANKONG JOY", ""),
    (8, "ENU DESTINY OTU", ""),
    (9, "EBEH UNIQUE JOHN", ""),
    (10, "EWA LAURA", ""),
    (11, "EGBE CECILIA NJURE", ""),
    (12, "EDOR GABRIEL KONO", ""),
    (13, "KEKONG ADONIS", ""),
    (14, "KEKONG EMMANUEL OKIBE", ""),
    (15, "DIBANG BRIGHT KENWA", ""),
    (16, "KIDZU OLIVA KONO", ""),
    (17, "JOHN SHARON KENWA", ""),
    (18, "OGAR FORTUNE NKERE", ""),
    (19, "OGAR NOAH OSIE", ""),
    (20, "FRANK-FINIAN BISONG", ""),
    (21, "OMAH COVENANT OTU-OCHI", ""),
    (22, "ODEY DESTINY", ""),
    (23, "OFFRE AUGUSTINE MUEBE", ""),
    (24, "OJIE PRINCE KONO", ""),
    (25, "OJIE JOSEPH OKWOBE", ""),
    (26, "ODU DESTINY KIYIE", ""),
    (27, "OBI JAMES OKIBE", ""),
    (28, "ODU JOSEPH", ""),
    (29, "OSANG ELIZABETH UFEH", ""),
    (30, "OFFRE JANIFER EKPE", ""),
    (31, "OFFRE CONVENANT UKIE", ""),
    (32, "OSANG ANGELA", ""),
    (33, "SAMUEL TRINITY NJURE", ""),
    (34, "NOAH VIVIAN", ""),
    (35, "SAMUEL HADARAH KENWA", ""),
    (36, "GEORGE PRECIOUS EJAMA", ""),
    (37, "NKU MARY EYERE", ""),
    (38, "NWOKORO SOLOMON OFOKE", ""),
    (39, "OTUKPA SAVIOUR ALEX", ""),
    (40, "OTUKPA STANDLY OKEBE", ""),
    (41, "IFEANYI WEALTH KAMSI", ""),
    (42, "OKON MICHEAL ASUQUO", ""),
    (43, "NKU ESTHER EZENE", ""),
    (44, "KEKONG MARY KONO", ""),
    (45, "EWA ALICE AKPRE", ""),
    (46, "ABANG RUTH", ""),
    (47, "OTU PRISCA OYIBE", ""),
    (48, "AKAMBERE BENEDICT SUNDAY", ""),
    (49, "OTUKPA PAUL", ""),
    (50, "OFFRE MAIRA AJIJA", "")
]

sheet_title = "JSS 3A"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "JSS 3A - CLASS REGISTER"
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

for r_idx, (sn, name, sex) in enumerate(students_jss3a, 3):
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
print(f"Saved {len(students_jss3a)} students to '{sheet_title}' in {wb_path}")
print("Existing sheets:", wb.sheetnames)

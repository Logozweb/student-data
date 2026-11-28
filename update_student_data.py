import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

students_jss1a = [
    (1, "ABANG HONOUR OFE", ""),
    (2, "ABON GODSWILL KONO", ""),
    (3, "ABON GODSWILL ENYIA", ""),
    (4, "AGBOR ALFRED OCHUI", ""),
    (5, "AKAM MELISSA NJURE", ""),
    (6, "AMODU KENEDY SIMON", ""),
    (7, "BANKONG QUINETH MWUWE", ""),
    (8, "BICHUA FERDINAND NJI", ""),
    (9, "ATTA ERNEST KONO", ""),
    (10, "DIBANG CHRIS", ""),
    (11, "DIBANG PURITY KENWA", ""),
    (12, "ASU-DIBANG DOMINION NJURE", ""),
    (13, "EDOR FRANK-GEORGE NJURE", ""),
    (14, "EDOR MALACHI OBI", ""),
    (15, "ENYIA MARTHA BUFE", ""),
    (16, "ENYIA MAC-ANTHONY UFEH", ""),
    (17, "EWA BENEDICT EKO", ""),
    (18, "EWA HEPHZIBA KEKIWE", ""),
    (19, "ENYIA CONFIDENCE UFEH", ""),
    (20, "ESHUA BLESSING NJURE", ""),
    (21, "JOHN GODGIFT EYERE", ""),
    (22, "ITA POSSIBLE MNOBISHO", ""),
    (23, "KAKWA GOODNESS KONO", ""),
    (24, "KEKONG MIRACLE EKE", ""),
    (25, "KAKWA GIFT EYERE", ""),
    (26, "MAC-NADIA NKERE", ""),
    (27, "MGBANG ANNABEL KONO", ""),
    (28, "MKPE DESIRE KENWA", ""),
    (29, "MKPE EMMANUEL UKI", ""),
    (30, "NWOKORO ANSELM OFOKE", ""),
    (31, "OBI MARIA UYONDITIAH", ""),
    (32, "OCHE FAVOUR OKA", ""),
    (33, "OBI GIFT EYERE", ""),
    (34, "ODU AWESOME UFEH", ""),
    (35, "ODU GOODNESS KONO", ""),
    (36, "ODU HARMONY OBU", ""),
    (37, "OFRE GIDEON", "MALE"),
    (38, "ATTAH GIFT", "FEMALE"),
    (39, "ENYIA ANGEL KONO", "FEMALE"),
    (40, "APIE GLADNESS OKIBE", "FEMALE"),
    (41, "PHILEMONE REDEMPTION", "FEMALE"),
    (42, "OGAR STEPHEN", "MALE"),
    (43, "OTUKPA GOODNESS", "MALE"),
    (44, "AJIE EMMANUEL RIGHT", "MALE"),
    (45, "ENYIA BRIGHT KENWA", "MALE"),
    (46, "IKECHUKWU JOY", "FEMALE"),
    (47, "BIKOM TREASURE", "FEMALE"),
    (48, "ABANG DIVINE", "MALE"),
    (49, "AMKWO EMMANUEL", "MALE"),
    (50, "OJIE CHRISTOPHER", "MALE"),
    (51, "JOSEPH POSSIBLE ENTO", "MALE"),
]

wb_path = "Student_Data.xlsx"

if os.path.exists(wb_path):
    wb = openpyxl.load_workbook(wb_path)
else:
    wb = openpyxl.Workbook()
    # remove default sheet if creating fresh
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])

sheet_title = "JSS 1A"
if sheet_title in wb.sheetnames:
    ws = wb[sheet_title]
    ws.delete_rows(1, ws.max_row)
else:
    ws = wb.create_sheet(title=sheet_title)

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "JSS 1A - CLASS REGISTER"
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

# Styling
thin = Side(border_style="thin", color="CCCCCC")
border = Border(top=thin, left=thin, right=thin, bottom=thin)
zebra_fill = PatternFill(start_color="F7FAF8", end_color="F7FAF8", fill_type="solid")

for r_idx, (sn, name, sex) in enumerate(students_jss1a, 3):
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
print(f"Saved {len(students_jss1a)} students to '{sheet_title}' in {wb_path}")

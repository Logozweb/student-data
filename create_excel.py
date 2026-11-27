import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

data = [
    (1, "ABANG DESIRE OTIE", "FEMALE"),
    (2, "ABANG DENIS FAVOUR OFRE", "MALE"),
    (3, "ABAH HONEST DAVID", "MALE"),
    (4, "ACHUA TOUCH NOT KENWA", "MALE"),
    (5, "APIE WISDOM KONO", "MALE"),
    (6, "ASSH SUCCESS KENWA", "MALE"),
    (7, "AWA GEORGE MBA", "MALE"),
    (8, "AKAN LOVEITH OKWOBE", "FEMALE"),
    (9, "ABUA PAULINA ANYION", "FEMALE"),
    (10, "EDOR GODSTIME AWA", "MALE"),
    (11, "EDOR RICHES OTUWE OCHI", "MALE"),
    (12, "EWA MICHEAL KONO", "MALE"),
    (13, "EWA PROSPER AJA", "MALE"),
    (14, "EWA HONEST KONO", "FEMALE"),
    (15, "EWA CHRISTABEL OYIBE", "FEMALE"),
    (16, "EDOR EMMANUEL KONO", "MALE"),
    (17, "EWA GOODNEWS UFEH", "FEMALE"),
    (18, "IFIJIKA PATRICK IKECHUKWU", "MALE"),
    (19, "KAKWA BENEDICT OTUWE OCHI", "MALE"),
    (20, "KEKONG GOODNEWS OTU OCHI", "MALE"),
    (21, "KEKONG BRIDGET AKWON", "FEMALE"),
    (22, "KEKONG PRECIOUS NJURE", "FEMALE"),
    (23, "KEKONG POSSIBLE O.", "FEMALE"), # corrected on sheet from MALE to FEMALE
    (24, "DONATUS HOPE ONI", "MALE"),
    (25, "MKOPE MARVELOUS OCHI", "MALE"),
    (26, "NCHA SUCCESS O.", "MALE"),
    (27, "NKU GREATNESS OKIBE", "FEMALE"),
    (28, "NKU MIRABEL OKIBE", "FEMALE"),
    (29, "NWOKORO KINGSLEY N.", "MALE"),
    (30, "OBI ABRAHAM KENWA", "MALE")
]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "PRIMARY 2 A"

# Title Header
ws.merge_cells('A1:C1')
title_cell = ws['A1']
title_cell.value = "PRIMARY 2 A - CLASS REGISTER"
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

# Thin border
thin = Side(border_style="thin", color="CCCCCC")
border = Border(top=thin, left=thin, right=thin, bottom=thin)

# Zebra fill
zebra_fill = PatternFill(start_color="F7FAF8", end_color="F7FAF8", fill_type="solid")

for r_idx, (sn, name, sex) in enumerate(data, 3):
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

# Column widths
ws.column_dimensions['A'].width = 8
ws.column_dimensions['B'].width = 38
ws.column_dimensions['C'].width = 15

output_path = r"c:\Users\Paul Adisa\Downloads\Excel\PRIMARY_2A_Students.xlsx"
wb.save(output_path)
print(f"Saved successfully to {output_path}")

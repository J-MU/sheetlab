#!/usr/bin/env python3
"""Build assets/downloads/xlookup-multi-criteria.xlsx (SheetLab sample workbook).

Sheets
------
Orders        Sample sales orders (rows 2-10) + a TOTAL row.
Lookup_Guide  Interactive practice sheet: lookup to the left, multi-criteria
              lookup with XLOOKUP, and INDEX/MATCH equivalents.

Run from the repository root:  python3 scripts/build_workbook.py
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "downloads" / "xlookup-multi-criteria.xlsx"

# ---------------------------------------------------------------- palette
EMERALD_DARK = "065F46"
EMERALD = "059669"
EMERALD_LIGHT = "D1FAE5"
EMERALD_PALE = "ECFDF5"
GRAY_700 = "374151"
GRAY_500 = "6B7280"
GRAY_200 = "D1D5DB"
GRAY_50 = "F9FAFB"
INPUT_FILL = "FEF3C7"
INPUT_BORDER = "D97706"
RESULT_TEXT = "047857"

thin = Side(style="thin", color=GRAY_200)
medium = Side(style="medium", color=EMERALD)
hair = Side(style="hair", color=GRAY_200)

box = Border(left=thin, right=thin, top=thin, bottom=thin)

FONT_BASE = "Calibri"


def fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_color, end_color=hex_color)


# ---------------------------------------------------------------- data
ORDERS = [
    # Order ID, Region, Product, Channel, Qty, Unit Price
    ("ORD-1001", "West", "Laptop Stand", "Online", 2, 32.00),
    ("ORD-1002", "West", "USB-C Hub", "Retail", 1, 45.00),
    ("ORD-1003", "West", "Desk Lamp", "Online", 3, 28.50),
    ("ORD-1004", "East", "Laptop Stand", "Retail", 4, 32.00),
    ("ORD-1005", "East", "USB-C Hub", "Online", 2, 45.00),
    ("ORD-1006", "East", "Desk Lamp", "Retail", 1, 28.50),
    ("ORD-1007", "North", "Laptop Stand", "Online", 2, 32.00),
    ("ORD-1008", "North", "USB-C Hub", "Retail", 3, 45.00),
    ("ORD-1009", "North", "Desk Lamp", "Online", 2, 28.50),
]

PRODUCTS = [
    # Product, Code, Unit Price, Category
    ("Laptop Stand", "SKU-101", 32.00, "Accessories"),
    ("USB-C Hub", "SKU-102", 45.00, "Electronics"),
    ("Desk Lamp", "SKU-103", 28.50, "Lighting"),
]


def style_header(cell):
    cell.font = Font(name=FONT_BASE, bold=True, color="FFFFFF", size=11)
    cell.fill = fill(EMERALD)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = box


def build_orders(ws):
    headers = ["Order ID", "Region", "Product", "Channel", "Qty", "Unit Price", "Total"]
    widths = [14, 11, 16, 10, 8, 13, 13]
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=i, value=h)
        style_header(cell)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 24

    first, last = 2, 1 + len(ORDERS)  # rows 2..10
    for r, row in enumerate(ORDERS, start=first):
        band = fill(EMERALD_PALE) if r % 2 == 0 else fill("FFFFFF")
        for c, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
            cell.border = box
            cell.fill = band
            if c in (1, 2, 4):  # text, centered
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == 3:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c == 5:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0"
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "$#,##0.00"
        total = ws.cell(row=r, column=7, value=f"=E{r}*F{r}")
        total.font = Font(name=FONT_BASE, size=11, color=GRAY_700, bold=False)
        total.border = box
        total.fill = band
        total.alignment = Alignment(horizontal="right", vertical="center")
        total.number_format = "$#,##0.00"
        ws.row_dimensions[r].height = 20

    # TOTAL row (row 12, one blank row after the data)
    tr = last + 2  # 12
    ws.row_dimensions[last + 1].height = 10
    ws.row_dimensions[tr].height = 24
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=4)
    label = ws.cell(row=tr, column=1, value="TOTAL")
    label.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    label.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    for c in range(1, 8):
        cell = ws.cell(row=tr, column=c)
        cell.fill = fill(EMERALD_LIGHT)
        cell.border = Border(
            left=thin, right=thin, bottom=medium, top=Side(style="thin", color=EMERALD)
        )
    qty_total = ws.cell(row=tr, column=5, value=f"=SUM(E{first}:E{last})")
    qty_total.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    qty_total.alignment = Alignment(horizontal="right", vertical="center")
    qty_total.number_format = "0"
    amt_total = ws.cell(row=tr, column=7, value=f"=SUM(G{first}:G{last})")
    amt_total.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    amt_total.alignment = Alignment(horizontal="right", vertical="center")
    amt_total.number_format = "$#,##0.00"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{last}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = EMERALD


def section(ws, row, text, ncols=5):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT_BASE, bold=True, size=11, color=EMERALD_DARK)
    c.fill = fill(EMERALD_LIGHT)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = fill(EMERALD_LIGHT)
    ws.row_dimensions[row].height = 22


def memo(ws, row, text, ncols=5, height=None):
    """Write a merged note row across A:E with wrapping; height sized to wrapped lines."""
    from math import ceil

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT_BASE, size=10, italic=True, color=GRAY_500)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    if height is None:
        lines = max(1, ceil(len(text) / 112))
        height = 15 * lines + 6
    ws.row_dimensions[row].height = height


def label(ws, row, text, col=1):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)


def result(ws, row, formula, number_format=None, col=2):
    c = ws.cell(row=row, column=col, value=formula)
    c.font = Font(name=FONT_BASE, size=11, bold=True, color=RESULT_TEXT)
    c.fill = fill(EMERALD_PALE)
    c.border = box
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    if number_format:
        c.number_format = number_format
    return c


def input_cell(ws, row, value, col=2):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name=FONT_BASE, size=11, bold=True, color="78350F")
    c.fill = fill(INPUT_FILL)
    c.border = Border(
        left=Side(style="medium", color=INPUT_BORDER),
        right=Side(style="medium", color=INPUT_BORDER),
        top=Side(style="medium", color=INPUT_BORDER),
        bottom=Side(style="medium", color=INPUT_BORDER),
    )
    c.alignment = Alignment(horizontal="center", vertical="center")
    return c


def build_guide(ws):
    widths = {"A": 62, "B": 24, "C": 14, "D": 14, "E": 14}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "34D399"

    # Title
    ws.merge_cells("A1:E1")
    t = ws["A1"]
    t.value = "XLOOKUP Practice — Lookup Guide"
    t.font = Font(name=FONT_BASE, size=16, bold=True, color="FFFFFF")
    t.fill = fill(EMERALD_DARK)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:E2")
    s = ws["A2"]
    s.value = (
        "Type in the yellow input cells (B10, B18, B19) — every result updates automatically. "
        "Sample data lives on the Orders sheet."
    )
    s.font = Font(name=FONT_BASE, size=10, italic=True, color=GRAY_500)
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # ------------------------------------------------ Section 1
    section(ws, 4, "1   Lookup to the LEFT  —  XLOOKUP can return a value from any column")
    label(ws, 5, "Product list", col=1)
    for i, h in enumerate(["Product", "Code", "Unit Price", "Category"]):
        style_header(ws.cell(row=5, column=2 + i, value=h))
    for r, (name, code, price, cat) in enumerate(PRODUCTS, start=6):
        for c, v in enumerate([name, code, price, cat], start=2):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border = box
            cell.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if c == 5:
                cell.number_format = "$#,##0.00"

    label(ws, 10, "Code to look up  (try SKU-101, SKU-102 or SKU-103)")
    dv = DataValidation(type="list", formula1='"SKU-101,SKU-102,SKU-103"', allow_blank=False,
                        showDropDown=False)
    ws.add_data_validation(dv)
    dv.add(ws["B10"])
    input_cell(ws, 10, "SKU-102")

    label(ws, 11, "Product  —  XLOOKUP returns from the column LEFT of the code")
    result(ws, 11, '=XLOOKUP(B10,$C$6:$C$8,$B$6:$B$8,"Not found")')
    label(ws, 12, "Category  —  same idea, return_array is $E$6:$E$8")
    result(ws, 12, '=XLOOKUP(B10,$C$6:$C$8,$E$6:$E$8,"Not found")')
    label(ws, 13, "Unit Price")
    result(ws, 13, "=XLOOKUP(B10,$C$6:$C$8,$D$6:$D$8,\"Not found\")", "$#,##0.00")
    label(ws, 14, "Same result with INDEX / MATCH  (works in older Excel)")
    result(ws, 14, "=INDEX($B$6:$B$8,MATCH(B10,$C$6:$C$8,0))")
    memo(ws, 15, "VLOOKUP can only return columns to the RIGHT of the lookup column. "
                 "XLOOKUP has no such limit: point return_array wherever the answer lives.")

    # ------------------------------------------------ Section 2
    section(ws, 17, "2   Lookup with MULTIPLE criteria  —  Region + Product at once")
    dv_region = DataValidation(type="list", formula1='"West,East,North"', allow_blank=False,
                               showDropDown=False)
    dv_product = DataValidation(type="list", formula1='"Laptop Stand,USB-C Hub,Desk Lamp"',
                                allow_blank=False, showDropDown=False)
    ws.add_data_validation(dv_region)
    ws.add_data_validation(dv_product)
    dv_region.add(ws["B18"])
    dv_product.add(ws["B19"])

    label(ws, 18, "Region  (West / East / North)")
    input_cell(ws, 18, "East")
    label(ws, 19, "Product  (Laptop Stand / USB-C Hub / Desk Lamp)")
    input_cell(ws, 19, "USB-C Hub")

    label(ws, 20, "Order ID")
    result(ws, 20, '=XLOOKUP(1,(Orders!B2:B10=B18)*(Orders!C2:C10=B19),Orders!A2:A10,"Not found")')
    label(ws, 21, "Unit Price")
    result(ws, 21, '=XLOOKUP(1,(Orders!B2:B10=B18)*(Orders!C2:C10=B19),Orders!F2:F10,"Not found")',
           "$#,##0.00")
    label(ws, 22, "Qty")
    result(ws, 22, '=XLOOKUP(1,(Orders!B2:B10=B18)*(Orders!C2:C10=B19),Orders!E2:E10,"Not found")',
           "0")
    label(ws, 23, "Order Total  (Qty x Unit Price)")
    result(ws, 23, '=XLOOKUP(1,(Orders!B2:B10=B18)*(Orders!C2:C10=B19),Orders!G2:G10,"Not found")',
           "$#,##0.00")
    label(ws, 24, "INDEX / MATCH version  (Ctrl+Shift+Enter in Excel 2019 or earlier)")
    result(ws, 24, "=INDEX(Orders!F2:F10,MATCH(1,(Orders!B2:B10=B18)*(Orders!C2:C10=B19),0))",
           "$#,##0.00")

    memo(ws, 25, "How the trick works: (Orders!B2:B10=B18)*(Orders!C2:C10=B19) turns TRUE/FALSE into "
                 "1/0, so a row where BOTH match gives 1*1=1. XLOOKUP finds the first 1 and returns "
                 "the value from the same row of return_array.")

    # ------------------------------------------------ Section 3
    section(ws, 27, "3   Good to know")
    notes = [
        "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]) — no column counting, no sort order required.",
        'A 4th argument such as "Not found" keeps #N/A out of your report.',
        "Return a whole row: =XLOOKUP(B18,Orders!B2:B10,Orders!A2:G10) spills every column of the first match.",
        "Excel 365 / Excel 2021 / Google Sheets: XLOOKUP works out of the box. Excel 2019 and earlier: use the INDEX/MATCH versions above.",
        "Reorder the Orders rows freely — the multi-criteria formula does not depend on row order.",
        "Open Orders!G2 to see how Total is built: =E2*F2, copied down the column.",
    ]
    r = 28
    for n in notes:
        memo(ws, r, "•  " + n)
        r += 1


def main():
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Orders"
    build_orders(ws1)
    ws2 = wb.create_sheet("Lookup_Guide")
    build_guide(ws2)
    # Excel recalculates every formula when the file is opened.
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    wb.save(OUT)
    print("wrote", OUT, OUT.stat().st_size, "bytes")


if __name__ == "__main__":
    main()

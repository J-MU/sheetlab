#!/usr/bin/env python3
"""Build assets/downloads/sumifs-monthly-budget-tracker.xlsx (SheetLab sample workbook).

Sheets
------
Transactions      20 sample expenses (rows 2-21): Date, Month formula, Category,
                  Description, Amount + a TOTAL row.
Monthly_Summary   Month x Category matrices built with SUMIFS and COUNTIFS,
                  month totals, category shares, a date-range block (">=" / "<=")
                  and a live Month + Category picker.

Run from the repository root:  python3 scripts/build_sumifs_workbook.py
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "downloads" / "sumifs-monthly-budget-tracker.xlsx"

# ---------------------------------------------------------------- palette
EMERALD_DARK = "065F46"
EMERALD = "059669"
EMERALD_LIGHT = "D1FAE5"
EMERALD_PALE = "ECFDF5"
GRAY_700 = "374151"
GRAY_500 = "6B7280"
GRAY_200 = "D1D5DB"
INPUT_FILL = "FEF3C7"
INPUT_BORDER = "D97706"
RESULT_TEXT = "047857"

thin = Side(style="thin", color=GRAY_200)
medium = Side(style="medium", color=EMERALD)

box = Border(left=thin, right=thin, top=thin, bottom=thin)
box_total = Border(left=thin, right=thin, bottom=medium, top=Side(style="thin", color=EMERALD))

FONT_BASE = "Calibri"
MONEY = "$#,##0.00"
PCT = "0.0%"
DATE_FMT = "yyyy-mm-dd"

# ---------------------------------------------------------------- data
CATEGORIES = ["Food", "Transport", "Housing", "Shopping"]
MONTHS = ["2026-10", "2026-11", "2026-12"]

TRANSACTIONS = [
    # Date, Category, Description, Amount
    ("2026-10-02", "Food", "Grocery run - mart", 64.20),
    ("2026-10-04", "Transport", "Subway & bus top-up", 28.00),
    ("2026-10-06", "Housing", "Monthly rent", 520.00),
    ("2026-10-11", "Shopping", "Running shoes", 89.90),
    ("2026-10-15", "Food", "Lunch with coworkers", 23.50),
    ("2026-10-21", "Transport", "Taxi home (rain)", 14.80),
    ("2026-10-27", "Food", "Takeout dinner", 18.90),
    ("2026-11-01", "Housing", "Monthly rent", 520.00),
    ("2026-11-03", "Food", "Grocery run - mart", 71.40),
    ("2026-11-08", "Shopping", "Winter jacket", 139.00),
    ("2026-11-12", "Transport", "Subway & bus top-up", 28.00),
    ("2026-11-18", "Food", "Birthday dinner", 46.00),
    ("2026-11-22", "Shopping", "Phone case & cable", 31.60),
    ("2026-11-29", "Food", "Coffee beans", 15.30),
    ("2026-12-01", "Housing", "Monthly rent", 520.00),
    ("2026-12-03", "Food", "Grocery run - mart", 82.75),
    ("2026-12-09", "Shopping", "Gifts for family", 124.50),
    ("2026-12-14", "Transport", "Subway & bus top-up", 28.00),
    ("2026-12-19", "Food", "Year-end team dinner", 52.00),
    ("2026-12-23", "Transport", "Airport bus", 17.00),
]

FIRST = 2                     # first data row on Transactions
LAST = FIRST + len(TRANSACTIONS) - 1   # 21


def fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_color, end_color=hex_color)


def style_header(cell):
    cell.font = Font(name=FONT_BASE, bold=True, color="FFFFFF", size=11)
    cell.fill = fill(EMERALD)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = box


# ======================================================================
# Sheet 1 — Transactions
# ======================================================================
def build_transactions(ws):
    headers = ["Date", "Month", "Category", "Description", "Amount"]
    widths = [13, 11, 12, 27, 13]
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=i, value=h)
        style_header(cell)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 24

    for r, (date_text, category, desc, amount) in enumerate(TRANSACTIONS, start=FIRST):
        band = fill(EMERALD_PALE) if r % 2 == 0 else fill("FFFFFF")

        d = ws.cell(row=r, column=1, value=date.fromisoformat(date_text))
        d.number_format = DATE_FMT
        d.alignment = Alignment(horizontal="center", vertical="center")

        m = ws.cell(row=r, column=2, value=f'=TEXT(A{r},"yyyy-mm")')
        m.alignment = Alignment(horizontal="center", vertical="center")

        c = ws.cell(row=r, column=3, value=category)
        c.alignment = Alignment(horizontal="center", vertical="center")

        t = ws.cell(row=r, column=4, value=desc)
        t.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        a = ws.cell(row=r, column=5, value=amount)
        a.number_format = MONEY
        a.alignment = Alignment(horizontal="right", vertical="center")

        for col in range(1, 6):
            cell = ws.cell(row=r, column=col)
            cell.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
            cell.border = box
            cell.fill = band
        ws.row_dimensions[r].height = 20

    # TOTAL row (row 23, one blank row after the data)
    tr = LAST + 2  # 23
    ws.row_dimensions[LAST + 1].height = 10
    ws.row_dimensions[tr].height = 24
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=4)
    label = ws.cell(row=tr, column=1, value="TOTAL  (20 transactions, rows 2-21)")
    label.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    label.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    for col in range(1, 6):
        cell = ws.cell(row=tr, column=col)
        cell.fill = fill(EMERALD_LIGHT)
        cell.border = box_total
    total = ws.cell(row=tr, column=5, value=f"=SUM(E{FIRST}:E{LAST})")
    total.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    total.alignment = Alignment(horizontal="right", vertical="center")
    total.number_format = MONEY

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{LAST}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = EMERALD


# ======================================================================
# Sheet 2 — Monthly_Summary
# ======================================================================
def banner(ws, row, text, ncols=7):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT_BASE, bold=True, size=11, color=EMERALD_DARK)
    c.fill = fill(EMERALD_LIGHT)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = fill(EMERALD_LIGHT)
    ws.row_dimensions[row].height = 22


def memo(ws, row, text, ncols=7, height=18):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT_BASE, size=10, italic=True, color=GRAY_500)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=False)
    ws.row_dimensions[row].height = height


def input_cell(cell):
    cell.font = Font(name=FONT_BASE, size=11, bold=True, color="78350F")
    cell.fill = fill(INPUT_FILL)
    cell.border = Border(
        left=Side(style="medium", color=INPUT_BORDER),
        right=Side(style="medium", color=INPUT_BORDER),
        top=Side(style="medium", color=INPUT_BORDER),
        bottom=Side(style="medium", color=INPUT_BORDER),
    )
    cell.alignment = Alignment(horizontal="center", vertical="center")


def result_cell(cell, number_format=None):
    cell.font = Font(name=FONT_BASE, size=11, bold=True, color=RESULT_TEXT)
    cell.fill = fill(EMERALD_PALE)
    cell.border = box
    cell.alignment = Alignment(horizontal="center", vertical="center")
    if number_format:
        cell.number_format = number_format


def build_summary(ws):
    widths = {"A": 18, "B": 14, "C": 14, "D": 14, "E": 14, "F": 15, "G": 12}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "34D399"

    # Title
    ws.merge_cells("A1:G1")
    t = ws["A1"]
    t.value = "Monthly Summary - SUMIFS & COUNTIFS"
    t.font = Font(name=FONT_BASE, size=16, bold=True, color="FFFFFF")
    t.fill = fill(EMERALD_DARK)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:G2")
    s = ws["A2"]
    s.value = ("Every number below is a live formula over Transactions!rows 2-21 - "
               "edit a transaction and the totals update.")
    s.font = Font(name=FONT_BASE, size=10, italic=True, color=GRAY_500)
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    txn = "Transactions"
    sum_rng = f"{txn}!$E${FIRST}:$E${LAST}"
    month_rng = f"{txn}!$B${FIRST}:$B${LAST}"
    cat_rng = f"{txn}!$C${FIRST}:$C${LAST}"
    date_rng = f"{txn}!$A${FIRST}:$A${LAST}"

    # ------------------------------------------------ Block 1: SUMIFS matrix
    banner(ws, 4, "1   Spending by month and category   ( SUMIFS )")
    header_row = 5
    for i, h in enumerate(["Month"] + CATEGORIES + ["Month Total", "Share"], start=1):
        style_header(ws.cell(row=header_row, column=i, value=h))
    ws.row_dimensions[5].height = 24

    m_first, m_last = 6, 8       # 2026-10 .. 2026-12
    m_total = 9                  # All months
    m_share = 10                 # Share of total
    for i, month in enumerate(MONTHS):
        r = m_first + i
        band = fill(EMERALD_PALE) if i % 2 == 0 else fill("FFFFFF")
        a = ws.cell(row=r, column=1, value=month)
        a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
        a.alignment = Alignment(horizontal="center", vertical="center")
        a.border = box
        a.fill = band
        for ci in range(4):
            col = 2 + ci
            cell = ws.cell(
                row=r, column=col,
                value=f"=SUMIFS({sum_rng},{month_rng},$A{r},{cat_rng},{get_column_letter(col)}$5)",
            )
            cell.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.number_format = MONEY
            cell.border = box
            cell.fill = band
        f = ws.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})")
        f.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
        f.alignment = Alignment(horizontal="right", vertical="center")
        f.number_format = MONEY
        f.border = box
        f.fill = band
        g = ws.cell(row=r, column=7, value=f"=F{r}/$F${m_total}")
        g.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
        g.alignment = Alignment(horizontal="center", vertical="center")
        g.number_format = PCT
        g.border = box
        g.fill = band
        ws.row_dimensions[r].height = 20

    # All months total row
    a = ws.cell(row=m_total, column=1, value="All months")
    a.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    a.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, 8):
        cell = ws.cell(row=m_total, column=col)
        cell.fill = fill(EMERALD_LIGHT)
        cell.border = box_total
    for col in range(2, 6):
        L = get_column_letter(col)
        cell = ws.cell(row=m_total, column=col, value=f"=SUM({L}{m_first}:{L}{m_last})")
        cell.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.number_format = MONEY
    f = ws.cell(row=m_total, column=6, value=f"=SUM(B{m_total}:E{m_total})")
    f.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    f.alignment = Alignment(horizontal="right", vertical="center")
    f.number_format = MONEY
    g = ws.cell(row=m_total, column=7, value=f"=SUM(G{m_first}:G{m_last})")
    g.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    g.alignment = Alignment(horizontal="center", vertical="center")
    g.number_format = PCT
    ws.row_dimensions[m_total].height = 22

    # Share of total row
    a = ws.cell(row=m_share, column=1, value="Share of total")
    a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    a.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(2, 6):
        L = get_column_letter(col)
        cell = ws.cell(row=m_share, column=col, value=f"={L}{m_total}/$F${m_total}")
        cell.font = Font(name=FONT_BASE, size=11, color=EMERALD_DARK)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = PCT
    f = ws.cell(row=m_share, column=6, value=f"=SUM(B{m_share}:E{m_share})")
    f.font = Font(name=FONT_BASE, size=11, color=EMERALD_DARK)
    f.alignment = Alignment(horizontal="center", vertical="center")
    f.number_format = PCT
    g = ws.cell(row=m_share, column=7, value=f"=F{m_total}/$F${m_total}")
    g.font = Font(name=FONT_BASE, size=11, color=EMERALD_DARK)
    g.alignment = Alignment(horizontal="center", vertical="center")
    g.number_format = PCT
    for col in range(1, 8):
        ws.cell(row=m_share, column=col).border = box
    ws.row_dimensions[m_share].height = 20

    # ------------------------------------------------ Block 2: COUNTIFS matrix
    banner(ws, 12, "2   Transaction count by month and category   ( COUNTIFS )")
    c_header, c_first, c_last, c_total = 13, 14, 16, 17
    for i, h in enumerate(["Month"] + CATEGORIES + ["Month Count", "Avg / txn"], start=1):
        style_header(ws.cell(row=c_header, column=i, value=h))
    ws.row_dimensions[c_header].height = 24

    for i, month in enumerate(MONTHS):
        r = c_first + i
        band = fill(EMERALD_PALE) if i % 2 == 0 else fill("FFFFFF")
        a = ws.cell(row=r, column=1, value=month)
        a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
        a.alignment = Alignment(horizontal="center", vertical="center")
        a.border = box
        a.fill = band
        for ci in range(4):
            col = 2 + ci
            cell = ws.cell(
                row=r, column=col,
                value=f"=COUNTIFS({month_rng},$A{r},{cat_rng},{get_column_letter(col)}$13)",
            )
            cell.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.number_format = "0"
            cell.border = box
            cell.fill = band
        f = ws.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})")
        f.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
        f.alignment = Alignment(horizontal="center", vertical="center")
        f.number_format = "0"
        f.border = box
        f.fill = band
        g = ws.cell(row=r, column=7, value=f"=IFERROR(F{m_first + i}/F{r},0)")
        g.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
        g.alignment = Alignment(horizontal="right", vertical="center")
        g.number_format = MONEY
        g.border = box
        g.fill = band
        ws.row_dimensions[r].height = 20

    a = ws.cell(row=c_total, column=1, value="All months")
    a.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    a.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, 8):
        cell = ws.cell(row=c_total, column=col)
        cell.fill = fill(EMERALD_LIGHT)
        cell.border = box_total
    for col in range(2, 7):
        L = get_column_letter(col)
        cell = ws.cell(row=c_total, column=col, value=f"=SUM({L}{c_first}:{L}{c_last})")
        cell.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = "0"
    g = ws.cell(row=c_total, column=7, value=f"=IFERROR(F{m_total}/F{c_total},0)")
    g.font = Font(name=FONT_BASE, size=11, bold=True, color=EMERALD_DARK)
    g.alignment = Alignment(horizontal="right", vertical="center")
    g.number_format = MONEY
    ws.row_dimensions[c_total].height = 22

    # ------------------------------------------------ Block 3: date-range SUMIFS
    banner(ws, 19, '3   Date-range SUMIFS   ( ">=" & start , "<=" & end )')
    d_start, d_end = 20, 21
    a = ws.cell(row=d_start, column=1, value="Start date")
    a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    b = ws.cell(row=d_start, column=2, value=date(2026, 12, 1))
    b.number_format = DATE_FMT
    input_cell(b)
    c = ws.cell(row=d_start, column=3, value="End date")
    c.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    d = ws.cell(row=d_start, column=4, value=date(2026, 12, 31))
    d.number_format = DATE_FMT
    input_cell(d)
    ws.row_dimensions[d_start].height = 22

    a = ws.cell(row=d_end, column=1, value="Spent in range")
    a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    b = ws.cell(row=d_end, column=2,
                value=f'=SUMIFS({sum_rng},{date_rng},">="&$B${d_start},{date_rng},"<="&$D${d_start})')
    result_cell(b, MONEY)

    a = ws.cell(row=d_end + 1, column=1, value="Transactions in range")
    a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    b = ws.cell(row=d_end + 1, column=2,
                value=f'=COUNTIFS({date_rng},">="&$B${d_start},{date_rng},"<="&$D${d_start})')
    result_cell(b, "0")
    ws.row_dimensions[d_end].height = 22
    ws.row_dimensions[d_end + 1].height = 22

    memo(ws, 23, 'Both end dates are included. The formula builds the criteria text at run time: ">="&$B$20 and "<="&$D$20.')

    # ------------------------------------------------ Block 4: live picker
    banner(ws, 25, "4   Live picker   -   choose a Month and a Category (drop-downs)")
    p_month, p_cat = 26, 26
    dv_month = DataValidation(type="list", formula1='"2026-10,2026-11,2026-12"', allow_blank=False,
                              showDropDown=False)
    dv_cat = DataValidation(type="list", formula1='"Food,Transport,Housing,Shopping"', allow_blank=False,
                            showDropDown=False)
    ws.add_data_validation(dv_month)
    ws.add_data_validation(dv_cat)
    dv_month.add(ws["B26"])
    dv_cat.add(ws["D26"])

    a = ws.cell(row=p_month, column=1, value="Month")
    a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    input_cell(ws.cell(row=p_month, column=2, value="2026-12"))
    c = ws.cell(row=p_month, column=3, value="Category")
    c.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    input_cell(ws.cell(row=p_month, column=4, value="Food"))
    ws.row_dimensions[p_month].height = 22

    labels = [
        ("Total spent", f"=SUMIFS({sum_rng},{month_rng},$B$26,{cat_rng},$D$26)", MONEY),
        ("Number of transactions", f"=COUNTIFS({month_rng},$B$26,{cat_rng},$D$26)", "0"),
        ("Average per transaction", "=IFERROR(B27/B28,0)", MONEY),
    ]
    for i, (lab, formula, fmt) in enumerate(labels):
        r = 27 + i
        a = ws.cell(row=r, column=1, value=lab)
        a.font = Font(name=FONT_BASE, size=11, color=GRAY_700)
        a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cell = ws.cell(row=r, column=2, value=formula)
        result_cell(cell, fmt)
        ws.row_dimensions[r].height = 22

    memo(ws, 30, "Change the yellow cells: Month = 2026-10 / 2026-11 / 2026-12, Category = Food / Transport / Housing / Shopping.")

    # ------------------------------------------------ Notes
    banner(ws, 32, "Good to know")
    notes = [
        "SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...) - every range must be the same height.",
        "COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2], ...) - counts the rows that match every pair.",
        "Share % = category total / grand total ($F$9); Avg / txn = month total / month count.",
        "Monthly_Summary expects Month as TEXT (2026-10). Column B on Transactions builds it with =TEXT(A2,\"yyyy-mm\").",
        "Add new transactions by inserting rows ABOVE row 21 so the $2:$21 ranges grow with the table.",
        "SUMIFS and COUNTIFS work in Excel 2007 or later and in Google Sheets.",
    ]
    for i, n in enumerate(notes):
        memo(ws, 33 + i, "•  " + n, height=17)


def main():
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Transactions"
    build_transactions(ws1)
    ws2 = wb.create_sheet("Monthly_Summary")
    build_summary(ws2)
    # Excel recalculates every formula when the file is opened.
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    wb.save(OUT)
    print("wrote", OUT, OUT.stat().st_size, "bytes")


if __name__ == "__main__":
    main()

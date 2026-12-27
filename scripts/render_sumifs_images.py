#!/usr/bin/env python3
"""Render the two article figures (Excel-style sheet captures) for guide #2.

    assets/images/sumifs-transactions-sheet.png  Transactions sheet + formula bar (=TEXT(A2,"yyyy-mm"))
    assets/images/sumifs-monthly-summary.png     Monthly_Summary sheet: SUMIFS / COUNTIFS matrices + result card

All text is English / plain ASCII on purpose so the figures render identically
on any machine (no CJK fonts required).

Run from the repository root:  python3 scripts/render_sumifs_images.py
"""
import sys
from pathlib import Path

sys.dont_write_bytecode = True

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Rectangle

from build_sumifs_workbook import CATEGORIES, MONTHS, TRANSACTIONS

ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT / "assets" / "images"
DPI = 100
SCALE = 2  # render at 2x pixel density for crisp screenshots

SANS = "Liberation Sans"
MONO = "Liberation Mono"

# ----- palette (Tailwind-ish emerald + neutral greys)
EMERALD_900 = "#064E3B"
EMERALD_800 = "#065F46"
EMERALD_700 = "#047857"
EMERALD_600 = "#059669"
EMERALD_500 = "#10B981"
EMERALD_300 = "#6EE7B7"
EMERALD_200 = "#A7F3D0"
EMERALD_100 = "#D1FAE5"
EMERALD_50 = "#ECFDF5"
GRAY_900 = "#111827"
GRAY_800 = "#1F2937"
GRAY_700 = "#374151"
GRAY_600 = "#4B5563"
GRAY_500 = "#6B7280"
GRAY_400 = "#9CA3AF"
GRAY_300 = "#CBD5E1"
GRAY_200 = "#E2E8F0"
GRAY_100 = "#F1F5F9"
AMBER_50 = "#FFFBEB"
AMBER_100 = "#FEF3C7"
AMBER_200 = "#FDE68A"
AMBER_700 = "#B45309"
AMBER_800 = "#92400E"
AMBER_900 = "#78350F"


# ----- formatting helpers
def money(v):
    return f"${v:,.2f}"


def pct(v):
    return f"{v * 100:.1f}%"


def pt(px):
    """Convert a 1x pixel size to points for the figure's dpi."""
    return px * 72.0 / DPI


def new_canvas(w, h, bg="#FFFFFF"):
    fig = plt.figure(figsize=(w / DPI, h / DPI), dpi=DPI * SCALE, facecolor=bg)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, w)
    ax.set_ylim(h, 0)  # y grows downwards like screen coordinates
    ax.axis("off")
    return fig, ax


def rect(ax, x, y, w, h, face=None, edge=None, lw=1.0, z=2, radius=0):
    if radius:
        p = FancyBboxPatch(
            (x, y), w, h,
            boxstyle=f"round,pad=0,rounding_size={radius}",
            facecolor=face if face else "none",
            edgecolor=edge if edge else "none",
            linewidth=lw, zorder=z,
        )
    else:
        p = Rectangle(
            (x, y), w, h,
            facecolor=face if face else "none",
            edgecolor=edge if edge else "none",
            linewidth=lw, zorder=z,
        )
    ax.add_patch(p)
    return p


def text(ax, x, y, s, size=15, color=GRAY_800, weight="normal", family=SANS,
         ha="left", va="center", z=5, style="normal"):
    s = str(s).replace("$", r"\$")  # keep "$" literal - disable matplotlib mathtext
    return ax.text(x, y, s, fontsize=pt(size), color=color, fontweight=weight,
                   fontfamily=family, ha=ha, va=va, zorder=z, fontstyle=style)


def title_bar(ax, w, filename):
    rect(ax, 0, 0, w, 52, face=EMERALD_800, z=1)
    rect(ax, 22, 13, 26, 26, face=EMERALD_600, radius=6, z=2)
    text(ax, 35, 26.5, "S", size=16, color="#FFFFFF", weight="bold", ha="center")
    text(ax, 60, 26.5, "SheetLab", size=16, color="#FFFFFF", weight="bold")
    text(ax, 162, 26.5, "·", size=16, color=EMERALD_300)
    text(ax, 180, 26.5, filename, size=15, color=EMERALD_200)
    text(ax, w - 24, 26.5, "SheetLab sample workbook", size=13, color=EMERALD_300, ha="right")


def formula_bar(ax, x0, name_ref, formula, w, fsize=16):
    rect(ax, 0, 52, w, 52, face="#FFFFFF", z=1)
    rect(ax, 0, 103, w, 1.2, face=GRAY_300, z=2)
    rect(ax, x0, 63, 88, 30, face="#FFFFFF", edge="#94A3B8", lw=1.1, radius=3, z=3)
    text(ax, x0 + 44, 78, name_ref, size=15, color=GRAY_900, ha="center")
    rect(ax, x0 + 100, 64, 1.2, 28, face=GRAY_300, z=3)
    text(ax, x0 + 116, 79, "fx", size=16, color=GRAY_500, style="italic", weight="bold")
    text(ax, x0 + 148, 79, formula, size=fsize, color=GRAY_900, family=MONO)


def sheet_tabs(ax, w, y, active, inactive):
    rect(ax, 0, y, w, 44, face=GRAY_100, z=1)
    rect(ax, 0, y, w, 1.2, face=GRAY_300, z=2)
    x = 32
    tw = 150
    rect(ax, x, y + 1, tw, 43, face="#FFFFFF", edge=GRAY_300, lw=1, z=3)
    rect(ax, x, y + 40, tw, 4, face=EMERALD_600, z=4)
    text(ax, x + tw / 2, y + 21, active, size=15, color=EMERALD_800, weight="bold", ha="center")
    x += tw
    for name in inactive:
        tw2 = 190
        text(ax, x + tw2 / 2, y + 21, name, size=15, color=GRAY_500, ha="center")
        x += tw2


# ======================================================================
# Figure 1 - Transactions sheet with =TEXT(A2,"yyyy-mm") in the formula bar
# ======================================================================
TXN_COL_W = [150, 128, 128, 336, 150]
TXN_RH = 52
TXN_HEADERS = ["Date", "Month", "Category", "Description", "Amount"]


def render_transactions_sheet():
    W, H = 1140, 852
    nrows = 15                       # Excel rows 1..15 (header + 14 expenses)
    row_heights = [40] + [38] * (nrows - 1)
    fig, ax = new_canvas(W, H)
    grid_w = TXN_RH + sum(TXN_COL_W)
    x0 = (W - grid_w) / 2

    title_bar(ax, W, "sumifs-monthly-budget-tracker.xlsx")
    formula_bar(ax, x0, "B2", '=TEXT(A2,"yyyy-mm")', W)

    top = 112
    hdr_h = 38
    col_lefts = [x0 + TXN_RH]
    for cw in TXN_COL_W:
        col_lefts.append(col_lefts[-1] + cw)
    col_letters = ["A", "B", "C", "D", "E"]

    # column letter band
    rect(ax, x0, top, TXN_RH, hdr_h, face=GRAY_200, edge=GRAY_300, lw=1)
    for i, letter in enumerate(col_letters):
        x = col_lefts[i]
        cw = TXN_COL_W[i]
        rect(ax, x, top, cw, hdr_h, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, x + cw / 2, top + hdr_h / 2, letter, size=13.5, color=GRAY_600, ha="center")

    row_tops = []
    y = top + hdr_h
    for h in row_heights:
        row_tops.append(y)
        y += h
    bottom = y

    # cell backgrounds
    for r in range(nrows):
        ry, rh = row_tops[r], row_heights[r]
        rect(ax, x0, ry, TXN_RH, rh, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, x0 + TXN_RH / 2, ry + rh / 2, str(r + 1), size=13, color=GRAY_500, ha="center")
        for i, cw in enumerate(TXN_COL_W):
            if r == 0:
                face = EMERALD_600
            else:
                face = EMERALD_50 if (r + 1) % 2 == 0 else "#FFFFFF"
            rect(ax, col_lefts[i], ry, cw, rh, face=face, edge=GRAY_200, lw=1)

    # header labels
    for i, h in enumerate(TXN_HEADERS):
        text(ax, col_lefts[i] + TXN_COL_W[i] / 2, row_tops[0] + row_heights[0] / 2, h,
             size=15, color="#FFFFFF", weight="bold", ha="center")

    # data rows 2..15
    for idx, (d, category, desc, amount) in enumerate(TRANSACTIONS[: nrows - 1]):
        r = idx + 1
        ry, rh = row_tops[r], row_heights[r]
        ym = ry + rh / 2
        text(ax, col_lefts[0] + TXN_COL_W[0] / 2, ym, d, size=14.5, color=GRAY_700, ha="center")
        text(ax, col_lefts[1] + TXN_COL_W[1] / 2, ym, d[:7], size=14.5, color=GRAY_700, ha="center")
        text(ax, col_lefts[2] + TXN_COL_W[2] / 2, ym, category, size=14.5, color=GRAY_700, ha="center")
        text(ax, col_lefts[3] + 16, ym, desc, size=14.5, color=GRAY_700, ha="left")
        text(ax, col_lefts[4] + TXN_COL_W[4] - 16, ym, money(amount), size=14.5, color=GRAY_700, ha="right")

    # selected cell B2 (row index 1, col index 1)
    sx, sy = col_lefts[1], row_tops[1]
    sw, sh = TXN_COL_W[1], row_heights[1]
    rect(ax, sx + 1, sy + 1, sw - 2, sh - 2, edge=EMERALD_600, lw=2.6, z=6)
    rect(ax, sx + sw - 9, sy + sh - 9, 8, 8, face=EMERALD_600, edge="#FFFFFF", lw=1, z=7)
    # Excel-style column letter + row number highlight
    rect(ax, col_lefts[1], top, TXN_COL_W[1], hdr_h, face=EMERALD_100, edge=GRAY_300, lw=1, z=5)
    text(ax, col_lefts[1] + TXN_COL_W[1] / 2, top + hdr_h / 2, "B", size=13.5,
         color=EMERALD_800, weight="bold", ha="center", z=6)
    rect(ax, col_lefts[1], top + hdr_h - 4, TXN_COL_W[1], 4, face=EMERALD_600, z=6)
    rect(ax, x0, row_tops[1], TXN_RH, row_heights[1], face=EMERALD_100, edge=GRAY_300, lw=1, z=5)
    text(ax, x0 + TXN_RH / 2, row_tops[1] + row_heights[1] / 2, "2", size=13,
         color=EMERALD_800, weight="bold", ha="center", z=6)

    # legend strip under the grid
    ly = bottom + 24
    rect(ax, 32, ly, 20, 20, face=EMERALD_100, edge=EMERALD_600, lw=1.6, radius=3, z=4)
    text(ax, 62, ly + 10, 'Column B is a formula:  =TEXT(A2,"yyyy-mm")  ->  the text month key ( 2026-10 ) '
                          'that SUMIFS matches on.', size=14.5, color=EMERALD_900)
    text(ax, 32, ly + 36, "20 sample expenses in rows 2-21  ·  TOTAL in E23 (=SUM(E2:E21))  ·  "
                          "AutoFilter A1:E21  ·  Freeze Panes at A2", size=13.5, color=GRAY_500, style="italic")

    sheet_tabs(ax, W, H - 44, "Transactions", ("Monthly_Summary",))
    out = IMG_DIR / "sumifs-transactions-sheet.png"
    fig.savefig(out, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    print("wrote", out)


# ======================================================================
# Tables (same numbers the formulas in the workbook produce)
# ======================================================================
def build_tables():
    month_sum = {m: {} for m in MONTHS}
    month_cnt = {m: {} for m in MONTHS}
    for m in MONTHS:
        for c in CATEGORIES:
            rows = [a for d, cat, _desc, a in TRANSACTIONS if d[:7] == m and cat == c]
            month_sum[m][c] = round(sum(rows), 2)
            month_cnt[m][c] = len(rows)
    cat_total = {c: round(sum(month_sum[m][c] for m in MONTHS), 2) for c in CATEGORIES}
    grand = round(sum(cat_total.values()), 2)
    month_total = {m: round(sum(month_sum[m][c] for c in CATEGORIES), 2) for m in MONTHS}
    month_count = {m: sum(month_cnt[m][c] for c in CATEGORIES) for m in MONTHS}
    return month_sum, month_cnt, cat_total, grand, month_total, month_count


# ======================================================================
# Figure 2 - Monthly_Summary sheet: SUMIFS / COUNTIFS matrices + result card
# ======================================================================
SUM_COL_W = [126, 118, 118, 118, 118, 142, 88]
SUM_RH = 52
SUM_HEADERS_1 = ["Month"] + CATEGORIES + ["Month Total", "Share"]
SUM_HEADERS_2 = ["Month"] + CATEGORIES + ["Month Count", "Avg / txn"]


def render_monthly_summary():
    month_sum, month_cnt, cat_total, grand, month_total, month_count = build_tables()

    W, H = 1380, 812
    row_heights = [34, 24, 12, 26, 34, 38, 38, 38, 38, 38, 12, 26, 34, 38, 38, 38, 38]  # rows 1..17
    fig, ax = new_canvas(W, H)
    x0 = 28

    title_bar(ax, W, "sumifs-monthly-budget-tracker.xlsx")
    formula = "=SUMIFS(Transactions!$E$2:$E$21,Transactions!$B$2:$B$21,$A6,Transactions!$C$2:$C$21,B$5)"
    formula_bar(ax, x0, "B6", formula, W, fsize=15)

    top = 112
    hdr_h = 38
    col_lefts = [x0 + SUM_RH]
    for cw in SUM_COL_W:
        col_lefts.append(col_lefts[-1] + cw)
    grid_right = col_lefts[-1]
    col_letters = ["A", "B", "C", "D", "E", "F", "G"]

    # column letter band
    rect(ax, x0, top, SUM_RH, hdr_h, face=GRAY_200, edge=GRAY_300, lw=1)
    for i, letter in enumerate(col_letters):
        x = col_lefts[i]
        cw = SUM_COL_W[i]
        rect(ax, x, top, cw, hdr_h, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, x + cw / 2, top + hdr_h / 2, letter, size=13.5, color=GRAY_600, ha="center")

    row_tops = []
    y = top + hdr_h
    for h in row_heights:
        row_tops.append(y)
        y += h
    bottom = y

    # row number headers + plain white cells
    for r in range(len(row_heights)):
        ry, rh = row_tops[r], row_heights[r]
        rect(ax, x0, ry, SUM_RH, rh, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, x0 + SUM_RH / 2, ry + rh / 2, str(r + 1), size=13, color=GRAY_500, ha="center")
        for i, cw in enumerate(SUM_COL_W):
            rect(ax, col_lefts[i], ry, cw, rh, face="#FFFFFF", edge=GRAY_200, lw=1)

    def band_row(r, face):
        for i, cw in enumerate(SUM_COL_W):
            rect(ax, col_lefts[i], row_tops[r], cw, row_heights[r], face=face, edge=GRAY_200, lw=1, z=3)

    def banner_row(r, label, face, color, size=14.5, weight="bold"):
        ry, rh = row_tops[r], row_heights[r]
        rect(ax, x0 + SUM_RH, ry, grid_right - (x0 + SUM_RH), rh, face=face, edge=GRAY_200, lw=1, z=3)
        text(ax, col_lefts[0] + 14, ry + rh / 2, label, size=size, color=color, weight=weight, z=6)

    def put(r, ci, s, *, size=14.5, color=GRAY_700, weight="normal", ha="center", family=SANS,
            face=None, edge=None, lw=1.0, pad=14, z=6):
        ry, rh = row_tops[r], row_heights[r]
        x, cw = col_lefts[ci], SUM_COL_W[ci]
        if face is not None or edge is not None:
            rect(ax, x, ry, cw, rh, face=face, edge=edge if edge else GRAY_200, lw=lw, z=4)
        cx = x + cw / 2 if ha == "center" else (x + pad if ha == "left" else x + cw - pad)
        text(ax, cx, ry + rh / 2, s, size=size, color=color, weight=weight, ha=ha, family=family, z=z)

    # ---- row 1 title banner, row 2 note, row 4 section banner
    banner_row(0, "Monthly Summary - SUMIFS & COUNTIFS", EMERALD_800, "#FFFFFF", size=16)
    banner_row(1, "Every number below is a live formula over Transactions!rows 2-21 - edit a transaction "
                  "and the totals update.", "#FFFFFF", GRAY_500, size=13.5, weight="normal")
    banner_row(3, "1   Spending by month and category   ( SUMIFS )", EMERALD_100, EMERALD_900, size=14)

    # ---- row 5 headers (index 4)
    for ci, h in enumerate(SUM_HEADERS_1):
        put(4, ci, h, size=14, color="#FFFFFF", weight="bold", face=EMERALD_600, edge=GRAY_200)

    # ---- rows 6-8: SUMIFS matrix (indices 5..7)
    for i, m in enumerate(MONTHS):
        r = 5 + i
        band_row(r, EMERALD_50 if i % 2 == 0 else "#FFFFFF")
        put(r, 0, m, color=GRAY_700)
        for ci, c in enumerate(CATEGORIES):
            put(r, 1 + ci, money(month_sum[m][c]), color=EMERALD_900, weight="bold",
                ha="right", face=EMERALD_100, edge=GRAY_200)  # highlighted result block B6:E8
        put(r, 5, money(month_total[m]), color=EMERALD_800, weight="bold", ha="right")
        put(r, 6, pct(month_total[m] / grand), color=GRAY_600)

    # ---- row 9: All months (index 8)
    band_row(8, EMERALD_100)
    put(8, 0, "All months", color=EMERALD_900, weight="bold")
    for ci, c in enumerate(CATEGORIES):
        put(8, 1 + ci, money(cat_total[c]), color=EMERALD_900, weight="bold", ha="right", z=7)
    put(8, 5, money(grand), color=EMERALD_900, weight="bold", ha="right", z=7)
    put(8, 6, pct(1.0), color=EMERALD_900, weight="bold", z=7)
    rect(ax, x0 + SUM_RH, row_tops[8], grid_right - (x0 + SUM_RH), 2.2, face=EMERALD_600, z=8)
    rect(ax, x0 + SUM_RH, row_tops[8] + row_heights[8] - 2.4, grid_right - (x0 + SUM_RH), 2.4,
         face=EMERALD_600, z=8)

    # ---- row 10: Share of total (index 9)
    band_row(9, "#FFFFFF")
    put(9, 0, "Share of total", color=GRAY_700)
    for ci, c in enumerate(CATEGORIES):
        put(9, 1 + ci, pct(cat_total[c] / grand), color=EMERALD_800, size=14)
    put(9, 5, pct(1.0), color=EMERALD_800, size=14)
    put(9, 6, pct(1.0), color=EMERALD_800, size=14)

    # ---- row 12 section banner (index 11), row 13 headers (index 12)
    banner_row(11, "2   Transaction count by month and category   ( COUNTIFS )", EMERALD_100, EMERALD_900, size=14)
    for ci, h in enumerate(SUM_HEADERS_2):
        put(12, ci, h, size=14, color="#FFFFFF", weight="bold", face=EMERALD_600, edge=GRAY_200)

    # ---- rows 14-16: COUNTIFS matrix (indices 13..15)
    for i, m in enumerate(MONTHS):
        r = 13 + i
        band_row(r, EMERALD_50 if i % 2 == 0 else "#FFFFFF")
        put(r, 0, m, color=GRAY_700)
        for ci, c in enumerate(CATEGORIES):
            put(r, 1 + ci, str(month_cnt[m][c]), color=EMERALD_900, weight="bold")
        put(r, 5, str(month_count[m]), color=EMERALD_800, weight="bold")
        put(r, 6, money(month_total[m] / month_count[m]), color=GRAY_600, ha="right", size=13.5)

    # ---- row 17: All months (index 16)
    band_row(16, EMERALD_100)
    put(16, 0, "All months", color=EMERALD_900, weight="bold")
    for ci, c in enumerate(CATEGORIES):
        put(16, 1 + ci, str(sum(month_cnt[m][c] for m in MONTHS)), color=EMERALD_900, weight="bold", z=7)
    put(16, 5, str(sum(month_count.values())), color=EMERALD_900, weight="bold", z=7)
    put(16, 6, money(grand / sum(month_count.values())), color=EMERALD_900, weight="bold", ha="right", z=7)
    rect(ax, x0 + SUM_RH, row_tops[16], grid_right - (x0 + SUM_RH), 2.2, face=EMERALD_600, z=8)
    rect(ax, x0 + SUM_RH, row_tops[16] + row_heights[16] - 2.4, grid_right - (x0 + SUM_RH), 2.4,
         face=EMERALD_600, z=8)

    # ---- selected cell B6 (row index 5, col index 1)
    sx, sy = col_lefts[1], row_tops[5]
    sw, sh = SUM_COL_W[1], row_heights[5]
    rect(ax, sx + 1, sy + 1, sw - 2, sh - 2, face=EMERALD_200, edge=EMERALD_600, lw=2.6, z=9)
    text(ax, sx + sw - 14, sy + sh / 2, money(month_sum[MONTHS[0]][CATEGORIES[0]]), size=14.5,
         color=EMERALD_900, weight="bold", ha="right", z=10)
    rect(ax, sx + sw - 9, sy + sh - 9, 8, 8, face=EMERALD_600, edge="#FFFFFF", lw=1, z=10)
    # column letter B + row number 6 highlight
    rect(ax, col_lefts[1], top, SUM_COL_W[1], hdr_h, face=EMERALD_100, edge=GRAY_300, lw=1, z=6)
    text(ax, col_lefts[1] + SUM_COL_W[1] / 2, top + hdr_h / 2, "B", size=13.5,
         color=EMERALD_800, weight="bold", ha="center", z=7)
    rect(ax, col_lefts[1], top + hdr_h - 4, SUM_COL_W[1], 4, face=EMERALD_600, z=7)
    rect(ax, x0, row_tops[5], SUM_RH, row_heights[5], face=EMERALD_100, edge=GRAY_300, lw=1, z=6)
    text(ax, x0 + SUM_RH / 2, row_tops[5] + row_heights[5] / 2, "6", size=13,
         color=EMERALD_800, weight="bold", ha="center", z=7)

    # ==============================================================
    # Right-hand mini summary card
    # ==============================================================
    cx0, cy0, cw, ch = 934, top, 418, bottom - top
    rect(ax, cx0, cy0, cw, ch, face="#FFFFFF", edge=EMERALD_200, lw=2.2, radius=16, z=3)
    pad = 24
    lx, rx = cx0 + pad, cx0 + cw - pad

    text(ax, lx, cy0 + 32, "MONTHLY SUMMARY RESULT", size=13.5, color=EMERALD_600, weight="bold")
    rect(ax, lx, cy0 + 52, cw - 2 * pad, 1.4, face=EMERALD_100, z=4)

    text(ax, lx, cy0 + 82, "Total spending - Oct to Dec 2026", size=14, color=GRAY_500)
    text(ax, rx, cy0 + 132, money(grand), size=40, color=EMERALD_700, weight="bold", ha="right")
    rect(ax, lx, cy0 + 170, cw - 2 * pad, 1.2, face=GRAY_200, z=4)

    def kv(y, label, value, vsize=15.5):
        text(ax, lx, y, label, size=14.5, color=GRAY_500)
        text(ax, rx, y, value, size=vsize, color=GRAY_900, weight="bold", ha="right")

    top_cat = max(CATEGORIES, key=lambda c: cat_total[c])
    top_month = max(MONTHS, key=lambda m: month_total[m])
    total_txn = sum(month_count.values())
    kv(cy0 + 202, "Largest category", f"{top_cat}  {pct(cat_total[top_cat] / grand)}")
    kv(cy0 + 238, "Transactions", str(total_txn))
    kv(cy0 + 274, "Average / transaction", money(grand / total_txn))
    kv(cy0 + 310, "Highest month", f"{top_month}  {money(month_total[top_month])}")
    rect(ax, lx, cy0 + 336, cw - 2 * pad, 1.2, face=GRAY_200, z=4)

    text(ax, lx, cy0 + 358, "CATEGORY SHARE", size=12.5, color=GRAY_500, weight="bold")
    bar_x = lx + 86
    bar_max = 168
    scale = max(cat_total.values())
    for i, c in enumerate(CATEGORIES):
        ry = cy0 + 386 + i * 26
        text(ax, lx, ry, c, size=14, color=GRAY_700)
        rect(ax, bar_x, ry - 5, bar_max, 10, face=GRAY_100, edge=None, radius=5, z=4)
        rect(ax, bar_x, ry - 5, max(6, bar_max * cat_total[c] / scale), 10, face=EMERALD_500, radius=5, z=5)
        text(ax, rx, ry, pct(cat_total[c] / grand), size=13.5, color=EMERALD_800, weight="bold", ha="right")

    # footer chip inside the card
    rect(ax, lx, cy0 + 486, cw - 2 * pad, 38, face=EMERALD_50, edge=EMERALD_100, lw=1.2, radius=8, z=4)
    text(ax, cx0 + cw / 2, cy0 + 505, "No pivot table - add a row, totals refresh", size=13.5,
         color=EMERALD_800, weight="bold", ha="center", z=5)

    # ==============================================================
    # Legend strip under the grid
    # ==============================================================
    ly = bottom + 22
    rect(ax, 32, ly, 20, 20, face=EMERALD_100, edge=EMERALD_600, lw=1.6, radius=3, z=4)
    text(ax, 62, ly + 10, "SUMIFS results B6:E8  -  one formula copied across and down", size=14,
         color=EMERALD_900)
    rect(ax, 522, ly, 20, 20, face=EMERALD_100, edge=EMERALD_200, lw=1.2, radius=3, z=4)
    text(ax, 552, ly + 10, "F: month total =SUM(B6:E6)   G: share = F6 / $F$9", size=14, color=GRAY_700)
    text(ax, 32, ly + 36, "COUNTIFS (rows 14-17) counts the transactions behind each cell; "
                          "Avg / txn = month total / month count.", size=13.5, color=GRAY_500, style="italic")

    sheet_tabs(ax, W, H - 44, "Monthly_Summary", ("Transactions",))
    out = IMG_DIR / "sumifs-monthly-summary.png"
    fig.savefig(out, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    print("wrote", out)


def main():
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    render_transactions_sheet()
    render_monthly_summary()


if __name__ == "__main__":
    main()

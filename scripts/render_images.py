#!/usr/bin/env python3
"""Render the two article figures (Excel-style sheet captures) with matplotlib.

    assets/images/xlookup-orders-sheet.png   Orders sheet + formula bar (=E2*F2)
    assets/images/xlookup-multi-formula.png  Multi-criteria XLOOKUP formula + matched row

All text is English / plain ASCII on purpose so the figures render identically
on any machine (no CJK fonts required).

Run from the repository root:  python3 scripts/render_images.py
"""
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Rectangle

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
GRAY_50 = "#F8FAFC"
AMBER_50 = "#FFFBEB"
AMBER_100 = "#FEF3C7"
AMBER_200 = "#FDE68A"
AMBER_300 = "#FCD34D"
AMBER_700 = "#B45309"
AMBER_800 = "#92400E"
AMBER_900 = "#78350F"

# ----- sheet data (same as scripts/build_workbook.py)
ORDERS = [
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
HEADERS = ["Order ID", "Region", "Product", "Channel", "Qty", "Unit Price", "Total"]
COL_LETTERS = ["A", "B", "C", "D", "E", "F", "G"]
COL_W = [170, 126, 204, 128, 96, 150, 150]  # px at 1x
RH = 52  # row header width


def money(v):
    return f"${v:,.2f}"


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
    return ax.text(x, y, s, fontsize=pt(size), color=color, fontweight=weight,
                   fontfamily=family, ha=ha, va=va, zorder=z, fontstyle=style)


def title_bar(ax, w, filename):
    rect(ax, 0, 0, w, 52, face=EMERALD_800, z=1)
    # little logo tile
    rect(ax, 22, 13, 26, 26, face=EMERALD_600, radius=6, z=2)
    text(ax, 35, 26.5, "S", size=16, color="#FFFFFF", weight="bold", ha="center")
    text(ax, 60, 26.5, "SheetLab", size=16, color="#FFFFFF", weight="bold")
    text(ax, 162, 26.5, "·", size=16, color=EMERALD_300)
    text(ax, 180, 26.5, filename, size=15, color=EMERALD_200)
    text(ax, w - 24, 26.5, "SheetLab sample workbook", size=13, color=EMERALD_300, ha="right")


def formula_bar(ax, x0, name_ref, formula, w):
    rect(ax, 0, 52, w, 52, face="#FFFFFF", z=1)
    rect(ax, 0, 103, w, 1.2, face=GRAY_300, z=2)
    # name box
    rect(ax, x0, 63, 88, 30, face="#FFFFFF", edge="#94A3B8", lw=1.1, radius=3, z=3)
    text(ax, x0 + 44, 78, name_ref, size=15, color=GRAY_900, ha="center")
    rect(ax, x0 + 100, 64, 1.2, 28, face=GRAY_300, z=3)
    text(ax, x0 + 116, 79, "fx", size=16, color=GRAY_500, style="italic", weight="bold")
    text(ax, x0 + 148, 79, formula, size=16, color=GRAY_900, family=MONO)


def sheet_grid(ax, x0, top, col_w=COL_W):
    """Draw column letter headers and row number headers.

    Returns (col_lefts, row_tops, row_heights).
    """
    col_lefts = [x0 + RH]
    for cw in col_w:
        col_lefts.append(col_lefts[-1] + cw)
    # column letter header band
    hdr_y0, hdr_h = top, 38   # 112..150
    rect(ax, x0, hdr_y0, RH, hdr_h, face=GRAY_200, edge=GRAY_300, lw=1)
    for i, letter in enumerate(COL_LETTERS):
        x = col_lefts[i]
        cw = col_w[i]
        rect(ax, x, hdr_y0, cw, hdr_h, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, x + cw / 2, hdr_y0 + hdr_h / 2, letter, size=13.5, color=GRAY_600, ha="center")

    # rows
    row_heights = [40] + [38] * 9 + [30, 42]  # rows 1..12
    row_tops = []
    y = hdr_y0 + hdr_h
    for h in row_heights:
        row_tops.append(y)
        y += h
    bottom = y

    # row number headers
    for r in range(12):
        ry = row_tops[r]
        rh = row_heights[r]
        rect(ax, x0, ry, RH, rh, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, x0 + RH / 2, ry + rh / 2, str(r + 1), size=13, color=GRAY_500, ha="center")

    # cell backgrounds / borders (data area)
    for r in range(12):
        ry = row_tops[r]
        rh = row_heights[r]
        for i, cw in enumerate(col_w):
            x = col_lefts[i]
            if r == 0:
                face = EMERALD_600
            elif r == 11:
                face = EMERALD_100
            else:
                face = EMERALD_50 if (r + 1) % 2 == 0 and r < 10 else "#FFFFFF"
            rect(ax, x, ry, cw, rh, face=face, edge=GRAY_200, lw=1)
    return col_lefts, row_tops, row_heights, bottom


def draw_orders(ax, col_lefts, row_tops, row_heights):
    """Write the Orders content into an already-drawn grid."""
    cw = COL_W
    # header labels
    for i, h in enumerate(HEADERS):
        text(ax, col_lefts[i] + cw[i] / 2, row_tops[0] + row_heights[0] / 2, h,
             size=15, color="#FFFFFF", weight="bold", ha="center")

    totals = []
    for idx, (oid, region, product, channel, qty, price) in enumerate(ORDERS):
        r = idx + 1  # row index for data (rows 2..10 -> r=1..9)
        y = row_tops[r] + row_heights[r] / 2
        total = qty * price
        totals.append(total)
        text(ax, col_lefts[0] + cw[0] / 2, y, oid, size=15, color=GRAY_700, ha="center")
        text(ax, col_lefts[1] + cw[1] / 2, y, region, size=15, color=GRAY_700, ha="center")
        text(ax, col_lefts[2] + 16, y, product, size=15, color=GRAY_700, ha="left")
        text(ax, col_lefts[3] + cw[3] / 2, y, channel, size=15, color=GRAY_700, ha="center")
        text(ax, col_lefts[4] + cw[4] - 16, y, str(qty), size=15, color=GRAY_700, ha="right")
        text(ax, col_lefts[5] + cw[5] - 16, y, money(price), size=15, color=GRAY_700, ha="right")
        text(ax, col_lefts[6] + cw[6] - 16, y, money(total), size=15, color=GRAY_700, ha="right")

    # TOTAL row (row 12 -> index 11)
    ry = row_tops[11]
    rh = row_heights[11]
    y = ry + rh / 2
    # merged A:D label
    text(ax, col_lefts[3] + cw[3] - 18, y, "TOTAL", size=16, color=EMERALD_800,
         weight="bold", ha="right")
    for i in range(1, 4):
        rect(ax, col_lefts[i], ry, cw[i], rh, face=EMERALD_100, edge=GRAY_200, lw=1)
    text(ax, col_lefts[4] + cw[4] - 16, y, str(sum(o[4] for o in ORDERS)), size=16,
         color=EMERALD_800, weight="bold", ha="right")
    text(ax, col_lefts[6] + cw[6] - 16, y, money(sum(totals)), size=16,
         color=EMERALD_800, weight="bold", ha="right")
    # top accent border on total row
    rect(ax, col_lefts[0], ry, sum(cw), 2.2, face=EMERALD_600, z=4)
    rect(ax, col_lefts[0], ry + rh - 2.4, sum(cw), 2.4, face=EMERALD_600, z=4)
    return totals


def sheet_tabs(ax, w, y, active="Orders", inactive=("Lookup_Guide",)):
    rect(ax, 0, y, w, 44, face=GRAY_100, z=1)
    rect(ax, 0, y, w, 1.2, face=GRAY_300, z=2)
    # active tab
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


# =====================================================================
# Figure 1 — Orders sheet with =E2*F2 in the formula bar
# =====================================================================
def render_orders_sheet():
    W, H = 1140, 700
    fig, ax = new_canvas(W, H)
    x0 = (W - (RH + sum(COL_W))) / 2  # 32
    title_bar(ax, W, "xlookup-multi-criteria.xlsx")
    formula_bar(ax, x0, "G2", "=E2*F2", W)
    col_lefts, row_tops, row_heights, bottom = sheet_grid(ax, x0, 112)
    draw_orders(ax, col_lefts, row_tops, row_heights)

    # selected cell G2 (row index 1) — emerald outline + fill handle
    sx, sy = col_lefts[6], row_tops[1]
    sw, sh = COL_W[6], row_heights[1]
    rect(ax, sx + 1, sy + 1, sw - 2, sh - 2, edge=EMERALD_600, lw=2.6, z=6)
    rect(ax, sx + sw - 9, sy + sh - 9, 8, 8, face=EMERALD_600, edge="#FFFFFF", lw=1, z=7)
    # highlight the selected column letter and row number (Excel style)
    text(ax, col_lefts[6] + COL_W[6] / 2, 112 + 19, "G", size=13.5, color=EMERALD_800,
         weight="bold", ha="center", z=6)
    rect(ax, col_lefts[6], 112 + 34, COL_W[6], 4, face=EMERALD_600, z=6)
    text(ax, x0 + RH / 2, row_tops[1] + row_heights[1] / 2, "2", size=13,
         color=EMERALD_800, weight="bold", ha="center", z=6)

    sheet_tabs(ax, W, H - 44)
    out = IMG_DIR / "xlookup-orders-sheet.png"
    fig.savefig(out, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    print("wrote", out)


# =====================================================================
# Figure 2 — multi-criteria XLOOKUP: formula bar, matching row, result card
# =====================================================================
def render_multi_formula():
    W, H = 1520, 720
    fig, ax = new_canvas(W, H)
    x0 = 32
    title_bar(ax, W, "xlookup-multi-criteria.xlsx")
    formula = '=XLOOKUP(1, (B2:B10="East") * (C2:C10="USB-C Hub"), F2:F10)'
    formula_bar(ax, x0, "F6", formula, W)
    col_lefts, row_tops, row_heights, bottom = sheet_grid(ax, x0, 112)
    totals = draw_orders(ax, col_lefts, row_tops, row_heights)

    # --- highlight column letters B, C (criteria) and F (return array)
    for ci, edge in ((1, AMBER_700), (2, AMBER_700), (5, EMERALD_600)):
        hx, hw = col_lefts[ci], COL_W[ci]
        rect(ax, hx, 112, hw, 38, face=(AMBER_100 if ci != 5 else EMERALD_100),
             edge=GRAY_300, lw=1, z=5)
        text(ax, hx + hw / 2, 112 + 19, COL_LETTERS[ci], size=13.5,
             color=(AMBER_800 if ci != 5 else EMERALD_800), weight="bold", ha="center", z=6)
        rect(ax, hx, 112 + 34, hw, 4, face=edge, z=6)

    # --- matched row 6 (row index 5)
    r = 5
    ry, rh = row_tops[r], row_heights[r]
    # row number header tint
    rect(ax, x0, ry, RH, rh, face=EMERALD_100, edge=GRAY_300, lw=1, z=5)
    text(ax, x0 + RH / 2, ry + rh / 2, "6", size=13, color=EMERALD_800, weight="bold",
         ha="center", z=6)

    # B6 and C6 — matched criteria (amber)
    for ci in (1, 2):
        cx, cw = col_lefts[ci], COL_W[ci]
        rect(ax, cx + 1, ry + 1, cw - 2, rh - 2, face=AMBER_200, edge=AMBER_700, lw=1.8, z=6)
    text(ax, col_lefts[1] + COL_W[1] / 2, ry + rh / 2, "East", size=15.5, color=AMBER_900,
         weight="bold", ha="center", z=7)
    text(ax, col_lefts[2] + 16, ry + rh / 2, "USB-C Hub", size=15.5, color=AMBER_900,
         weight="bold", ha="left", z=7)

    # F6 — the value XLOOKUP returns (emerald)
    fx, fw = col_lefts[5], COL_W[5]
    rect(ax, fx + 1, ry + 1, fw - 2, rh - 2, face=EMERALD_200, edge=EMERALD_600, lw=2.6, z=6)
    text(ax, fx + fw - 16, ry + rh / 2, money(ORDERS[r - 1][5]), size=16.5, color=EMERALD_900,
         weight="bold", ha="right", z=7)
    rect(ax, fx + fw - 9, ry + rh - 9, 8, 8, face=EMERALD_600, edge="#FFFFFF", lw=1, z=7)

    # other cells of row 6 dimmed slightly so the matched row reads as a unit
    rect(ax, col_lefts[0] + 1, ry + 1, COL_W[0] - 2, rh - 2, edge=EMERALD_300, lw=1.4, z=6)
    rect(ax, col_lefts[3] + 1, ry + 1, COL_W[3] - 2, rh - 2, edge=EMERALD_300, lw=1.4, z=6)
    rect(ax, col_lefts[6] + 1, ry + 1, COL_W[6] - 2, rh - 2, edge=EMERALD_300, lw=1.4, z=6)

    # --- result card on the right
    cx0, cy0, cw, ch = 1150, 112, 338, 490
    rect(ax, cx0, cy0, cw, ch, face="#FFFFFF", edge=EMERALD_200, lw=2.2, radius=16, z=3)
    pad = 24
    lx, rx = cx0 + pad, cx0 + cw - pad

    text(ax, lx, cy0 + 34, "XLOOKUP RESULT", size=13.5, color=EMERALD_600, weight="bold")
    rect(ax, lx, cy0 + 54, cw - 2 * pad, 1.4, face=EMERALD_100, z=4)

    def kv(y, label, value, vsize=17, vcolor=GRAY_900, vweight="bold"):
        text(ax, lx, y, label, size=14.5, color=GRAY_500)
        text(ax, rx, y, value, size=vsize, color=vcolor, weight=vweight, ha="right")

    kv(cy0 + 92, "Region", "East")
    kv(cy0 + 134, "Product", "USB-C Hub")
    rect(ax, lx, cy0 + 164, cw - 2 * pad, 1.2, face=GRAY_200, z=4)
    text(ax, lx, cy0 + 196, "Unit Price  (returned by XLOOKUP)", size=14.5, color=GRAY_500)
    text(ax, rx, cy0 + 250, "$45.00", size=42, color=EMERALD_700, weight="bold", ha="right")
    rect(ax, lx, cy0 + 294, cw - 2 * pad, 1.2, face=GRAY_200, z=4)
    kv(cy0 + 330, "Matched row", "Row 6", vsize=16)
    kv(cy0 + 368, "Order", "ORD-1005", vsize=16)
    kv(cy0 + 406, "Channel", "Online", vsize=16)
    # footer chip inside the card
    rect(ax, lx, cy0 + 432, cw - 2 * pad, 38, face=EMERALD_50, edge=EMERALD_100, lw=1.2,
         radius=8, z=4)
    text(ax, cx0 + cw / 2, cy0 + 451, "1  →  first TRUE row in the 1/0 array", size=14,
         color=EMERALD_800, weight="bold", ha="center", z=5)

    # --- legend strip under the grid
    ly = 632
    rect(ax, 32, ly, 20, 20, face=AMBER_200, edge=AMBER_700, lw=1.6, radius=3, z=4)
    text(ax, 62, ly + 10, 'Criteria   (B2:B10="East") * (C2:C10="USB-C Hub")', size=15,
         color=AMBER_900, family=MONO)
    rect(ax, 560, ly, 20, 20, face=EMERALD_200, edge=EMERALD_600, lw=1.8, radius=3, z=4)
    text(ax, 590, ly + 10, "Return array   F2:F10", size=15, color=EMERALD_800, family=MONO)
    text(ax, 852, ly + 10, "Both TRUE → 1 × 1 = 1  →  first match = row 6", size=15,
         color=GRAY_700)
    text(ax, 32, ly + 42, "The downloadable workbook replaces the literal \"East\" / \"USB-C Hub\" with the input "
                          "cells B18 and B19, so you can type any Region + Product.", size=13.5,
         color=GRAY_500, style="italic")

    out = IMG_DIR / "xlookup-multi-formula.png"
    fig.savefig(out, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    print("wrote", out)


def main():
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    render_orders_sheet()
    render_multi_formula()


if __name__ == "__main__":
    main()

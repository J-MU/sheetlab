#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render the two article figures (Excel-style sheet captures) for the 2026 year-end tax lite calculator.

    assets/images/yearend-tax-2026-calculator-inputs.png   STEP 1 inputs (rows 1-20), B7 selected
    assets/images/yearend-tax-2026-calculator-result.png   STEP 3-4 results (rows 54-81), B80 selected

Numbers come from the built workbook (inputs) and the verified Python model (results),
so the figures always match assets/downloads/yearend-tax-2026-calculator-lite.xlsx.

Run from the repository root:  python3 scripts/render_yearend_tax_images.py
"""
import sys
from pathlib import Path

sys.dont_write_bytecode = True

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.font_manager import FontProperties
from matplotlib.patches import FancyBboxPatch, Rectangle
import matplotlib.patheffects as pe
import openpyxl

from verify_yearend_tax_lite import py_model, EXAMPLE

ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT / "assets" / "images"
XLSX = ROOT / "assets" / "downloads" / "yearend-tax-2026-calculator-lite.xlsx"
DPI = 100
SCALE = 2

FONT_KR = "/usr/share/fonts/pickle-hwp/NotoSansCJKkr-Regular.ttf"
FONT_KR_MONO = "/usr/share/fonts/pickle-hwp/NotoSansMonoCJKkr-Regular.ttf"

# ----- palette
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
AMBER_700 = "#B45309"
TEAL_800 = "#115E59"
TEAL_700 = "#0F766E"
BLUE_FILL = "#E0F2FE"
BLUE_LINE = "#3B82F6"
BLUE_TEXT = "#1D4ED8"
CALC_FILL = "#F1F5F9"


def pt(px):
    return px * 72.0 / DPI


def font_kr(size, mono=False):
    return FontProperties(fname=FONT_KR_MONO if mono else FONT_KR, size=pt(size))


def new_canvas(w, h, bg="#FFFFFF"):
    fig = plt.figure(figsize=(w / DPI, h / DPI), dpi=DPI * SCALE, facecolor=bg)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, w)
    ax.set_ylim(h, 0)
    ax.axis("off")
    return fig, ax


def rect(ax, x, y, w, h, face=None, edge=None, lw=1.0, z=2, radius=0):
    if radius:
        p = FancyBboxPatch((x, y), w, h, boxstyle=f"round,pad=0,rounding_size={radius}",
                           facecolor=face if face else "none",
                           edgecolor=edge if edge else "none", linewidth=lw, zorder=z)
    else:
        p = Rectangle((x, y), w, h, facecolor=face if face else "none",
                      edgecolor=edge if edge else "none", linewidth=lw, zorder=z)
    ax.add_patch(p)
    return p


def text(ax, x, y, s, size=14, color=GRAY_800, bold=False, family="kr",
         ha="left", va="center", z=5, italic=False):
    s = str(s).replace("$", r"\$")
    fp = font_kr(size, mono=(family == "mono"))
    if italic:
        fp.set_style("italic")
    t = ax.text(x, y, s, fontproperties=fp, color=color, ha=ha, va=va, zorder=z)
    if bold:
        t.set_path_effects([pe.withStroke(linewidth=max(0.35, pt(size) * 0.05), foreground=color)])
    return t


def text_w(s, size, mono=False):
    """Approximate rendered width in screen pixels."""
    base = size * (0.60 if mono else 1.0)
    w = 0.0
    for ch in str(s):
        if ord(ch) < 128:
            w += size * (0.60 if mono else 0.58)
        else:
            w += size * 1.0
    return w


def fit_size(s, max_w, base, mono=False, min_size=8.0):
    sz = base
    while sz > min_size and text_w(s, sz, mono) > max_w:
        sz -= 0.5
    return sz


def title_bar(ax, w, filename):
    rect(ax, 0, 0, w, 52, face=EMERALD_800, z=1)
    rect(ax, 22, 13, 26, 26, face=EMERALD_600, radius=6, z=2)
    text(ax, 35, 26.5, "S", size=16, color="#FFFFFF", bold=True, ha="center")
    text(ax, 60, 26.5, "SheetLab", size=16, color="#FFFFFF", bold=True)
    text(ax, 152, 26.5, "·", size=16, color=EMERALD_300)
    text(ax, 170, 26.5, filename, size=14.5, color=EMERALD_200)
    text(ax, w - 24, 26.5, "2026 귀속 연말정산 · 무료 간이판", size=13, color=EMERALD_300, ha="right")


def formula_bar(ax, x0, name_ref, formula, w, fsize=14, mono=True):
    rect(ax, 0, 52, w, 52, face="#FFFFFF", z=1)
    rect(ax, 0, 103, w, 1.2, face=GRAY_300, z=2)
    rect(ax, x0, 63, 88, 30, face="#FFFFFF", edge="#94A3B8", lw=1.1, radius=3, z=3)
    text(ax, x0 + 44, 78, name_ref, size=14, color=GRAY_900, ha="center")
    rect(ax, x0 + 100, 64, 1.2, 28, face=GRAY_300, z=3)
    text(ax, x0 + 116, 79, "fx", size=15, color=GRAY_500, bold=True, italic=True)
    fs = fit_size(formula, w - (x0 + 152) - 24, fsize, mono=mono)
    text(ax, x0 + 148, 79, formula, size=fs, color=GRAY_900, family="mono" if mono else "kr")


def sheet_tabs(ax, w, y, active, inactive):
    rect(ax, 0, y, w, 44, face=GRAY_100, z=1)
    rect(ax, 0, y, w, 1.2, face=GRAY_300, z=2)
    x = 28
    tw = 186
    rect(ax, x, y + 1, tw, 43, face="#FFFFFF", edge=GRAY_300, lw=1, z=3)
    rect(ax, x, y + 40, tw, 4, face=EMERALD_600, z=4)
    text(ax, x + tw / 2, y + 21, active, size=14, color=EMERALD_800, bold=True, ha="center")
    x += tw
    for name in inactive:
        tw2 = 200
        text(ax, x + tw2 / 2, y + 21, name, size=14, color=GRAY_500, ha="center")
        x += tw2


# ======================================================================
# Layout shared by both figures (columns A..G)
# ======================================================================
W = 1500
X0 = 16
RH = 52                       # row-number gutter
COL_W = [390, 170, 84, 193, 193, 193, 193]   # A B C D E F G (D:G merged = 772)
COL_LEFT = [X0 + RH]
for cw in COL_W:
    COL_LEFT.append(COL_LEFT[-1] + cw)
GRID_RIGHT = COL_LEFT[-1]
TOP = 112
HDR_H = 30


def excel_int(v):
    return int(v + 0.5) if v >= 0 else -int(-v + 0.5)


def won(v):
    return f"{excel_int(v):,}원"


def load_sheet():
    wb = openpyxl.load_workbook(XLSX, data_only=False)
    ws = wb["2_환급_간이계산기"]
    return ws


def draw_grid_shell(ax, ws, row_specs, selected_col=1):
    """row_specs: list of (row_no, height). Draws column letters, row numbers and white cell backgrounds."""
    col_letters = list("ABCDEFG")
    rect(ax, X0, TOP, RH, HDR_H, face=GRAY_200, edge=GRAY_300, lw=1)
    for i, letter in enumerate(col_letters):
        rect(ax, COL_LEFT[i], TOP, COL_W[i], HDR_H, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, COL_LEFT[i] + COL_W[i] / 2, TOP + HDR_H / 2, letter, size=13, color=GRAY_600, ha="center")
    row_tops = {}
    y = TOP + HDR_H
    for rn, h in row_specs:
        row_tops[rn] = (y, h)
        rect(ax, X0, y, RH, h, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, X0 + RH / 2, y + h / 2, str(rn), size=12.5, color=GRAY_500, ha="center")
        for i, cw in enumerate(COL_W):
            rect(ax, COL_LEFT[i], y, cw, h, face="#FFFFFF", edge=GRAY_200, lw=0.8)
        y += h
    return row_tops, y


def span_cell(ax, row_tops, rn, c0, c1, face, edge=GRAY_200, lw=0.8, z=3):
    y, h = row_tops[rn]
    x = COL_LEFT[c0]
    w = COL_LEFT[c1 + 1] - x
    rect(ax, x, y, w, h, face=face, edge=edge, lw=lw, z=z)


def highlight_ref(ax, row_tops, rn, ci, letter, color=EMERALD_600):
    y, h = row_tops[rn]
    x, w = COL_LEFT[ci], COL_W[ci]
    rect(ax, x, TOP, w, HDR_H, face=EMERALD_100, edge=GRAY_300, lw=1, z=6)
    text(ax, x + w / 2, TOP + HDR_H / 2, letter, size=13, color=EMERALD_800, bold=True, ha="center", z=7)
    rect(ax, x, TOP + HDR_H - 4, w, 4, face=color, z=7)
    rect(ax, X0, y, RH, h, face=EMERALD_100, edge=GRAY_300, lw=1, z=6)
    text(ax, X0 + RH / 2, y + h / 2, str(rn), size=12.5, color=EMERALD_800, bold=True, ha="center", z=7)
    rect(ax, x + 1, y + 1, w - 2, h - 2, edge=color, lw=2.6, z=8)
    rect(ax, x + w - 10, y + h - 10, 9, 9, face=color, edge="#FFFFFF", lw=1, z=9)


# ======================================================================
# Figure 1 - STEP 1 inputs (rows 1-20), B7 selected
# ======================================================================
def render_inputs(ws):
    specs = [(1, 38), (2, 26), (3, 42), (4, 10), (5, 32), (6, 28)]
    for r in range(7, 21):
        specs.append((r, 36))
    H = TOP + HDR_H + sum(h for _, h in specs) + 96 + 44

    fig, ax = new_canvas(W, H)
    title_bar(ax, W, "yearend-tax-2026-calculator-lite.xlsx")
    formula_bar(ax, X0, "B7", "50000000", W, fsize=14)

    row_tops, bottom = draw_grid_shell(ax, ws, specs)
    colA_right = COL_LEFT[0] + COL_W[0]
    desc_left = COL_LEFT[3] + 14
    desc_max = COL_LEFT[7] - COL_LEFT[3] - 28

    def put_label(rn, value, size=13.5, color=GRAY_900, bold=True, pad=12, max_w=None):
        y, h = row_tops[rn]
        fs = fit_size(value, (max_w or (COL_W[0] - 2 * pad)), size) if max_w is None or True else size
        text(ax, COL_LEFT[0] + pad, y + h / 2, value, size=fs, color=color, bold=bold)

    # row 1: title
    y, h = row_tops[1]
    span_cell(ax, row_tops, 1, 0, 6, EMERALD_50, edge=EMERALD_50)
    text(ax, COL_LEFT[0] + 14, y + h / 2, ws["A1"].value, size=17, color=EMERALD_900, bold=True)

    # row 2: subtitle
    y, h = row_tops[2]
    span_cell(ax, row_tops, 2, 0, 6, EMERALD_50, edge=EMERALD_50)
    sub = ws["A2"].value.replace(" · ", "  ·  ")
    text(ax, COL_LEFT[0] + 14, y + h / 2, sub, size=fit_size(sub, GRID_RIGHT - COL_LEFT[0] - 28, 12), color=GRAY_500)

    # row 3: disclaimer (amber band, 2 lines)
    y, h = row_tops[3]
    span_cell(ax, row_tops, 3, 0, 6, AMBER_50, edge=AMBER_50)
    rect(ax, COL_LEFT[0], y, 4, h, face=AMBER_700, z=4)
    disc1 = ("※ 참고용 예상치입니다. 2026년 귀속 연말정산 기준(국세청 홈택스 간소화 자료·세무 안내 기준, 2026년 12월 확인)을 바탕으로 한 참고용 예상치이며, "
             "실제 신고는 국세청 홈택스 간소화 자료·회사(세무) 안내 기준에 따라 결정됩니다.")
    disc2 = "세법은 예고 없이 바뀔 수 있으며 이 파일은 세무 자문이 아닙니다. 최종 결과는 국세청 홈택스 「편리한 연말정산」에서 확인하세요."
    text(ax, COL_LEFT[0] + 16, y + 12, disc1, size=9.5, color=AMBER_700)
    text(ax, COL_LEFT[0] + 16, y + 29, disc2, size=9.5, color=AMBER_700)

    # row 5: STEP banner
    y, h = row_tops[5]
    span_cell(ax, row_tops, 5, 0, 6, EMERALD_800, edge=EMERALD_800)
    text(ax, COL_LEFT[0] + 14, y + h / 2, ws["A5"].value, size=13.5, color="#FFFFFF", bold=True)

    # row 6: header
    y, h = row_tops[6]
    headers = ["항목", "입력값", "단위", "입력 안내"]
    for ci, label in enumerate(headers):
        if ci == 3:
            span_cell(ax, row_tops, 6, 3, 6, TEAL_700, edge=GRAY_200)
            text(ax, COL_LEFT[3] + COL_W[3] / 2 + (COL_W[4] + COL_W[5] + COL_W[6]) / 2, y + h / 2, label,
                 size=12.5, color="#FFFFFF", bold=True, ha="center")
        else:
            span_cell(ax, row_tops, 6, ci, ci, TEAL_700, edge=GRAY_200)
            text(ax, COL_LEFT[ci] + COL_W[ci] / 2, y + h / 2, label, size=12.5, color="#FFFFFF", bold=True, ha="center")

    # rows 7..20 inputs
    for r in range(7, 21):
        y, h = row_tops[r]
        label = ws[f"A{r}"].value
        val = ws[f"B{r}"].value
        unit = ws[f"C{r}"].value
        desc = ws[f"D{r}"].value
        # A label
        fs = fit_size(label, COL_W[0] - 24, 13)
        text(ax, COL_LEFT[0] + 12, y + h / 2, label, size=fs, color=GRAY_900, bold=True)
        # B input (blue)
        rect(ax, COL_LEFT[1] + 1, y + 1, COL_W[1] - 2, h - 2, face=BLUE_FILL, edge=BLUE_LINE, lw=1.2, z=4)
        if isinstance(val, (int, float)):
            sval = f"{val:,}"
            text(ax, COL_LEFT[1] + COL_W[1] - 12, y + h / 2, sval, size=13, color=BLUE_TEXT, bold=True, ha="right", z=6)
        else:
            text(ax, COL_LEFT[1] + COL_W[1] / 2, y + h / 2, str(val), size=13, color=BLUE_TEXT, bold=True, ha="center", z=6)
        # C unit
        fs_unit = fit_size(str(unit), COL_W[2] - 10, 11.5)
        text(ax, COL_LEFT[2] + COL_W[2] / 2, y + h / 2, str(unit), size=fs_unit, color=GRAY_500, ha="center")
        # D:G description
        span_cell(ax, row_tops, r, 3, 6, "#FFFFFF", edge=GRAY_200)
        fs_d = fit_size(desc, desc_max, 11.5)
        text(ax, desc_left, y + h / 2, desc, size=fs_d, color=GRAY_600)

    # selected cell B7 overlay
    highlight_ref(ax, row_tops, 7, 1, "B")

    # legend strip
    ly = bottom + 22
    rect(ax, COL_LEFT[0], ly, 20, 20, face=BLUE_FILL, edge=BLUE_LINE, lw=1.8, radius=3, z=4)
    text(ax, COL_LEFT[0] + 30, ly + 10, "파란 칸 = 내가 입력하는 곳 (총급여·기납부 소득세·카드·연금·월세 등 26칸)",
         size=13.5, color=GRAY_900)
    rect(ax, COL_LEFT[0] + 610, ly, 20, 20, face=CALC_FILL, edge=GRAY_300, lw=1.4, radius=3, z=4)
    text(ax, COL_LEFT[0] + 640, ly + 10, "회색·연두색 칸 = 수식이 자동으로 채우는 곳 (그대로 두세요)",
         size=13.5, color=GRAY_700)
    text(ax, COL_LEFT[0], ly + 38,
         "아래 예시 숫자는 모두 가상의 직장인(총급여 5,000만원, 1인 가구, 월세·연금저축 납입) 데이터입니다. 본인 숫자로 바꿔 쓰세요.",
         size=12.5, color=GRAY_500)

    sheet_tabs(ax, W, H - 44, "2_환급_간이계산기", ("1_사용방법",))
    out = IMG_DIR / "yearend-tax-2026-calculator-inputs.png"
    fig.savefig(out, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    print("wrote", out, f"{W}x{H}")


# ======================================================================
# Figure 2 - STEP 3 & STEP 4 results (rows 54-81), B80 selected
# ======================================================================
def render_result(ws):
    m = py_model(EXAMPLE)
    specs = []
    specs.append((54, 30))
    specs.append((55, 28))
    for r in range(56, 73):
        specs.append((r, 30))
    specs.append((74, 30))
    specs.append((75, 28))
    for r in range(76, 80):
        specs.append((r, 30))
    specs.append((80, 42))
    specs.append((81, 30))
    H = TOP + HDR_H + sum(h for _, h in specs) + 96 + 44

    value_map = {
        56: won(m["computed_tax"]), 57: won(m["earned_credit"]), 58: won(m["child_credit"]),
        59: won(m["marriage"]), 60: won(m["elig"]), 61: won(m["pension_credit"]),
        62: won(m["rent_credit"]), 63: won(m["ins_credit"]), 64: won(m["medical_credit"]),
        65: won(m["edu_credit"]), 66: won(m["donation_credit"]), 67: won(m["hometown_credit"]),
        68: won(m["standard_credit"]), 69: won(m["total_credits"]), 70: won(m["determined"]),
        71: won(m["local"]), 72: won(m["total_tax"]), 76: won(m["paid"]), 77: won(m["paid_local"]),
        78: won(m["total_paid"]), 79: won(m["diff"]), 81: f"{m['eff_rate'] * 100:.1f}%",
    }
    result_rows = {70, 72}
    total_rows = {69}
    calc_rows = set(range(56, 80)) - result_rows - total_rows - {80}

    fig, ax = new_canvas(W, H)
    title_bar(ax, W, "yearend-tax-2026-calculator-lite.xlsx")
    formula = ws["B80"].value
    formula_bar(ax, X0, "B80", formula, W, fsize=12)

    row_tops, bottom = draw_grid_shell(ax, ws, specs)
    desc_left = COL_LEFT[3] + 14
    desc_max = COL_LEFT[7] - COL_LEFT[3] - 28

    # banners and headers
    for rn in (54, 74):
        y, h = row_tops[rn]
        span_cell(ax, row_tops, rn, 0, 6, EMERALD_800, edge=EMERALD_800)
        text(ax, COL_LEFT[0] + 14, y + h / 2, ws[f"A{rn}"].value, size=13.5, color="#FFFFFF", bold=True)
    for rn in (55, 75):
        y, h = row_tops[rn]
        for ci, label in enumerate(["항목", "금액", "구분"]):
            span_cell(ax, row_tops, rn, ci, ci, TEAL_700, edge=GRAY_200)
            text(ax, COL_LEFT[ci] + COL_W[ci] / 2, y + h / 2, label, size=12.5, color="#FFFFFF", bold=True, ha="center")
        span_cell(ax, row_tops, rn, 3, 6, TEAL_700, edge=GRAY_200)
        text(ax, COL_LEFT[3] + COL_W[3] / 2 + (COL_W[4] + COL_W[5] + COL_W[6]) / 2, y + h / 2, "계산 방법",
             size=12.5, color="#FFFFFF", bold=True, ha="center")

    for rn in range(56, 82):
        if rn in (73, 74, 75):
            continue
        y, h = row_tops[rn]
        label = ws[f"A{rn}"].value
        desc = ws[f"D{rn}"].value if rn != 80 else "총 기납부세액 − 총 납부세액 (양수 = 환급, 음수 = 추가 납부)"
        if rn == 80:
            # result row: B80:G80 is one merged cell in the workbook
            rect(ax, COL_LEFT[0], y, COL_W[0], h, face=EMERALD_700, edge=GRAY_200, z=3)
            text(ax, COL_LEFT[0] + 12, y + h / 2, label, size=13, color="#FFFFFF", bold=True)
            span_cell(ax, row_tops, 80, 1, 6, EMERALD_100, edge=EMERALD_600, lw=2.6, z=6)
            text(ax, COL_LEFT[1] + 18, y + h / 2, m["result_line"], size=19,
                 color=EMERALD_900, bold=True, z=9)
            continue

        is_result = rn in result_rows
        is_total = rn in total_rows
        if is_result:
            rect(ax, COL_LEFT[0], y, COL_W[0], h, face=EMERALD_50, edge=GRAY_200, z=3)
        if is_total:
            rect(ax, COL_LEFT[0], y, COL_W[0], h, face=EMERALD_50, edge=GRAY_200, z=3)
        fs_l = fit_size(label, COL_W[0] - 24, 12.5)
        text(ax, COL_LEFT[0] + 12, y + h / 2, label, size=fs_l, color=GRAY_900, bold=True)
        # B value
        bfill = EMERALD_100 if rn == 70 else (EMERALD_50 if is_total else CALC_FILL)
        rect(ax, COL_LEFT[1] + 1, y + 1, COL_W[1] - 2, h - 2, face=bfill, edge=GRAY_200, lw=0.8, z=4)
        val_s = value_map[rn]
        is_zero = val_s in ("0원",)
        text(ax, COL_LEFT[1] + COL_W[1] - 12, y + h / 2, val_s, size=12.5,
             color=(EMERALD_900 if rn == 70 else (GRAY_400 if is_zero else GRAY_800)),
             bold=not is_zero, ha="right", z=6)
        # C unit
        unit = ws[f"C{rn}"].value
        text(ax, COL_LEFT[2] + COL_W[2] / 2, y + h / 2, str(unit), size=10.5, color=GRAY_500, ha="center")
        # D:G description
        span_cell(ax, row_tops, rn, 3, 6, "#FFFFFF", edge=GRAY_200)
        fs_d = fit_size(desc, desc_max, 11)
        text(ax, desc_left, y + h / 2, desc, size=fs_d, color=GRAY_600)

    # highlight the merged result cell B80:G80 (column letter B + row number 80)
    y80, h80 = row_tops[80]
    rect(ax, COL_LEFT[1], TOP, COL_W[1], HDR_H, face=EMERALD_100, edge=GRAY_300, lw=1, z=6)
    text(ax, COL_LEFT[1] + COL_W[1] / 2, TOP + HDR_H / 2, "B", size=13, color=EMERALD_800, bold=True, ha="center", z=7)
    rect(ax, COL_LEFT[1], TOP + HDR_H - 4, COL_W[1], 4, face=EMERALD_600, z=7)
    rect(ax, X0, y80, RH, h80, face=EMERALD_100, edge=GRAY_300, lw=1, z=6)
    text(ax, X0 + RH / 2, y80 + h80 / 2, "80", size=12.5, color=EMERALD_800, bold=True, ha="center", z=7)
    rect(ax, COL_LEFT[1] + 2, y80 + 2, GRID_RIGHT - COL_LEFT[1] - 4, h80 - 4, edge=EMERALD_600, lw=2.6, z=8)
    rect(ax, GRID_RIGHT - 11, y80 + h80 - 11, 9, 9, face=EMERALD_600, edge="#FFFFFF", lw=1, z=9)

    # legend strip
    ly = bottom + 22
    rect(ax, COL_LEFT[0], ly, 20, 20, face=EMERALD_100, edge=EMERALD_600, lw=1.6, radius=3, z=4)
    text(ax, COL_LEFT[0] + 30, ly + 10,
         f"결정세액 {won(m['determined'])} + 지방소득세 {won(m['local'])} = 총 납부세액 {won(m['total_tax'])} → 기납부 {won(m['total_paid'])}과 비교해 예상 환급 {won(m['diff'])}",
         size=12.5, color=EMERALD_900)
    text(ax, COL_LEFT[0], ly + 38,
         "STEP 3의 세액공제 11개 항목은 모두 수식으로 자동 계산됩니다 — 예: 연금계좌 세액공제 =B60*IF(B7<=55000000,0.15,0.12), 월세 세액공제 =IF(AND(B20=\"예\",B7<=80000000),MIN(B21,10000000)*IF(B7<=55000000,0.17,0.15),0)",
         size=11, color=GRAY_500)

    sheet_tabs(ax, W, H - 44, "2_환급_간이계산기", ("1_사용방법",))
    out = IMG_DIR / "yearend-tax-2026-calculator-result.png"
    fig.savefig(out, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    print("wrote", out, f"{W}x{H}")


def main():
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    ws = load_sheet()
    render_inputs(ws)
    render_result(ws)


if __name__ == "__main__":
    main()

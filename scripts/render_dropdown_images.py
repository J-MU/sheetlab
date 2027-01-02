#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render the three guide #5 figures (Excel-style sheet captures) with matplotlib.

    assets/images/dropdown-basic-lookup.png    2_기본_드롭다운_연동  (dropdown → XLOOKUP code/account/vat)
    assets/images/dropdown-dependent.png       3_종속_드롭다운       (대분류 → INDIRECT 소분류 + 확인 열)
    assets/images/dropdown-input-form.png      4_입력폼_실전         (8 validation rules + 검증 열)

Every value, colour and rule shown is read from assets/downloads/dropdown-dependent-practice.xlsx;
formula-column values come from the same independent Python models and the same CF simulator that
scripts/verify_dropdown_dependent.py uses, so the pictures always match the shipped workbook.

Run from the repository root:  python3 scripts/render_dropdown_images.py
"""
import sys
from datetime import date, datetime, timedelta
import os
from pathlib import Path

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.font_manager import FontProperties
from matplotlib.patches import FancyBboxPatch, Rectangle
import matplotlib.patheffects as pe
import openpyxl
from openpyxl.utils.cell import range_boundaries

from verify_dropdown_dependent import (
    XLSX, SH1, SH2, SH3, SH4, SH5, sheet2_model, sheet3_model, sheet4_model, simulate_cf,
)
import i18n_dropdown

ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT / "assets" / "images"
DPI = 100
SCALE = 2

FONT_KR = "/usr/share/fonts/pickle-hwp/NotoSansCJKkr-Regular.ttf"
FONT_KR_MONO = "/usr/share/fonts/pickle-hwp/NotoSansMonoCJKkr-Regular.ttf"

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
TEAL_700 = "#0F766E"
PANEL_BG = "#F8FAFC"

W = 1500
X0 = 16
RH = 54
TOP = 112
HDR_H = 30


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


def rect(ax, x, y, w, h, face=None, edge=None, lw=1.0, z=2, radius=0, alpha=1.0):
    if radius:
        p = FancyBboxPatch((x, y), w, h, boxstyle=f"round,pad=0,rounding_size={radius}",
                           facecolor=face if face else "none", alpha=alpha,
                           edgecolor=edge if edge else "none", linewidth=lw, zorder=z)
    else:
        p = Rectangle((x, y), w, h, facecolor=face if face else "none", alpha=alpha,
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


def title_bar(ax, filename, right_text):
    rect(ax, 0, 0, W, 52, face=EMERALD_800, z=1)
    rect(ax, 22, 13, 26, 26, face=EMERALD_600, radius=6, z=2)
    text(ax, 35, 26.5, "S", size=16, color="#FFFFFF", bold=True, ha="center")
    text(ax, 60, 26.5, "SheetLab", size=16, color="#FFFFFF", bold=True)
    text(ax, 152, 26.5, "·", size=16, color=EMERALD_300)
    text(ax, 170, 26.5, filename, size=14.5, color=EMERALD_200)
    text(ax, W - 24, 26.5, right_text, size=13, color=EMERALD_300, ha="right")


def formula_bar(ax, name_ref, formula, fsize=13.5):
    rect(ax, 0, 52, W, 52, face="#FFFFFF", z=1)
    rect(ax, 0, 103, W, 1.2, face=GRAY_300, z=2)
    rect(ax, X0, 63, 88, 30, face="#FFFFFF", edge="#94A3B8", lw=1.1, radius=3, z=3)
    text(ax, X0 + 44, 78, name_ref, size=14, color=GRAY_900, ha="center")
    rect(ax, X0 + 100, 64, 1.2, 28, face=GRAY_300, z=3)
    text(ax, X0 + 116, 79, "fx", size=15, color=GRAY_500, bold=True, italic=True)
    fs = fit_size(formula, W - (X0 + 152) - 24, fsize, mono=True)
    text(ax, X0 + 148, 79, formula, size=fs, color=GRAY_900, family="mono")


def sheet_tabs(ax, y, active, inactive):
    rect(ax, 0, y, W, 44, face=GRAY_100, z=1)
    rect(ax, 0, y, W, 1.2, face=GRAY_300, z=2)
    x = 24
    tw = 172
    rect(ax, x, y + 1, tw, 43, face="#FFFFFF", edge=GRAY_300, lw=1, z=3)
    rect(ax, x, y + 40, tw, 4, face=EMERALD_600, z=4)
    text(ax, x + tw / 2, y + 21, active, size=13.5, color=EMERALD_800, bold=True, ha="center")
    x += tw
    for name in inactive:
        tw2 = 200
        text(ax, x + tw2 / 2, y + 21, name, size=13, color=GRAY_500, ha="center")
        x += tw2


# ----------------------------------------------------------------------
# workbook helpers
# ----------------------------------------------------------------------
def hex6(color):
    if color is None:
        return None
    s = str(color)
    if s in ("none", ""):
        return None
    return s[-6:].upper()


def cell_fill_hex(c):
    f = c.fill
    if f is None or f.fill_type in (None, "none"):
        return None
    h = hex6(f.fgColor.rgb) if f.fgColor is not None else None
    if h in (None, "FFFFFF", "000000"):
        return None
    return "#" + h


def cell_font_hex(c):
    col = c.font.color
    if col is None:
        return GRAY_800
    h = hex6(col.rgb) if col.type == "rgb" else None
    if not h or h == "000000":
        return GRAY_800
    return "#" + h


def cf_style_maps(ws):
    styles = {}
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            if rule.type == "expression":
                fill = hex6(rule.dxf.fill.bgColor.rgb) if rule.dxf and rule.dxf.fill and rule.dxf.fill.bgColor else None
                font = None
                bold = False
                if rule.dxf and rule.dxf.font:
                    if rule.dxf.font.color is not None:
                        font = hex6(rule.dxf.font.color.rgb)
                    bold = bool(rule.dxf.font.b)
                styles[rule.priority] = dict(fill="#" + fill if fill else None,
                                             font="#" + font if font else None, bold=bold,
                                             ranges=str(cf.sqref))
    return styles


def fmt_value(v, number_format):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        nf = number_format or ""
        if "%" in nf:
            dec = 1 if ".0" in nf else 0
            return f"{v * 100:.{dec}f}%"
        if "#,##0" in nf:
            if "원" in nf:
                return f"{int(round(v)):,}원"
            if "円" in nf:
                return f"{int(round(v)):,}円"
            if "$" in nf:
                return f"${int(round(v)):,}"
            return f"{int(round(v)):,}"
        if float(v).is_integer():
            return f"{int(v):,}" if abs(v) >= 10000 else str(int(v))
        return f"{v:,.2f}"
    return str(v)


def serial_to_date(n):
    return date(1899, 12, 30) + timedelta(days=int(float(n)))


DV_LABELS = {
    "ko": dict(list="목록 (드롭다운)", custom="사용자 지정", date="날짜", date_between="날짜 · 사이",
               whole="정수", whole_between="정수 · 사이", decimal="10진수", decimal_gt="10진수 · >"),
    "en": dict(list="List (drop-down)", custom="Custom", date="Date", date_between="Date · between",
               whole="Whole number", whole_between="Whole · between", decimal="Decimal",
               decimal_gt="Decimal · greater than"),
    "ja": dict(list="リスト(ドロップダウン)", custom="ユーザー設定", date="日付", date_between="日付・期間",
               whole="整数", whole_between="整数・期間", decimal="小数", decimal_gt="小数・次の値より大きい"),
}
_DV_LANG = [os.environ.get("RENDER_LANG", "ko")]


def dv_type_label(dv):
    L = DV_LABELS[_DV_LANG[0]]
    t = dv.type
    if t == "list":
        return L["list"]
    if t == "custom":
        return L["custom"]
    if t == "date":
        return L["date_between"] if dv.operator == "between" else L["date"]
    if t == "whole":
        return L["whole_between"] if dv.operator == "between" else L["whole"]
    if t == "decimal":
        return L["decimal_gt"] if dv.operator == "greaterThan" else L["decimal"]
    return t


def dv_source_text(dv, wb):
    t = dv.type
    if t == "list":
        f1 = dv.formula1 or ""
        if f1 in wb.defined_names:
            return f"={f1} → {wb.defined_names[f1].attr_text}"
        return f"={f1}"
    if t == "custom":
        return f"={dv.formula1}"
    if t == "date":
        return f"{serial_to_date(dv.formula1)} ~ {serial_to_date(dv.formula2)}"
    if t == "whole":
        return f"{dv.formula1} ~ {dv.formula2}"
    if t == "decimal":
        op = {">": "greaterThan"}.get(">")
        return f"> {dv.formula1}"
    return ""


def fmt_text(v, number_format):
    return fmt_value(v, number_format)


# ----------------------------------------------------------------------
# generic sheet renderer
# ----------------------------------------------------------------------
PANEL_LABELS = {
    "ko": dict(dv_menu="데이터 > 데이터 유효성 검사", names_menu="수식 > 이름 관리자",
               dv_head=("적용 범위", "유형 · 조건", "원본 목록 / 수식", "오류 제목 (스타일 중지)")),
    "en": dict(dv_menu="Data > Data Validation", names_menu="Formulas > Name Manager",
               dv_head=("Applies to", "Type · condition", "Source list / formula", "Error title (Stop style)")),
    "ja": dict(dv_menu="データ > データの入力規則", names_menu="数式 > 名前の管理",
               dv_head=("適用範囲", "種類・条件", "元の値 / 数式", "エラータイトル(停止スタイル)")),
}


def render_sheet(wb, sheet, cfg, out_path):
    ws = wb[sheet]
    P = PANEL_LABELS[cfg.get("lang", "ko")]
    col_w = cfg["col_w"]
    rows = cfg["rows"]
    values = cfg.get("values", {})
    overrides = cfg.get("overrides", {})
    styles = cf_style_maps(ws)

    def getter(r, c):
        if (r, c) in overrides:
            return overrides[(r, c)]
        return ws.cell(r, c).value

    applied = simulate_cf(ws, getter)

    # merged map
    anchor, span = {}, {}
    for mr in ws.merged_cells.ranges:
        r1, c1, r2, c2 = mr.min_row, mr.min_col, mr.max_row, mr.max_col
        span[(r1, c1)] = (c2 - c1 + 1, r2 - r1 + 1)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if (r, c) != (r1, c1):
                    anchor[(r, c)] = (r1, c1)

    ncols = len(col_w)
    COL_LEFT = [X0 + RH]
    for cw in col_w:
        COL_LEFT.append(COL_LEFT[-1] + cw)
    GRID_RIGHT = COL_LEFT[-1]

    grid_top = TOP + HDR_H
    row_tops = {}
    y = grid_top
    for rn, h in rows:
        row_tops[rn] = (y, h)
        y += h
    grid_bottom = y

    dv_list = list(ws.data_validations.dataValidation)
    names_to_show = cfg["names"]

    # ----- heights of the panels
    dv_h = 44 + 28 + 30 * len(dv_list) + 12
    name_rows = (len(names_to_show) + 1) // 2
    names_h = 40 + 26 * name_rows + 14
    legend_h = 78

    y_legend = grid_bottom + 16
    y_dv = y_legend + legend_h + 12
    y_names = y_dv + dv_h + 12
    y_tabs = y_names + names_h + 14
    H = y_tabs + 44

    fig, ax = new_canvas(W, H)
    title_bar(ax, cfg.get("filename", "dropdown-dependent-practice.xlsx"), cfg["right_text"])

    sel_ref = cfg["selected"]
    sel_r = int("".join(ch for ch in sel_ref if ch.isdigit()))
    sel_c = ord(sel_ref[0]) - 64
    raw_sel = ws[sel_ref].value
    if isinstance(raw_sel, str) and raw_sel.startswith("="):
        sel_show = raw_sel
    else:
        sel_show = fmt_value(values.get(sel_ref, raw_sel), ws[sel_ref].number_format)
    formula_bar(ax, sel_ref, sel_show)

    # column letters
    letters = [chr(65 + i) for i in range(ncols)]
    rect(ax, X0, TOP, RH, HDR_H, face=GRAY_200, edge=GRAY_300, lw=1)
    for i, letter in enumerate(letters):
        rect(ax, COL_LEFT[i], TOP, col_w[i], HDR_H, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, COL_LEFT[i] + col_w[i] / 2, TOP + HDR_H / 2, letter, size=13, color=GRAY_600, ha="center")

    # row numbers
    for rn, h in rows:
        ry = row_tops[rn][0]
        rect(ax, X0, ry, RH, h, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, X0 + RH / 2, ry + h / 2, str(rn), size=12.5, color=GRAY_500, ha="center")

    # cell backgrounds + CF fills
    for rn, h in rows:
        ry = row_tops[rn][0]
        for ci in range(1, ncols + 1):
            cx0 = COL_LEFT[ci - 1]
            cw = col_w[ci - 1]
            c = ws.cell(rn, ci)
            src = ws.cell(*anchor[(rn, ci)]) if (rn, ci) in anchor else c
            base = cell_fill_hex(src)
            if base:
                rect(ax, cx0, ry, cw, h, face=base, z=2)
            prio = applied.get((rn, ci))
            if prio is not None:
                st = styles[prio]
                if st.get("fill"):
                    rect(ax, cx0, ry, cw, h, face=st["fill"], z=3)

    # text layer
    for rn, h in rows:
        ry = row_tops[rn][0]
        for ci in range(1, ncols + 1):
            if (rn, ci) in anchor:
                continue
            c = ws.cell(rn, ci)
            ncs, nrs = span.get((rn, ci), (1, 1))
            x0 = COL_LEFT[ci - 1]
            w_span = sum(col_w[ci - 1: ci - 1 + ncs])
            ref = f"{letters[ci - 1]}{rn}"
            v = values.get(ref, c.value)
            if v is None:
                continue
            s = fmt_value(v, c.number_format)
            if s == "" or s == "None":
                continue
            bold = bool(c.font.b)
            color = cell_font_hex(c)
            prio = applied.get((rn, ci))
            if prio is not None:
                st = styles[prio]
                if st.get("font"):
                    color = st["font"]
                if st.get("bold"):
                    bold = True
            size = float(c.font.sz or 10) * 1.30
            size = max(9.5, min(17, size))
            ha = c.alignment.horizontal or ("right" if isinstance(v, (int, float)) and not isinstance(v, bool) else "left")
            if ha == "center":
                fs = fit_size(s, w_span - 10, size)
                text(ax, x0 + w_span / 2, ry + h / 2, s, size=fs, color=color, bold=bold, ha="center")
            elif ha == "right":
                fs = fit_size(s, w_span - 14, size)
                text(ax, x0 + w_span - 9, ry + h / 2, s, size=fs, color=color, bold=bold, ha="right")
            else:
                fs = fit_size(s, w_span - 16, size)
                text(ax, x0 + 9, ry + h / 2, s, size=fs, color=color, bold=bold, ha="left")

    # grid lines
    for rn, h in rows:
        ry = row_tops[rn][0]
        rect(ax, X0, ry, GRID_RIGHT - X0, h, face=None, edge=GRAY_200, lw=0.8, z=6)
    for ci in range(1, ncols + 1):
        rect(ax, COL_LEFT[ci - 1], grid_top, col_w[ci - 1], grid_bottom - grid_top, face=None, edge=GRAY_200,
             lw=0.8, z=6)
    rect(ax, X0, grid_top, GRID_RIGHT - X0, grid_bottom - grid_top, face=None, edge=GRAY_300, lw=1.1, z=7)

    # selected cell highlight
    ry_sel, h_sel = row_tops[sel_r]
    x_sel = COL_LEFT[sel_c - 1]
    w_sel = col_w[sel_c - 1]
    if (sel_r, sel_c) in anchor:
        tr, tc = anchor[(sel_r, sel_c)]
        ncs, nrs = span[(tr, tc)]
        x_sel = COL_LEFT[tc - 1]
        w_sel = sum(col_w[tc - 1: tc - 1 + ncs])
        ry_sel = row_tops[tr][0]
        h_sel = sum(row_tops[tr + k][1] for k in range(nrs) if (tr + k) in row_tops)
    rect(ax, COL_LEFT[sel_c - 1], TOP, col_w[sel_c - 1], HDR_H, face=EMERALD_100, edge=GRAY_300, lw=1, z=8)
    text(ax, COL_LEFT[sel_c - 1] + col_w[sel_c - 1] / 2, TOP + HDR_H / 2, letters[sel_c - 1],
         size=13, color=EMERALD_800, bold=True, ha="center", z=9)
    rect(ax, COL_LEFT[sel_c - 1], TOP + HDR_H - 4, col_w[sel_c - 1], 4, face=EMERALD_600, z=9)
    rect(ax, X0, ry_sel, RH, h_sel, face=EMERALD_100, edge=GRAY_300, lw=1, z=8)
    text(ax, X0 + RH / 2, ry_sel + h_sel / 2, str(sel_r), size=12.5, color=EMERALD_800, bold=True, ha="center", z=9)
    rect(ax, x_sel + 1, ry_sel + 1, w_sel - 2, h_sel - 2, edge=EMERALD_600, lw=2.6, z=10)
    rect(ax, x_sel + w_sel - 10, ry_sel + h_sel - 10, 9, 9, face=EMERALD_600, edge="#FFFFFF", lw=1, z=11)

    # ----- legend strip
    lx = COL_LEFT[0]
    ly = y_legend
    for chip in cfg["legend"]["chips"]:
        rect(ax, lx, ly, 20, 20, face=chip["fill"], edge=chip.get("edge", GRAY_300), lw=1.4, radius=4, z=4)
        text(ax, lx + 28, ly + 10, chip["label"], size=12.5, color=GRAY_800)
        lx += 28 + text_w(chip["label"], 12.5) + 24
    text(ax, COL_LEFT[0], ly + 36, cfg["legend"]["line1"], size=11.5, color=GRAY_600)
    if cfg["legend"].get("line2"):
        text(ax, COL_LEFT[0], ly + 56, cfg["legend"]["line2"], size=10.5, color=GRAY_500)

    # ----- data-validation panel
    px, pw = 16, W - 32
    rect(ax, px, y_dv, pw, dv_h, face=PANEL_BG, edge=GRAY_300, lw=1.2, radius=10, z=2)
    text(ax, px + 16, y_dv + 24, cfg["dv_title"], size=13.5, color=EMERALD_800, bold=True)
    text(ax, px + pw - 16, y_dv + 24, P["dv_menu"], size=11, color=GRAY_500, ha="right")
    hy = y_dv + 44
    rect(ax, px + 10, hy, pw - 20, 28, face=EMERALD_50, edge=GRAY_200, lw=0.8, z=3)
    cols = [px + 18, px + 124, px + 330, px + 940]
    for x, label in zip(cols, list(P["dv_head"])):
        text(ax, x, hy + 14, label, size=10.5, color=EMERALD_900, bold=True, z=5)
    ry0 = hy + 28
    for i, dv in enumerate(dv_list):
        yy = ry0 + i * 30
        if i % 2 == 1:
            rect(ax, px + 10, yy, pw - 20, 30, face="#FFFFFF", edge=GRAY_200, lw=0.6, z=3)
        text(ax, cols[0], yy + 15, str(dv.sqref), size=11.5, color=GRAY_900, family="mono", bold=True, z=5)
        text(ax, cols[1], yy + 15, dv_type_label(dv), size=11, color=GRAY_700, z=5)
        src = dv_source_text(dv, wb)
        fs = fit_size(src, cols[3] - cols[2] - 16, 11.5, mono=True)
        text(ax, cols[2], yy + 15, src, size=fs, color=GRAY_900, family="mono", z=5)
        et = dv.errorTitle or ""
        text(ax, cols[3], yy + 15, et, size=11, color=GRAY_700, z=5)

    # ----- defined-names panel
    rect(ax, px, y_names, pw, names_h, face=PANEL_BG, edge=GRAY_300, lw=1.2, radius=10, z=2)
    text(ax, px + 16, y_names + 24, cfg["names_title"], size=13.5, color=EMERALD_800, bold=True)
    text(ax, px + pw - 16, y_names + 24, P["names_menu"], size=11, color=GRAY_500, ha="right")
    colx = [px + 18, px + 734]
    for i, name in enumerate(names_to_show):
        cx = colx[i % 2]
        cy = y_names + 52 + (i // 2) * 26
        attr = wb.defined_names[name].attr_text if name in wb.defined_names else "?"
        text(ax, cx, cy, name, size=12, color=EMERALD_800, bold=True, family="mono", z=5)
        nw = text_w(name, 12, mono=True) + 14
        text(ax, cx + nw, cy, "→", size=11, color=GRAY_500, z=5)
        text(ax, cx + nw + 18, cy, attr, size=11, color=GRAY_700, family="mono", z=5)

    # ----- tabs
    sheet_tabs(ax, y_tabs, sheet, cfg["inactive_tabs"])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    return W, H


def overrides_from(values, ws, refs):
    """(row, col) -> value overrides for CF simulation from a ref->value dict."""
    out = {}
    for ref in refs:
        if ref in values:
            out[(ws[ref].row, ws[ref].column)] = values[ref]
    return out


TEXT = {
    "ko": dict(
        right="엑셀 드롭다운 목록·연동 실전 3종 · 무료 예제",
        dv2="데이터 유효성 검사 규칙 — 2_기본_드롭다운_연동  ·  1개  ·  C6:C17 목록 =지출항목",
        dv3="데이터 유효성 검사 규칙 — 3_종속_드롭다운  ·  2개  ·  D6:D17 목록 =INDIRECT($C6)",
        dv4="데이터 유효성 검사 규칙 — 4_입력폼_실전  ·  8개  ·  A6:H17 (중복·날짜·종속 목록·글자수·정수·금액·상태)",
        names2_title="이름 정의 — 드롭다운 목록과 XLOOKUP이 가리키는 범위 (5_기준데이터 표 A)",
        names3_title="이름 정의 — 26행 머리글(대분류)이 이름이 되고, 각 열의 27~30행이 소분류 목록",
        names4_title="이름 정의 — 드롭다운 3개(대분류·소분류·상태)가 가리키는 범위",
        chips2=["파란 칸 = 입력 (C열 항목 드롭다운 · H열 공급가액)", "회색 칸 = 수식 (D:G XLOOKUP · I:J 부가세·합계)"],
        line2a='D6 셀이 선택되어 수식 입력줄에 =IF($C6="","",XLOOKUP($C6,지출항목,지출코드,"",0)) 가 보입니다. C열에서 항목을 고르면 코드·계정과목·증빙·부가세율이 한 번에 채워집니다.',
        line2b="예시 10건 합계: 공급가액 539,000원 + 부가세 17,850원 = 556,850원 · 16~17행은 비어 있어도 수식이 미리 들어 있어 항목을 고르면 바로 계산됩니다.",
        chips3=["C열 대분류 드롭다운 (=대분류목록) → D열 소분류 드롭다운 (=INDIRECT($C6))",
                "확인 = 일치", "확인 = 대분류와 불일치 (대분류를 바꿔 이전 소분류가 남았을 때)"],
        line3a='I6 셀이 선택되어 수식 입력줄에 확인 수식이 보입니다: =IF(OR($C6="",$D6=""),"",IFERROR(IF(COUNTIF(INDIRECT($C6),$D6)=0,"대분류와 불일치","일치"),"대분류 확인"))',
        line3b="예시 10건 모두 대분류와 소분류가 일치해 I열이 초록색 '일치' · 합계 금액 364,200원 · C6을 '전산장비'로 바꾸면 D6(필기구)이 목록에 없어 I6이 빨간 '대분류와 불일치'로 바뀝니다.",
        chips4=["파란 칸 A:H = 입력 칸 (모두 데이터 유효성 검사가 걸려 있음)", "검증 = 정상",
                "검증 = 신청번호 중복 / 필수 입력 누락 / 대분류·소분류 불일치"],
        line4a='I6 셀이 선택되어 검증 수식이 보입니다. A열 신청번호는 COUNTIF($A$6:$A$17,A6)=1로 중복을 막고, E열은 AND(E6<>"",LEN(TRIM(E6))>=2)로 빈 칸·한 글자를 막습니다.',
        line4b2='요약: "신청 10건 · 검증 정상 10건 · 확인 필요 0건" · 예상금액 합계 364,200원 · 접수·검토 중 5건 · 16~17행은 빈 입력 줄입니다.',
        suffix="",
    ),
    "en": dict(
        right="Drop-down lists and linked values in practice · free practice workbook",
        dv2="Data Validation Rules — 2_Basic_Dropdown  ·  1 rule  ·  C6:C17 list =ExpenseItem",
        dv3="Data Validation Rules — 3_Dependent_Dropdown  ·  2 rules  ·  D6:D17 list =INDIRECT($C6)",
        dv4="Data Validation Rules — 4_Input_Form  ·  8 rules  ·  A6:H17",
        names2_title="Defined names — what the drop-down list and XLOOKUP point at (5_Reference_Data, table A)",
        names3_title="Defined names — the row 26 headers are the names, rows 27–30 of each column are the subcategory lists",
        names4_title="Defined names — the ranges behind the three drop-downs (category, subcategory, status)",
        chips2=["Blue cells = input (C: item drop-down · H: net amount)",
                "Grey cells = formulas (D:G XLOOKUP · I:J VAT and total)"],
        line2a='D6 is selected, so the formula bar shows =IF($C6="","",XLOOKUP($C6,ExpenseItem,ExpenseCode,"",0)). Pick an item in column C and the code, account, evidence and VAT rate fill in at once.',
        line2b="Ten rows in total: net 5,390 + VAT 179 = 5,569 · rows 16–17 are empty but already carry the formulas, so picking an item calculates at once.",
        chips3=["Column C category drop-down (=CategoryList) → column D subcategory drop-down (=INDIRECT($C6))",
                "Check = Match", "Check = Category mismatch (category changed, old subcategory left behind)"],
        line3a='I6 is selected and shows the check formula: =IF(OR($C6="",$D6=""),"",IFERROR(IF(COUNTIF(INDIRECT($C6),$D6)=0,"Category mismatch","Match"),"Check category"))',
        line3b="All ten rows pair a category with one of its subcategories, so column I is green \'Match\' · total 3,642 · change C6 to IT and D6 (Pens & pencils) is no longer in the list, so I6 turns red \'Category mismatch\'.",
        chips4=["Blue cells A:H are inputs (all guarded by data validation)", "Check = OK",
                "Check = Duplicate request ID / Missing required field / Category mismatch"],
        line4a='I6 is selected and shows the check formula. Column A blocks duplicates with COUNTIF($A$6:$A$17,A6)=1 and column E blocks blanks and one-character items with AND(E6<>"",LEN(TRIM(E6))>=2).',
        line4b2='Summary: "Requests 10 · OK 10 · needs attention 0" · total estimate 3,642 · received + in review 5 · rows 16–17 are blank input rows.',
        suffix="-en",
        filename="dropdown-dependent-practice-en.xlsx",
        names2=["ExpenseItem", "ExpenseCode", "ExpenseAccount", "ExpenseEvidence", "ExpenseRate", "ExpenseTable"],
        names3=["CategoryList", "Stationery", "IT", "Benefits", "Facilities"],
        names4=["CategoryList", "StatusList", "Stationery", "IT", "Benefits", "Facilities"],
    ),
    "ja": dict(
        right="ドロップダウン リストと連動の実践・無料練習用ブック",
        dv2="データの入力規則 — 2_基本ドロップダウン  ·  1 個  ·  C6:C17 リスト =支出項目",
        dv3="データの入力規則 — 3_連動ドロップダウン  ·  2 個  ·  D6:D17 リスト =INDIRECT($C6)",
        dv4="データの入力規則 — 4_入力フォーム  ·  8 個  ·  A6:H17",
        names2_title="名前の定義 — ドロップダウンと XLOOKUP が参照する範囲(5_基準データ 表 A)",
        names3_title="名前の定義 — 26 行目の見出しが名前になり、各列の 27〜30 行目が小分類のリスト",
        names4_title="名前の定義 — 3 つのドロップダウン(大分類・小分類・ステータス)が参照する範囲",
        chips2=["青いセル = 入力(C 列 項目ドロップダウン・H 列 税抜金額)",
                "灰色のセル = 数式(D:G XLOOKUP・I:J 消費税と合計)"],
        line2a='D6 を選んでいるため、数式バーに =IF($C6="","",XLOOKUP($C6,支出項目,支出コード,"",0)) が出ています。C 列で項目を選ぶと、コード・勘定科目・証憑・消費税率が一度に入ります。',
        line2b="10 件の合計: 税抜 539,000 円 + 消費税 17,850 円 = 556,850 円 · 16〜17 行目は空でも数式が入っているので、項目を選べばすぐ計算されます。",
        chips3=["C 列 大分類ドロップダウン(=大分類一覧)→ D 列 小分類ドロップダウン(=INDIRECT($C6))",
                "チェック = 一致", "チェック = 大分類と不一致(大分類を変えて前の小分類が残ったとき)"],
        line3a='I6 を選んでいて、数式バーにチェックの数式が出ています: =IF(OR($C6="",$D6=""),"",IFERROR(IF(COUNTIF(INDIRECT($C6),$D6)=0,"大分類と不一致","一致"),"大分類を確認"))',
        line3b="10 件すべて大分類と小分類が一致しているので I 列は緑の「一致」· 合計金額 364,200 円 · C6 を「情報機器」に変えると D6(筆記具)がリストにないため I6 が赤の「大分類と不一致」に変わります。",
        chips4=["青いセル A:H = 入力セル(すべてデータの入力規則あり)", "チェック = 正常",
                "チェック = 申請番号の重複 / 必須項目の未入力 / 大分類・小分類の不一致"],
        line4a='I6 を選んでいて、チェックの数式が出ています。A 列の申請番号は COUNTIF($A$6:$A$17,A6)=1 で重複を防ぎ、E 列は AND(E6<>"",LEN(TRIM(E6))>=2) で空白と 1 文字を防ぎます。',
        line4b2='まとめ: 「申請 10 件 · チェック正常 10 件 · 要確認 0 件」· 予定金額の合計 364,200 円 · 受付・検討中 5 件 · 16〜17 行目は空の入力行です。',
        suffix="-ja",
        filename="dropdown-dependent-practice-ja.xlsx",
        names2=["支出項目", "支出コード", "支出勘定", "支出証憑", "消費税率", "支出表"],
        names3=["大分類一覧", "事務用品", "情報機器", "福利厚生", "施設管理"],
        names4=["大分類一覧", "ステータス一覧", "事務用品", "情報機器", "福利厚生", "施設管理"],
    ),
}


def main(lang="ko"):
    T = TEXT[lang]
    _DV_LANG[0] = lang
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    if lang == "ko":
        wb = openpyxl.load_workbook(XLSX)
        sheets = (SH1, SH2, SH3, SH4, SH5)
        m2 = sheet2_model([(wb[SH2][f"C{6 + i}"].value, wb[SH2][f"H{6 + i}"].value) for i in range(12)])
        m3 = sheet3_model([(wb[SH3][f"C{6 + i}"].value, wb[SH3][f"D{6 + i}"].value,
                            wb[SH3][f"F{6 + i}"].value, wb[SH3][f"G{6 + i}"].value) for i in range(12)])
        m4 = sheet4_model([tuple(wb[SH4][f"{c}{6 + i}"].value for c in "ABCDEFGH") for i in range(12)])
        names = dict(n2=["지출항목", "지출코드", "지출계정", "지출증빙", "지출세율", "지출표"],
                     n3=["대분류목록", "사무용품", "전산장비", "복리후생", "시설관리"],
                     n4=["대분류목록", "상태목록", "사무용품", "전산장비", "복리후생", "시설관리"])
        filename = "dropdown-dependent-practice.xlsx"
    else:
        from verify_i18n import drop_model
        cfg = i18n_dropdown.LANG[lang]
        sheets = tuple(cfg["sheets"][k] for k in (SH1, SH2, SH3, SH4, SH5))
        wb = openpyxl.load_workbook(ROOT / "assets" / "downloads" / f"dropdown-dependent-practice-{lang}.xlsx")
        model = drop_model(lang, wb)
        m2, m3, m4 = model[sheets[1]], model[sheets[2]], model[sheets[3]]
        names = dict(n2=T["names2"], n3=T["names3"], n4=T["names4"])
        filename = T["filename"]
    SH1L, SH2L, SH3L, SH4L, SH5L = sheets

    # ---------------- Figure 1: sheet 2 ----------------
    ws2 = wb[SH2L]
    refs2 = [f"{c}{r}" for r in range(6, 18) for c in "DEFGIJ"] + ["H18", "I18", "J18"]
    cfg2 = dict(
        lang=lang, filename=filename,
        col_w=[58, 128, 136, 110, 136, 136, 92, 136, 118, 140],
        rows=[(1, 42), (2, 28), (3, 40), (4, 14), (5, 30)] + [(r, 28) for r in range(6, 18)] +
             [(18, 32), (19, 12), (20, 30)],
        selected="D6",
        values=dict(m2),
        overrides=overrides_from(m2, ws2, refs2),
        right_text=T["right"],
        inactive_tabs=(SH1L, SH3L, SH4L, SH5L),
        dv_title=T["dv2"],
        names=names["n2"],
        names_title=T["names2_title"],
        legend=dict(
            chips=[dict(fill="#E0F2FE", edge="#3B82F6", label=T["chips2"][0]),
                   dict(fill="#F1F5F9", edge="#94A3B8", label=T["chips2"][1])],
            line1=T["line2a"],
            line2=T["line2b"],
        ),
    )
    p1 = IMG_DIR / f"dropdown-basic-lookup{T['suffix']}.png"
    w1, h1 = render_sheet(wb, SH2L, cfg2, p1)
    print("wrote", p1, (w1 * SCALE, h1 * SCALE))

    # ---------------- Figure 2: sheet 3 ----------------
    ws3 = wb[SH3L]
    refs3 = [f"H{r}" for r in range(6, 18)] + [f"I{r}" for r in range(6, 18)] + ["H18"]
    cfg3 = dict(
        lang=lang, filename=filename,
        col_w=[52, 116, 120, 168, 262, 64, 106, 124, 168],
        rows=[(1, 42), (2, 28), (3, 40), (4, 14), (5, 30)] + [(r, 28) for r in range(6, 18)] +
             [(18, 32), (19, 12), (20, 30)],
        selected="I6",
        values=dict(m3),
        overrides=overrides_from(m3, ws3, refs3),
        right_text=T["right"],
        inactive_tabs=(SH1L, SH2L, SH4L, SH5L),
        dv_title=T["dv3"],
        names=names["n3"],
        names_title=T["names3_title"],
        legend=dict(
            chips=[dict(fill="#E0F2FE", edge="#3B82F6", label=T["chips3"][0]),
                   dict(fill="#D1FAE5", edge="#059669", label=T["chips3"][1]),
                   dict(fill="#FEE2E2", edge="#DC2626", label=T["chips3"][2])],
            line1=T["line3a"],
            line2=T["line3b"],
        ),
    )
    p2 = IMG_DIR / f"dropdown-dependent{T['suffix']}.png"
    w2, h2 = render_sheet(wb, SH3L, cfg3, p2)
    print("wrote", p2, (w2 * SCALE, h2 * SCALE))

    # ---------------- Figure 3: sheet 4 ----------------
    ws4 = wb[SH4L]
    refs4 = [f"I{r}" for r in range(6, 18)] + ["B19", "B20", "E20"]
    cfg4 = dict(
        lang=lang, filename=filename,
        col_w=[108, 120, 116, 162, 244, 62, 112, 100, 168],
        rows=[(1, 42), (2, 28), (3, 40), (4, 14), (5, 30)] + [(r, 28) for r in range(6, 18)] +
             [(19, 30), (20, 28), (21, 12), (22, 30)],
        selected="I6",
        values=dict(m4),
        overrides=overrides_from(m4, ws4, refs4),
        right_text=T["right"],
        inactive_tabs=(SH1L, SH2L, SH3L, SH5L),
        dv_title=T["dv4"],
        names=names["n4"],
        names_title=T["names4_title"],
        legend=dict(
            chips=[dict(fill="#E0F2FE", edge="#3B82F6", label=T["chips4"][0]),
                   dict(fill="#D1FAE5", edge="#059669", label=T["chips4"][1]),
                   dict(fill="#FEE2E2", edge="#DC2626", label=T["chips4"][2])],
            line1=T["line4a"],
            line2=T["line4b2"],
        ),
    )
    p3 = IMG_DIR / f"dropdown-input-form{T['suffix']}.png"
    w3, h3 = render_sheet(wb, SH4L, cfg4, p3)
    print("wrote", p3, (w3 * SCALE, h3 * SCALE))


if __name__ == "__main__":
    for lg in (sys.argv[1:] or ["ko"]):
        main(lg)

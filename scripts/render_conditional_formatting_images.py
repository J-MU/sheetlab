#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render the two guide #4 figures (Excel-style sheet captures) with matplotlib.

    assets/images/conditional-formatting-row-duplicate.png  2_행전체_색칠 (top) + 3_중복값 (bottom)
    assets/images/conditional-formatting-budget-alert.png   4_예산_초과_경고

Every value, colour and rule shown is read from
assets/downloads/conditional-formatting-practice.xlsx and the same verified rule engine
(`simulate_cf`) that scripts/verify_conditional_formatting.py uses, so the pictures always
match the shipped workbook (formula columns of sheet 4 come from the independent budget model).

Run from the repository root:  python3 scripts/render_conditional_formatting_images.py
"""
import sys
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
from PIL import Image

from verify_conditional_formatting import (simulate_cf, budget_model, XLSX, SH2, SH3, SH4)
import i18n_cf

ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT / "assets" / "images"
TMP_DIR = ROOT.parent / "tmp" / "cf-render"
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
BLUE_FILL = "#E0F2FE"
BLUE_LINE = "#3B82F6"
BLUE_TEXT = "#1D4ED8"
PANEL_BG = "#F8FAFC"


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


def title_bar(ax, w, filename, right_text):
    rect(ax, 0, 0, w, 52, face=EMERALD_800, z=1)
    rect(ax, 22, 13, 26, 26, face=EMERALD_600, radius=6, z=2)
    text(ax, 35, 26.5, "S", size=16, color="#FFFFFF", bold=True, ha="center")
    text(ax, 60, 26.5, "SheetLab", size=16, color="#FFFFFF", bold=True)
    text(ax, 152, 26.5, "·", size=16, color=EMERALD_300)
    text(ax, 170, 26.5, filename, size=14.5, color=EMERALD_200)
    text(ax, w - 24, 26.5, right_text, size=13, color=EMERALD_300, ha="right")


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
    tw = 196
    rect(ax, x, y + 1, tw, 43, face="#FFFFFF", edge=GRAY_300, lw=1, z=3)
    rect(ax, x, y + 40, tw, 4, face=EMERALD_600, z=4)
    text(ax, x + tw / 2, y + 21, active, size=14, color=EMERALD_800, bold=True, ha="center")
    x += tw
    for name in inactive:
        tw2 = 190
        text(ax, x + tw2 / 2, y + 21, name, size=13.5, color=GRAY_500, ha="center")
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
    h = hex6(col.rgb) if col is not None and col.type == "rgb" else None
    if not h or h == "000000":
        return GRAY_800
    return "#" + h


def cf_style_maps(ws):
    """priority -> dict(kind, fill, font, bold, ...) from the worksheet's actual rules."""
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
                styles[rule.priority] = dict(kind="expression", fill="#" + fill if fill else None,
                                             font="#" + font if font else None, bold=bold,
                                             ranges=str(cf.sqref), formula=rule.formula[0] if rule.formula else "")
            elif rule.type == "dataBar":
                styles[rule.priority] = dict(kind="dataBar", bar="#" + hex6(rule.dataBar.color.rgb),
                                             start=float(rule.dataBar.cfvo[0].val), end=float(rule.dataBar.cfvo[1].val),
                                             ranges=str(cf.sqref), max_cfvo=rule.dataBar.cfvo[1].type)
    return styles


def budget_sheet_values(ws, lang="ko"):
    rows = [(ws[f"A{6 + i}"].value, ws[f"B{6 + i}"].value, ws[f"C{6 + i}"].value) for i in range(10)]
    if lang == "ko":
        m = budget_model(rows)
    else:
        from verify_i18n import budget_model as localized_budget_model
        m = localized_budget_model(lang, rows)
    vals = {}
    overrides = {}
    for i, d in enumerate(m["detail"]):
        rr = 6 + i
        vals[f"D{rr}"] = d["remain"]
        vals[f"E{rr}"] = d["rate"]
        vals[f"F{rr}"] = d["status"]
        overrides[(rr, 4)] = d["remain"]
        overrides[(rr, 5)] = d["rate"]
        overrides[(rr, 6)] = d["status"]
    vals.update({"B16": m["total_budget"], "C16": m["total_spent"], "D16": m["total_remain"],
                 "E16": m["total_rate"], "F16": m["total_status"], "B18": m["result_line"], "B19": m["count_line"]})
    overrides.update({(16, 2): m["total_budget"], (16, 3): m["total_spent"], (16, 4): m["total_remain"],
                      (16, 5): m["total_rate"], (16, 6): m["total_status"]})
    return vals, overrides, m


def fmt_value(v, number_format):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        if "%" in number_format:
            return f"{v * 100:.1f}%"
        if "#,##0" in number_format:
            if "원" in number_format:
                return f"{int(round(v)):,}원"
            if "円" in number_format:
                return f"{int(round(v)):,}円"
            if "$" in number_format:
                return f"${int(round(v)):,}"
            return f"{int(round(v)):,}"
        if float(v).is_integer():
            return f"{int(v):,}" if abs(v) >= 10000 else str(int(v))
        return f"{v:,.2f}"
    return str(v)


# ----------------------------------------------------------------------
# generic sheet renderer
# ----------------------------------------------------------------------
X0 = 16
RH = 54
TOP = 112
HDR_H = 30


DEFAULT_LABELS = dict(
    filename="conditional-formatting-practice.xlsx",
    menu="홈 > 조건부 서식 > 규칙 관리",
    panel_head=("우선순위", "규칙 수식 (수식을 사용하여 서식을 지정할 셀 결정)", "적용 범위", "서식"),
    fill="채우기", font="글자", bold="굵게",
    databar="데이터 막대 (수식 없음)",
    bar="막대 {bar} · 최소 0 · 최대 100%",
)


def render_sheet(wb, sheet, cfg, out_path):
    """cfg keys: col_w, rows, selected (ref like 'D11'), values (dict ref->value override),
    overrides (dict (r,c)->value for CF engine), legend (list of chips/dicts), right_text,
    inactive_tabs, rule_title, labels (optional dict of UI strings)."""
    ws = wb[sheet]
    L = dict(DEFAULT_LABELS)
    L.update(cfg.get("labels") or {})
    W = 1500
    col_w = cfg["col_w"]
    rows = cfg["rows"]                 # list of (row_no, height)
    values = cfg.get("values", {})
    overrides = cfg.get("overrides", {})
    applied, data_bars = simulate_cf(ws, overrides)
    styles = cf_style_maps(ws)

    # data-bar ranges
    bar_cells = {}
    for prio, st in styles.items():
        if st["kind"] != "dataBar":
            continue
        for part in st["ranges"].split():
            from openpyxl.utils.cell import range_boundaries
            c1, r1, c2, r2 = range_boundaries(part)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    bar_cells[(r, c)] = st

    # merged map
    anchor = {}      # (r,c) of covered cell -> top-left (r,c)
    span = {}        # top-left -> (ncols, nrows)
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

    # ----- vertical layout
    grid_top = TOP + HDR_H
    row_tops = {}
    y = grid_top
    for rn, h in rows:
        row_tops[rn] = (y, h)
        y += h
    grid_bottom = y

    # rule panel
    rule_list = sorted([(p, st) for p, st in styles.items()], key=lambda t: t[0])
    panel_h = 44 + 30 + 32 * len(rule_list) + 14
    legend_h = 74
    y_legend = grid_bottom + 18
    y_panel = y_legend + legend_h + 10
    y_tabs = y_panel + panel_h + 16
    H = y_tabs + 44

    fig, ax = new_canvas(W, H)
    title_bar(ax, W, L["filename"], cfg["right_text"])
    sel_ref = cfg["selected"]
    sel_r = int("".join(ch for ch in sel_ref if ch.isdigit()))
    sel_c = ord(sel_ref[0]) - 64
    raw_sel = ws[sel_ref].value
    if isinstance(raw_sel, str) and raw_sel.startswith("="):
        sel_show = raw_sel                       # Excel shows the formula, not the result
    else:
        sel_show = fmt_value(values.get(sel_ref, raw_sel), ws[sel_ref].number_format)
    formula_bar(ax, X0, sel_ref, sel_show, W, fsize=13.5)

    # ----- column letters
    letters = [chr(65 + i) for i in range(ncols)]
    rect(ax, X0, TOP, RH, HDR_H, face=GRAY_200, edge=GRAY_300, lw=1)
    for i, letter in enumerate(letters):
        rect(ax, COL_LEFT[i], TOP, col_w[i], HDR_H, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, COL_LEFT[i] + col_w[i] / 2, TOP + HDR_H / 2, letter, size=13, color=GRAY_600, ha="center")

    # ----- rows
    for rn, h in rows:
        ry = row_tops[rn][0]
        rect(ax, X0, ry, RH, h, face=GRAY_100, edge=GRAY_300, lw=1)
        text(ax, X0 + RH / 2, ry + h / 2, str(rn), size=12.5, color=GRAY_500, ha="center")

    # cell backgrounds, CF fills, data bars, text, grid
    for rn, h in rows:
        ry = row_tops[rn][0]
        for ci in range(1, ncols + 1):
            cx0 = COL_LEFT[ci - 1]
            cw = col_w[ci - 1]
            c = ws.cell(rn, ci)
            src = c
            if (rn, ci) in anchor:
                src = ws.cell(*anchor[(rn, ci)])
            # base fill
            base = cell_fill_hex(src)
            if ci in (1,):
                base = base  # keep
            if base:
                rect(ax, cx0, ry, cw, h, face=base, z=2)
            # conditional formatting fill
            prio = applied.get((rn, ci))
            if prio is not None:
                st = styles[prio]
                if st.get("fill"):
                    rect(ax, cx0, ry, cw, h, face=st["fill"], z=3)
            # data bar
            if (rn, ci) in bar_cells and (rn, ci) not in anchor:
                st = bar_cells[(rn, ci)]
                ref = f"{letters[ci - 1]}{rn}"
                v = values.get(ref, c.value)
                if isinstance(v, (int, float)):
                    frac = max(0.0, min(1.0, (v - st["start"]) / (st["end"] - st["start"]) if st["end"] != st["start"] else 0))
                    bw = max(2.0, (cw - 6) * frac) if frac > 0 else 0
                    if bw:
                        rect(ax, cx0 + 3, ry + 5, bw, h - 10, face=st["bar"], z=4, radius=3, alpha=0.55)

    # text layer (skip covered cells)
    for rn, h in rows:
        ry = row_tops[rn][0]
        for ci in range(1, ncols + 1):
            if (rn, ci) in anchor:
                continue
            c = ws.cell(rn, ci)
            ncs, nrs = span.get((rn, ci), (1, 1))
            # skip merged cells whose top-left is outside this row list? (none in our grids)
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
            # excel pt -> px
            size = float(c.font.sz or 10) * 1.30
            size = max(9.5, min(18, size))
            # header row uses white bold text on teal - increase a bit
            ha = c.alignment.horizontal or ("right" if isinstance(v, (int, float)) and not hasattr(v, "strftime") else "left")
            if ncs > 1 and ha == "left":
                ha = "left"
            if isinstance(v, str) and len(v) > 0 and c.alignment.horizontal is None and not v.startswith("="):
                # text defaults left unless a number
                pass
            if ha == "center":
                fs = fit_size(s, w_span - 12, size)
                text(ax, x0 + w_span / 2, ry + h / 2, s, size=fs, color=color, bold=bold, ha="center")
            elif ha == "right":
                fs = fit_size(s, w_span - 14, size)
                text(ax, x0 + w_span - 9, ry + h / 2, s, size=fs, color=color, bold=bold, ha="right")
            else:
                fs = fit_size(s, w_span - 18, size)
                text(ax, x0 + 10, ry + h / 2, s, size=fs, color=color, bold=bold, ha="left")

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
    # column letter & row number tint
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
        lx += 28 + text_w(chip["label"], 12.5) + 26
    text(ax, COL_LEFT[0], ly + 38, cfg["legend"]["line1"], size=11.5, color=GRAY_600)
    if cfg["legend"].get("line2"):
        text(ax, COL_LEFT[0], ly + 58, cfg["legend"]["line2"], size=10.5, color=GRAY_500)

    # ----- rule manager panel
    px, pw = 16, W - 32
    rect(ax, px, y_panel, pw, panel_h, face=PANEL_BG, edge=GRAY_300, lw=1.2, radius=10, z=2)
    text(ax, px + 16, y_panel + 24, cfg["rule_title"], size=13.5, color=EMERALD_800, bold=True)
    text(ax, px + pw - 16, y_panel + 24, L["menu"], size=11, color=GRAY_500, ha="right")
    hy = y_panel + 44
    rect(ax, px + 10, hy, pw - 20, 28, face=EMERALD_50, edge=GRAY_200, lw=0.8, z=3)
    cols = [px + 18, px + 96, px + 690, px + 842]
    for x, label in zip(cols, list(L["panel_head"])):
        text(ax, x, hy + 14, label, size=10.5, color=EMERALD_900, bold=True, z=5)
    ry0 = hy + 28
    for i, (prio, st) in enumerate(rule_list):
        yy = ry0 + i * 32
        if i % 2 == 1:
            rect(ax, px + 10, yy, pw - 20, 32, face="#FFFFFF", edge=GRAY_200, lw=0.6, z=3)
        text(ax, cols[0], yy + 16, str(prio), size=12, color=EMERALD_800, bold=True, z=5)
        if st["kind"] == "expression":
            fs = fit_size(st["formula"], 580, 11.5, mono=True)
            text(ax, cols[1], yy + 16, st["formula"], size=fs, color=GRAY_900, family="mono", z=5)
            text(ax, cols[2], yy + 16, st["ranges"], size=11.5, color=GRAY_700, family="mono", z=5)
            rect(ax, cols[3], yy + 7, 20, 18, face=st["fill"], edge=GRAY_300, lw=1, radius=3, z=5)
            lab = f"{L['fill']} #{st['fill'][1:]}"
            if st.get("font"):
                lab += f" · {L['font']} #{st['font'][1:]}"
            if st.get("bold"):
                lab += f" · {L['bold']}"
            text(ax, cols[3] + 28, yy + 16, lab, size=10.5, color=GRAY_700, z=5)
        else:
            text(ax, cols[1], yy + 16, L["databar"], size=11.5, color=GRAY_700, z=5)
            text(ax, cols[2], yy + 16, st["ranges"], size=11.5, color=GRAY_700, family="mono", z=5)
            rect(ax, cols[3], yy + 7, 20, 18, face=st["bar"], edge=GRAY_300, lw=1, radius=3, z=5)
            text(ax, cols[3] + 28, yy + 16, L["bar"].format(bar="#" + st["bar"][1:]), size=10.5, color=GRAY_700, z=5)

    # ----- sheet tabs & save
    sheet_tabs(ax, W, y_tabs, sheet, cfg["inactive_tabs"])
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=DPI * SCALE, facecolor="#FFFFFF")
    plt.close(fig)
    return W, H


TEXT = {
    "ko": dict(
        right="엑셀 조건부 서식 실전 3종 · 무료 예제",
        rule2="조건부 서식 규칙 관리 — 2_행전체_색칠  ·  규칙 4개  ·  적용 범위 A6:G17",
        rule3="조건부 서식 규칙 관리 — 3_중복값  ·  규칙 2개  ·  A6:F19 / B6:B19",
        rule4="조건부 서식 규칙 관리 — 4_예산_초과_경고  ·  규칙 4개  ·  A6:F15 / E6:E15 / A16:F16",
        chips2=["완료 → 행 전체 초록", "진행 중 → 행 전체 파랑", "지연 → 행 전체 빨강", "보류 → 행 전체 회색"],
        line2a='규칙은 모두 같은 표를 봅니다: =$D6="완료" — 열을 $D로 고정하고 행은 상대참조(6 → 7 → 8…)라 같은 행의 D열 상태를 각 행 전체(A:G)가 따라갑니다.',
        line2b="D11 셀(상태 '지연')이 선택되어 수식 입력줄에 '지연'이 보입니다 · 파란 칸 D6:D17 · F6:F17은 드롭다운 입력 칸입니다.",
        chips3=["중복 코드 → 행 전체 노랑", "두 번째 중복부터 → 코드 칸 빨강", "빈 칸(18·19행)은 칠해지지 않음"],
        line3a='행 전체: =AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)   ·   두 번째부터 코드 칸: =AND($B6<>"",COUNTIF($B$6:$B6,$B6)>1)',
        line3b="A-1042는 7·11·17행(3번), A-1055는 9·14행(2번) — 첫 번째 자리는 노랑 행만, 두 번째부터는 코드 칸까지 빨강입니다.",
        chips4=["지출 > 예산 → 행 전체 빨강", "사용률 90% 이상 → 행 전체 노랑", "사용률 데이터 막대 (E열)"],
        line4a='합계 {tb:,}원 중 {ts:,}원 사용 ({tr:.1f}%) → 합계 행 \'주의\' · 결과 한 줄 "{line}"',
        line4b='F열 상태는 수식으로 계산: =IF(B6=0,"",IF(C6>B6,"초과",IF(E6>=0.9,"주의","정상"))) · {count} (F6 선택 → 수식 입력줄)',
        labels=None, suffix="",
    ),
    "en": dict(
        right="Conditional formatting in practice · free practice workbook",
        rule2="Conditional Formatting Rules Manager — 2_Row_Highlight  ·  4 rules  ·  Applies to A6:G17",
        rule3="Conditional Formatting Rules Manager — 3_Duplicates  ·  2 rules  ·  A6:F19 / B6:B19",
        rule4="Conditional Formatting Rules Manager — 4_Budget_Alert  ·  4 rules  ·  A6:F15 / E6:E15 / A16:F16",
        chips2=["Done → whole row green", "In progress → whole row blue",
                "Delayed → whole row red", "On hold → whole row grey"],
        line2a='Every rule reads the same row: =$D6="Done" — column D is locked with $ while the row stays relative (6 → 7 → 8…), so the whole row A:G follows its own D cell.',
        line2b="D11 (status Delayed) is selected, so the formula bar shows \'Delayed\' · the blue cells D6:D17 and F6:F17 are drop-down inputs.",
        chips3=["Duplicated code → whole row amber", "Second copy on → code cell red", "Blank rows 18–19 stay white"],
        line3a='Whole row: =AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)   ·   second copy on, code cell: =AND($B6<>"",COUNTIF($B$6:$B$6,$B6)>1)',
        line3b="A-1042 sits in rows 7, 11 and 17 (three times) and A-1055 in rows 9 and 14 — the first occurrence gets the amber row only, the second onward also gets the red code cell.",
        chips4=["Spent > budget → whole row red", "90 % or more used → whole row amber", "Usage data bar (column E)"],
        line4a='Spent {ts:,} of {tb:,} ({tr:.1f} %) → total row is \'Near\' · result line "{line}"',
        line4b='Column F is a formula: =IF(B6=0,"",IF(C6>B6,"Over",IF(E6>=0.9,"Near","OK"))) · {count} (F6 selected → formula bar)',
        labels=dict(filename="conditional-formatting-practice-en.xlsx",
                    menu="Home > Conditional Formatting > Manage Rules",
                    panel_head=("Priority", "Rule (Use a formula to determine which cells to format)",
                                "Applies to", "Format"),
                    fill="Fill", font="Font", bold="Bold",
                    databar="Data bar (no formula)", bar="Bar {bar} · minimum 0 · maximum 100 %"),
        suffix="-en",
    ),
    "ja": dict(
        right="条件付き書式の実践・無料練習用ブック",
        rule2="条件付き書式ルールの管理 — 2_行全体の色分け  ·  ルール 4 個  ·  適用範囲 A6:G17",
        rule3="条件付き書式ルールの管理 — 3_重複値  ·  ルール 2 個  ·  A6:F19 / B6:B19",
        rule4="条件付き書式ルールの管理 — 4_予算オーバー警告  ·  ルール 4 個  ·  A6:F15 / E6:E15 / A16:F16",
        chips2=["完了 → 行全体が緑", "進行中 → 行全体が青", "遅延 → 行全体が赤", "保留 → 行全体がグレー"],
        line2a='どのルールも同じ行を見ます: =$D6="完了" — 列は $ で固定し、行は相対参照(6 → 7 → 8…)なので、行全体 A:G が同じ行の D 列に従います。',
        line2b="D11(ステータス「遅延」)を選んでいるため、数式バーに「遅延」が出ています・青いセル D6:D17・F6:F17 はドロップダウンの入力セルです。",
        chips3=["重複コード → 行全体が黄色", "2 回目以降 → コードのセルが赤", "空白行(18・19 行目)は塗られない"],
        line3a='行全体: =AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)   ·   2 回目以降はコードのセル: =AND($B6<>"",COUNTIF($B$6:$B$6,$B6)>1)',
        line3b="A-1042 は 7・11・17 行目(3 回)、A-1055 は 9・14 行目(2 回) — 最初の 1 回は黄色の行だけ、2 回目以降はコードのセルも赤になります。",
        chips4=["支出 > 予算 → 行全体が赤", "使用率 90% 以上 → 行全体が黄色", "使用率のデータ バー(E 列)"],
        line4a='合計 {tb:,}円 のうち {ts:,}円 を使用({tr:.1f}%) → 合計行は「注意」・結果の 1 行 "{line}"',
        line4b='F 列は数式: =IF(B6=0,"",IF(C6>B6,"超過",IF(E6>=0.9,"注意","正常"))) · {count}(F6 を選択 → 数式バー)',
        labels=dict(filename="conditional-formatting-practice-ja.xlsx",
                    menu="ホーム > 条件付き書式 > ルールの管理",
                    panel_head=("優先順位", "ルール(数式を使用して、書式設定するセルを決定)",
                                "適用先", "書式"),
                    fill="塗り", font="文字", bold="太字",
                    databar="データ バー(数式なし)", bar="バー {bar} · 最小 0・最大 100%"),
        suffix="-ja",
    ),
}


def main(lang="ko"):
    T = TEXT[lang]
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    TMP_DIR.mkdir(parents=True, exist_ok=True)
    if lang == "ko":
        sh2, sh3, sh4, xlsx = SH2, SH3, SH4, XLSX
    else:
        cfg = i18n_cf.LANG[lang]
        sh2 = cfg["sheets"][SH2]
        sh3 = cfg["sheets"][SH3]
        sh4 = cfg["sheets"][SH4]
        xlsx = ROOT / "assets" / "downloads" / f"conditional-formatting-practice-{lang}.xlsx"
    wb = openpyxl.load_workbook(xlsx)
    tabs = [wb.sheetnames[i] for i in range(4)]

    # ---------------- Sheet 2 ----------------
    cfg2 = dict(
        col_w=[66, 372, 108, 128, 140, 108, 366],
        rows=[(1, 42), (2, 28), (3, 40), (4, 14), (5, 30)] + [(r, 32) for r in range(6, 18)] + [(19, 30)],
        selected="D11",
        values={},
        overrides={},
        right_text=T["right"],
        inactive_tabs=(tabs[0], tabs[2], tabs[3]),
        rule_title=T["rule2"],
        labels=T["labels"],
        legend=dict(
            chips=[
                dict(fill="#D1FAE5", edge="#059669", label=T["chips2"][0]),
                dict(fill="#DBEAFE", edge="#3B82F6", label=T["chips2"][1]),
                dict(fill="#FEE2E2", edge="#DC2626", label=T["chips2"][2]),
                dict(fill="#E2E8F0", edge="#94A3B8", label=T["chips2"][3]),
            ],
            line1=T["line2a"],
            line2=T["line2b"],
        ),
    )
    p2 = TMP_DIR / f"sheet2{T['suffix']}.png"
    render_sheet(wb, sh2, cfg2, p2)

    # ---------------- Sheet 3 ----------------
    cfg3 = dict(
        col_w=[66, 176, 150, 180, 180, 400],
        rows=[(1, 42), (2, 28), (3, 40), (4, 14), (5, 30)] + [(r, 28) for r in range(6, 20)] + [(21, 30)],
        selected="B11",
        values={},
        overrides={},
        right_text=T["right"],
        inactive_tabs=(tabs[0], tabs[1], tabs[3]),
        rule_title=T["rule3"],
        labels=T["labels"],
        legend=dict(
            chips=[
                dict(fill="#FEF3C7", edge="#F59E0B", label=T["chips3"][0]),
                dict(fill="#FEE2E2", edge="#DC2626", label=T["chips3"][1]),
                dict(fill="#E0F2FE", edge="#3B82F6", label=T["chips3"][2]),
            ],
            line1=T["line3a"],
            line2=T["line3b"],
        ),
    )
    p3 = TMP_DIR / f"sheet3{T['suffix']}.png"
    render_sheet(wb, sh3, cfg3, p3)

    # ---------------- combine fig 1 ----------------
    im2 = Image.open(p2).convert("RGB")
    im3 = Image.open(p3).convert("RGB")
    gap = 70
    out1 = Image.new("RGB", (im2.width, im2.height + gap + im3.height), "#FFFFFF")
    out1.paste(im2, (0, 0))
    out1.paste(im3, (0, im2.height + gap))
    fig1_path = IMG_DIR / f"conditional-formatting-row-duplicate{T['suffix']}.png"
    out1.save(fig1_path, optimize=True)
    print("wrote", fig1_path, out1.size)

    # ---------------- Sheet 4 ----------------
    ws4 = wb[sh4]
    vals4, ovr4, m4 = budget_sheet_values(ws4, lang=lang)
    cfg4 = dict(
        col_w=[132, 148, 148, 148, 108, 92, 340],
        rows=[(1, 42), (2, 28), (3, 44), (4, 14), (5, 30)] + [(r, 29) for r in range(6, 16)] +
             [(16, 34), (17, 12), (18, 42), (19, 32), (21, 30)],
        selected="F6",
        values=vals4,
        overrides=ovr4,
        right_text=T["right"],
        inactive_tabs=(tabs[0], tabs[1], tabs[2]),
        rule_title=T["rule4"],
        labels=T["labels"],
        legend=dict(
            chips=[
                dict(fill="#FEE2E2", edge="#DC2626", label=T["chips4"][0]),
                dict(fill="#FEF3C7", edge="#F59E0B", label=T["chips4"][1]),
                dict(fill="#10B981", edge="#059669", label=T["chips4"][2]),
            ],
            line1=T["line4a"].format(tb=int(m4["total_budget"]), ts=int(m4["total_spent"]),
                                     tr=m4["total_rate"] * 100, line=m4["result_line"]),
            line2=T["line4b"].format(count=m4["count_line"]),
        ),
    )
    p4 = TMP_DIR / f"sheet4{T['suffix']}.png"
    render_sheet(wb, sh4, cfg4, p4)
    fig2_path = IMG_DIR / f"conditional-formatting-budget-alert{T['suffix']}.png"
    img4 = Image.open(p4).convert("RGB")
    img4.save(fig2_path, optimize=True)
    print("wrote", fig2_path, img4.size)


if __name__ == "__main__":
    for lg in (sys.argv[1:] or ["ko"]):
        main(lg)

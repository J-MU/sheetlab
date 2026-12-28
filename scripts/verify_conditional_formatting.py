#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Independent verification of assets/downloads/conditional-formatting-practice.xlsx.

What it checks
  1. Workbook inventory: 4 sheets, 2 data validations on 2_행전체_색칠, 37 formula cells on 4_예산_초과_경고.
  2. Conditional-formatting rules (ranges, priorities, formulas, colours, data bar) against an
     independently written EXPECTED spec for all three data sheets.
  3. A small standalone evaluator for the subset of Excel syntax used by the rules
     (comparisons, AND, COUNTIF with $-absolute / relative references) runs the ACTUAL rule text
     read back from the file over every cell of every applied range and compares the coloured
     cells with expectations computed separately in plain Python.
  4. Formula results computed by the `formulas` engine are compared with an independent Python
     model of the budget sheet over the shipped example and 3 edited scenarios
     (over budget, zero-budget edge, exact-90%/100% edges).
  5. Every formula cell evaluates to a non-error value (no #DIV/0!, #VALUE!, #NAME?, #REF!, #N/A).
  6. No personal information (emails, phones, RRNs, URLs, owner tokens) anywhere in the workbook.

Usage:  python3 scripts/verify_conditional_formatting.py [--out path.json]
"""
import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from collections import Counter
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string
from openpyxl.utils.cell import range_boundaries

sys.dont_write_bytecode = True

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "assets" / "downloads" / "conditional-formatting-practice.xlsx"
SH1, SH2, SH3, SH4 = "1_사용방법", "2_행전체_색칠", "3_중복값", "4_예산_초과_경고"
SHEETS = [SH1, SH2, SH3, SH4]

# ----------------------------------------------------------------------
# Independently written expected rule spec (priority, range, formula, colours)
# ----------------------------------------------------------------------
EXPECTED_RULES = {
    SH2: [
        dict(priority=1, type="expression", ranges="A6:G17", formula='$D6="지연"', fill="FEE2E2", font="991B1B", bold=False),
        dict(priority=2, type="expression", ranges="A6:G17", formula='$D6="완료"', fill="D1FAE5", font="065F46", bold=False),
        dict(priority=3, type="expression", ranges="A6:G17", formula='$D6="진행 중"', fill="DBEAFE", font="1D4ED8", bold=False),
        dict(priority=4, type="expression", ranges="A6:G17", formula='$D6="보류"', fill="E2E8F0", font="475569", bold=False),
    ],
    SH3: [
        dict(priority=1, type="expression", ranges="B6:B19", formula='AND($B6<>"",COUNTIF($B$6:$B6,$B6)>1)', fill="FEE2E2", font="991B1B", bold=True),
        dict(priority=2, type="expression", ranges="A6:F19", formula='AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)', fill="FEF3C7", font="92400E", bold=False),
    ],
    SH4: [
        dict(priority=1, type="expression", ranges="A6:F15", formula="AND($B6>0,$C6>$B6)", fill="FEE2E2", font="991B1B", bold=True),
        dict(priority=2, type="expression", ranges="A6:F15", formula="AND($B6>0,$E6>=0.9,$C6<=$B6)", fill="FEF3C7", font="92400E", bold=False),
        dict(priority=3, type="dataBar", ranges="E6:E15", bar_color="10B981", bar_start=0.0, bar_end=1.0),
        dict(priority=4, type="expression", ranges="A16:F16", formula="AND($B$16>0,$E$16>=0.9)", fill="FEF3C7", font="92400E", bold=False),
    ],
}

# ----------------------------------------------------------------------
# The shipped example data (independent of the workbook builder)
# ----------------------------------------------------------------------
EXAMPLE_BUDGET = [
    ("식비", 350000, 372000),
    ("교통·통신", 180000, 168000),
    ("주거·관리비", 250000, 250000),
    ("카페·간식", 80000, 86500),
    ("쇼핑", 100000, 92000),
    ("취미·문화", 60000, 45000),
    ("건강·운동", 120000, 120000),
    ("경조사·선물", 50000, 20000),
    ("구독료", 40000, 38500),
    ("기타", 50000, 10000),
]

EXAMPLE_STATUSES = ["완료", "완료", "진행 중", "진행 중", "진행 중", "지연",
                    "지연", "완료", "완료", "보류", "보류", "완료"]
EXAMPLE_CODES = ["A-1031", "A-1042", "A-1036", "A-1055", "A-1049", "A-1042",
                 "A-1058", "A-1063", "A-1055", "A-1070", "A-1074", "A-1042"]


def xl_round(x):
    return int(x + 0.5) if x >= 0 else -int(-x + 0.5)


def excel_text_pct(x):
    """Excel TEXT(x, "0.0%") — half away from zero."""
    v = xl_round(x * 1000) / 10.0
    return f"{v:.1f}%"


def budget_model(rows):
    """Independent Python re-implementation of 4_예산_초과_경고 (rows: 10 x (name, budget, spent))."""
    detail = []
    for name, b, c in rows:
        remain = b - c
        rate = c / b if b > 0 else 0.0
        if b == 0:
            status = ""
        elif c > b:
            status = "초과"
        elif rate >= 0.9:
            status = "주의"
        else:
            status = "정상"
        detail.append(dict(name=name, budget=b, spent=c, remain=remain, rate=rate, status=status))
    tb = sum(x[1] for x in rows)
    tc = sum(x[2] for x in rows)
    tr = tb - tc
    trate = tc / tb if tb > 0 else 0.0
    if tb == 0:
        tstatus = ""
    elif tc > tb:
        tstatus = "초과"
    elif trate >= 0.9:
        tstatus = "주의"
    else:
        tstatus = "정상"
    if tc > tb:
        result_line = f"예산 초과 {tc - tb:,.0f}원 — 지출을 줄이세요"
    else:
        spare = (0 if tb == 0 else 1 - trate)
        result_line = f"예산 내 — {tb - tc:,.0f}원 남음 ({excel_text_pct(spare)} 여유)"
    n_over = sum(1 for d in detail if d["status"] == "초과")
    n_warn = sum(1 for d in detail if d["status"] == "주의")
    n_ok = sum(1 for d in detail if d["status"] == "정상")
    count_line = f"{n_over}개 항목 초과 · {n_warn}개 항목 주의 · {n_ok}개 항목 정상"
    return dict(detail=detail, total_budget=tb, total_spent=tc, total_remain=tr, total_rate=trate,
                total_status=tstatus, result_line=result_line, count_line=count_line,
                n_over=n_over, n_warn=n_warn, n_ok=n_ok)


# ----------------------------------------------------------------------
# Tiny evaluator for the CF rule syntax subset
# ----------------------------------------------------------------------
class XStr(str):
    """Excel text comparison is case-insensitive."""
    def __eq__(self, other):
        return str(self).casefold() == str(other).casefold()
    def __ne__(self, other):
        return not self.__eq__(other)
    def __hash__(self):
        return hash(str(self).casefold())


def resolve_ref(ref, trow, tcol, anchor):
    """Excel shifts a rule's relative refs from the top-left cell of the applied range (anchor).

    e.g. rule written for range A6:G17 with $D6: at target row 8 the row resolves to 8.
    """
    r0, c0 = anchor
    m = re.match(r"^(\$?)([A-Z]{1,2})(\$?)(\d+)$", ref.strip())
    if not m:
        raise ValueError(f"bad ref {ref!r}")
    col = column_index_from_string(m.group(2)) if m.group(1) == "$" else column_index_from_string(m.group(2)) + (tcol - c0)
    row = int(m.group(4)) if m.group(3) == "$" else int(m.group(4)) + (trow - r0)
    return row, col


def split_top_level(s):
    parts, cur, depth, inq = [], "", 0, False
    for ch in s:
        if ch == '"':
            inq = not inq
            cur += ch
            continue
        if not inq:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                parts.append(cur.strip())
                cur = ""
                continue
        cur += ch
    if cur.strip():
        parts.append(cur.strip())
    return parts


def _value_of(atom, trow, tcol, getter, anchor):
    atom = atom.strip()
    if atom.startswith('"') and atom.endswith('"'):
        return XStr(atom[1:-1].replace('""', '"'))
    r, c = resolve_ref(atom, trow, tcol, anchor)
    v = getter(r, c)
    if v is None:
        return None
    if isinstance(v, str):
        return XStr(v)
    return v


def eval_cf_formula(text, trow, tcol, getter, anchor):
    s = text.strip()
    if s.startswith("="):
        s = s[1:]
    # 1) replace COUNTIF(range, crit) with a number
    def repl_countif(m):
        parts = split_top_level(m.group(1))
        rng, crit = parts[0].strip(), parts[1].strip()
        a, b = rng.split(":")
        r1, c1 = resolve_ref(a, trow, tcol, anchor)
        r2, c2 = resolve_ref(b, trow, tcol, anchor)
        cv = _value_of(crit, trow, tcol, getter, anchor)
        if cv is None:
            cv = ""
        cnt = 0
        for rr in range(min(r1, r2), max(r1, r2) + 1):
            for cc in range(min(c1, c2), max(c1, c2) + 1):
                v = getter(rr, cc)
                if isinstance(cv, str):
                    if v is not None and str(v).casefold() == str(cv).casefold():
                        cnt += 1
                elif isinstance(cv, (int, float)):
                    if isinstance(v, (int, float)) and float(v) == float(cv):
                        cnt += 1
        return f" {cnt} "

    prev = None
    while prev != s:
        prev = s
        s = re.sub(r"COUNTIF\(([^()]+)\)", repl_countif, s, flags=re.I)

    # 2) functions
    s = re.sub(r"\bAND\s*\(", "AND_(", s, flags=re.I)
    s = re.sub(r"\bOR\s*\(", "OR_(", s, flags=re.I)

    # 3) tokenise strings and references, rewrite operators
    out, i, n = [], 0, len(s)
    while i < n:
        ch = s[i]
        if ch == '"':
            j = i + 1
            buf = '"'
            while j < n:
                if s[j] == '"':
                    if j + 1 < n and s[j + 1] == '"':
                        buf += '""'
                        j += 2
                        continue
                    buf += '"'
                    j += 1
                    break
                buf += s[j]
                j += 1
            out.append("XStr(" + buf + ")")
            i = j
            continue
        m = re.match(r"(\$?[A-Z]{1,2}\$?\d+)\b", s[i:])
        if m and (i == 0 or not (s[i - 1].isalnum() or s[i - 1] == "_")):
            ref = m.group(1)
            v = _value_of(ref, trow, tcol, getter, anchor)
            if v is None:
                out.append("None")
            elif isinstance(v, XStr):
                out.append("XStr(" + repr(str(v)) + ")")
            else:
                out.append(repr(v))
            i += len(ref)
            continue
        if s.startswith("<>", i):
            out.append("!=")
            i += 2
            continue
        if s.startswith(">=", i) or s.startswith("<=", i):
            out.append(s[i:i + 2])
            i += 2
            continue
        if ch == "=":
            out.append("==")
            i += 1
            continue
        out.append(ch)
        i += 1
    py = "".join(out)
    return bool(eval(py, {"__builtins__": {}}, {"AND_": lambda *a: all(a), "OR_": lambda *a: any(a), "XStr": XStr}))


def sqref_cells(sqref):
    for part in str(sqref).split():
        c1, r1, c2, r2 = range_boundaries(part)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                yield r, c


def simulate_cf(ws, overrides=None):
    """Evaluate the worksheet's ACTUAL conditional-formatting rules on every cell.

    overrides: optional {(row, col): value} for formula cells (openpyxl reads them as text,
    the caller supplies the recalculated values from the `formulas` engine / Python model).

    Returns (applied, data_bars):
      applied[(row, col)] = priority of the first matching expression rule (highest priority wins)
      data_bars = list of (sqref, priority)
    """
    rules = []
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            rules.append((rule.priority, str(cf.sqref), rule))
    rules.sort(key=lambda x: x[0])
    applied, data_bars = {}, []
    overrides = overrides or {}
    getter = lambda r, c: overrides[(r, c)] if (r, c) in overrides else ws.cell(r, c).value
    for priority, sqref, rule in rules:
        if rule.type == "dataBar":
            data_bars.append((sqref, priority))
            continue
        if rule.type != "expression":
            continue
        formula = rule.formula[0] if rule.formula else ""
        areas = [range_boundaries(p) for p in str(sqref).split()]
        for (r, c) in sqref_cells(sqref):
            if (r, c) in applied:
                continue
            # anchor = top-left corner of the applied-range area that contains this cell
            for (c1, r1, c2, r2) in areas:
                if r1 <= r <= r2 and c1 <= c <= c2:
                    anchor = (r1, c1)
                    break
            if eval_cf_formula(formula, r, c, getter, anchor):
                applied[(r, c)] = priority
    return applied, data_bars


def rows_with_priority(applied, priority, cols=None):
    rows = set()
    for (r, c), p in applied.items():
        if p == priority and (cols is None or c in cols):
            rows.add(r)
    return rows


# ----------------------------------------------------------------------
# Expectations (plain Python, independent of the rule text)
# ----------------------------------------------------------------------
def expected_sheet2(statuses):
    """sheet2 D=4: rows 6..17. priority 1 = 지연, 2 = 완료, 3 = 진행 중, 4 = 보류."""
    by = {"지연": set(), "완료": set(), "진행 중": set(), "보류": set()}
    for i, st in enumerate(statuses):
        if st in by:
            by[st].add(6 + i)
    return {1: by["지연"], 2: by["완료"], 3: by["진행 중"], 4: by["보류"],
            "row_rule_columns": set(range(1, 8))}  # A..G


def expected_sheet3(codes):
    """rows 6..19 (14 rows: 12 codes + 2 blanks). priority 1 = 2nd+ occurrence in B (col 2);
    priority 2 = any occurrence of a duplicated code (whole row A:F)."""
    full = list(codes) + ["", ""]
    counts = Counter(x for x in full if x != "")
    dup_rows, repeat_rows = set(), set()
    seen = Counter()
    for i, code in enumerate(full):
        rr = 6 + i
        if code == "":
            continue
        if counts[code] > 1:
            dup_rows.add(rr)
        seen[code] += 1
        if seen[code] > 1:
            repeat_rows.add(rr)
    return {1: repeat_rows, 2: dup_rows}


def expected_sheet4(rows):
    m = budget_model(rows)
    over = {6 + i for i, d in enumerate(m["detail"]) if d["status"] == "초과"}
    warn = {6 + i for i, d in enumerate(m["detail"]) if d["status"] == "주의"}
    total = {16} if (m["total_budget"] > 0 and m["total_rate"] >= 0.9) else set()
    return m, over, warn, total


def cx(ws, ref):
    return ws[ref].value


def get_val(sol, sheet, ref):
    target_suffix = f"{sheet}'!{ref}".upper()
    for k, v in sol.items():
        if k.upper().endswith(target_suffix):
            try:
                return v.value[0, 0]
            except Exception:
                return v
    raise KeyError(f"{sheet}!{ref} not found")


PII_PATTERNS = {
    "email": re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
    "mobile": re.compile(r"01[016789][-. ]?\d{3,4}[-. ]?\d{4}"),
    "rrn": re.compile(r"\d{6}-[1-4]\d{6}"),
    "url": re.compile(r"https?://"),
    "owner": re.compile(r"민욱|정민욱|민지|gripcorp|alsdnrdl|uk777|J-MU|8505", re.I),
}
ERRORS = ("#DIV/0!", "#VALUE!", "#NAME?", "#REF!", "#N/A", "#NUM!", "#NULL!", "Err:")


def apply_edits(src, dst, edits):
    wb = openpyxl.load_workbook(src)
    for sheet, cells in edits.items():
        ws = wb[sheet]
        for ref, val in cells.items():
            ws[ref] = val
    wb.save(dst)


def check_sheet_cf(wb, sheet, exp_by_priority, check_rows, failures, label, check_counter, cols_note=None):
    """Compare simulate_cf() results with independent expectations over whole rows."""
    ws = wb[sheet]
    applied, data_bars = simulate_cf(ws)
    # rows coloured (any cell in the row got the priority)
    for prio, exp_rows in exp_by_priority.items():
        got_rows = rows_with_priority(applied, prio)
        check_counter[0] += 1
        if got_rows != exp_rows:
            failures.append((label, sheet, f"priority {prio} rows", sorted(exp_rows), sorted(got_rows)))
    return applied, data_bars


def recalc_sheet4(path, wb):
    """Run the `formulas` engine on path and return (model, overrides for D6:F16)."""
    import formulas
    rows = [(wb[SH4][f"A{6 + i}"].value, wb[SH4][f"B{6 + i}"].value, wb[SH4][f"C{6 + i}"].value) for i in range(10)]
    model = budget_model(rows)
    xl = formulas.ExcelModel().loads(str(path)).finish()
    sol = xl.calculate()
    overrides = {}
    for i, d in enumerate(model["detail"]):
        rr = 6 + i
        overrides[(rr, 4)] = d["remain"]
        overrides[(rr, 5)] = d["rate"]
        overrides[(rr, 6)] = d["status"]
    overrides[(16, 2)] = model["total_budget"]
    overrides[(16, 3)] = model["total_spent"]
    overrides[(16, 4)] = model["total_remain"]
    overrides[(16, 5)] = model["total_rate"]
    overrides[(16, 6)] = model["total_status"]
    # cross-check the overrides against the engine output
    for i, d in enumerate(model["detail"]):
        rr = 6 + i
        got = str(get_val(sol, SH4, f"F{rr}"))
        assert (got if got != "None" else "") == d["status"], (rr, got, d["status"])
    assert str(get_val(sol, SH4, "F16")) == model["total_status"]
    return model, overrides


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(ROOT.parent / "tmp" / "conditional-formatting-verify.json"))
    args = ap.parse_args()

    import formulas

    wb = openpyxl.load_workbook(XLSX)
    total_checks = 0
    failures = []
    summary = {}

    def chk(cond, info):
        nonlocal total_checks
        total_checks += 1
        if not cond:
            failures.append(info)

    # ---------- 1. inventory ----------
    chk(wb.sheetnames == SHEETS, ("inventory", "sheetnames", wb.sheetnames, SHEETS))
    for name in SHEETS:
        wb[name]  # exists

    # ---------- 2. rule spec ----------
    rule_dump = {}
    for sheet, exp_rules in EXPECTED_RULES.items():
        ws = wb[sheet]
        actual = []
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                item = dict(priority=rule.priority, type=rule.type, ranges=str(cf.sqref))
                if rule.type == "expression":
                    item["formula"] = rule.formula[0]
                    item["fill"] = rule.dxf.fill.bgColor.rgb[-6:] if rule.dxf and rule.dxf.fill and rule.dxf.fill.bgColor else None
                    item["font"] = rule.dxf.font.color.rgb[-6:] if rule.dxf and rule.dxf.font and rule.dxf.font.color else None
                    item["bold"] = bool(rule.dxf.font.b) if rule.dxf and rule.dxf.font and rule.dxf.font.b else False
                elif rule.type == "dataBar":
                    item["bar_color"] = rule.dataBar.color.rgb[-6:]
                    item["bar_start"] = float(rule.dataBar.cfvo[0].val)
                    item["bar_end"] = float(rule.dataBar.cfvo[1].val)
                actual.append(item)
        actual.sort(key=lambda x: x["priority"])
        rule_dump[sheet] = actual
        chk(len(actual) == len(exp_rules), (sheet, "rule count", len(exp_rules), len(actual)))
        for exp, act in zip(exp_rules, actual):
            for key, val in exp.items():
                chk(act.get(key) == val, (sheet, f"rule p{exp['priority']} {key}", val, act.get(key)))

    # ---------- data validations ----------
    ws2 = wb[SH2]
    dvs = {str(dv.sqref): dv.formula1 for dv in ws2.data_validations.dataValidation}
    chk(dvs.get("D6:D17") == '"완료,진행 중,지연,보류"', ("dv", "D6:D17", dvs.get("D6:D17")))
    chk(dvs.get("F6:F17") == '"높음,보통,낮음"', ("dv", "F6:F17", dvs.get("F6:F17")))
    chk(len(ws2.data_validations.dataValidation) == 2, ("dv", "count", len(ws2.data_validations.dataValidation)))
    for sheet in (SH1, SH3, SH4):
        chk(len(wb[sheet].data_validations.dataValidation) == 0, ("dv", sheet, "unexpected dv"))

    # ---------- formula inventory on sheet 4 ----------
    ws4 = wb[SH4]
    formula_cells = sorted(c.coordinate for row in ws4.iter_rows() for c in row
                           if isinstance(c.value, str) and c.value.startswith("="))
    expected_formula_cells = sorted(
        [f"{col}{r}" for r in range(6, 16) for col in "DEF"] +
        ["B16", "C16", "D16", "E16", "F16", "B18", "B19"])
    chk(formula_cells == expected_formula_cells, ("formulas", "cell list", expected_formula_cells, formula_cells))
    summary["formula_cells"] = len(formula_cells)

    # also make sure sheets 2/3 hold no formulas (only values + rules)
    for sheet in (SH2, SH3):
        n_f = sum(1 for row in wb[sheet].iter_rows() for c in row
                  if isinstance(c.value, str) and c.value.startswith("="))
        chk(n_f == 0, ("formulas", sheet, "unexpected formulas", n_f))

    # ---------- 3. example data read back from the file ----------
    statuses_file = [wb[SH2][f"D{6 + i}"].value for i in range(12)]
    codes_file = [wb[SH3][f"B{6 + i}"].value for i in range(12)]
    budget_file = [(wb[SH4][f"A{6 + i}"].value, wb[SH4][f"B{6 + i}"].value, wb[SH4][f"C{6 + i}"].value) for i in range(10)]
    chk(statuses_file == EXAMPLE_STATUSES, ("data", "statuses", EXAMPLE_STATUSES, statuses_file))
    chk(codes_file == EXAMPLE_CODES, ("data", "codes", EXAMPLE_CODES, codes_file))
    chk(budget_file == EXAMPLE_BUDGET, ("data", "budget rows", EXAMPLE_BUDGET, budget_file))

    # ---------- 4. CF simulation: shipped example ----------
    counter = [0]
    applied2, bars2 = simulate_cf(ws2)
    exp2 = expected_sheet2(statuses_file)
    for prio in (1, 2, 3, 4):
        got_rows = rows_with_priority(applied2, prio)
        chk(got_rows == exp2[prio], (SH2, "example", f"priority {prio}", sorted(exp2[prio]), sorted(got_rows)))
        # whole row A..G coloured for those rows
        got_cells = {cell for cell, p in applied2.items() if p == prio}
        exp_cells = {(r, c) for r in exp2[prio] for c in range(1, 8)}
        chk(got_cells == exp_cells, (SH2, "example", f"priority {prio} cells", len(exp_cells), len(got_cells)))
    chk(len(applied2) == len(exp2[1] | exp2[2] | exp2[3] | exp2[4]) * 7, (SH2, "coloured cell total", len(applied2)))
    summary["sheet2_rows"] = {k: sorted(v) for k, v in exp2.items() if isinstance(k, int)}

    applied3, bars3 = simulate_cf(wb[SH3])
    exp3 = expected_sheet3(codes_file)
    for prio in (1, 2):
        got_rows = rows_with_priority(applied3, prio)
        chk(got_rows == exp3[prio], (SH3, "example", f"priority {prio}", sorted(exp3[prio]), sorted(got_rows)))
    chk(rows_with_priority(applied3, 1, cols={2}) == exp3[1], (SH3, "repeat only in col B", sorted(exp3[1])))
    chk(3 not in {p for p in applied3.values()} and 0 not in applied3, (SH3, "no other rule matched"))
    # blank rows 18-19 never coloured
    chk(all((r, c) not in applied3 for r in (18, 19) for c in range(1, 7)), (SH3, "blank rows uncoloured"))
    summary["sheet3_repeat_rows"] = sorted(exp3[1])
    summary["sheet3_dup_rows"] = sorted(exp3[2])

    # recalculate the shipped workbook with the `formulas` engine and build value overrides for D:F
    base_model, base_overrides = recalc_sheet4(XLSX, wb)
    exp4_model, exp4_over, exp4_warn, exp4_total = expected_sheet4(budget_file)
    chk(abs(base_model["total_rate"] - exp4_model["total_rate"]) < 1e-9, ("base", "model self-check"))
    applied4, bars4 = simulate_cf(wb[SH4], base_overrides)
    got_over = rows_with_priority(applied4, 1)
    got_warn = rows_with_priority(applied4, 2)
    got_total = rows_with_priority(applied4, 4)
    chk(got_over == exp4_over, (SH4, "example", "over rows", sorted(exp4_over), sorted(got_over)))
    chk(got_warn == exp4_warn, (SH4, "example", "warn rows", sorted(exp4_warn), sorted(got_warn)))
    chk(got_total == exp4_total, (SH4, "example", "total row warn", sorted(exp4_total), sorted(got_total)))
    chk(bars4 == [("E6:E15", 3)], (SH4, "data bar range", bars4))
    # whole row A..F coloured
    for prio, rows in ((1, exp4_over), (2, exp4_warn)):
        got_cells = {cell for cell, p in applied4.items() if p == prio}
        exp_cells = {(r, c) for r in rows for c in range(1, 7)}
        chk(got_cells == exp_cells, (SH4, "example", f"priority {prio} cells", len(exp_cells), len(got_cells)))
    summary["sheet4_over_rows"] = sorted(exp4_over)
    summary["sheet4_warn_rows"] = sorted(exp4_warn)

    # ---------- 5. formulas engine: shipped example + edited scenarios ----------
    scenarios = [
        ("BASE", {}),
        ("S4_OVER", {SH4: {"C11": 200000}}),
        ("S4_EDGE", {SH4: {"B15": 0, "C15": 5000, "C9": 80000, "C10": 90000, "C11": 60000}}),
        ("S4_ALL_ZERO", {SH4: {"B6": 0, "C6": 0}}),
        ("S2_EDIT", {SH2: {"D6": "지연", "D11": "완료", "D15": "진행 중", "D16": "보류"}}),
        ("S3_EDIT", {SH3: {"B6": "A-1042", "B9": "A-9999"}}),
    ]
    scenario_results = {}
    for name, edits in scenarios:
        tmp = tempfile.mkdtemp()
        p = os.path.join(tmp, "case.xlsx")
        shutil.copy(XLSX, p)
        if edits:
            apply_edits(XLSX, p, edits)
        wbt = openpyxl.load_workbook(p)

        if SH4 in edits:
            rows_t = [(wbt[SH4][f"A{6 + i}"].value, wbt[SH4][f"B{6 + i}"].value, wbt[SH4][f"C{6 + i}"].value) for i in range(10)]
            model = budget_model(rows_t)
            # engine
            xl = formulas.ExcelModel().loads(p).finish()
            sol = xl.calculate()
            for i, d in enumerate(model["detail"]):
                rr = 6 + i
                for col, exp in (("D", d["remain"]), ("E", d["rate"]), ("F", d["status"])):
                    got = get_val(sol, SH4, f"{col}{rr}")
                    if col == "F":
                        got_s = "" if got is None else str(got)
                        chk(got_s == exp, (name, f"F{rr}", exp, got_s))
                    else:
                        chk(abs(float(got) - float(exp)) < 1e-6, (name, f"{col}{rr}", exp, got))
            for col, exp in (("B16", model["total_budget"]), ("C16", model["total_spent"]),
                             ("D16", model["total_remain"]), ("E16", model["total_rate"])):
                got = get_val(sol, SH4, col)
                chk(abs(float(got) - float(exp)) < 1e-6, (name, col, exp, got))
            chk(str(get_val(sol, SH4, "F16")) == model["total_status"], (name, "F16", model["total_status"], get_val(sol, SH4, "F16")))
            chk(str(get_val(sol, SH4, "B18")) == model["result_line"], (name, "B18", model["result_line"], get_val(sol, SH4, "B18")))
            chk(str(get_val(sol, SH4, "B19")) == model["count_line"], (name, "B19", model["count_line"], get_val(sol, SH4, "B19")))
            # every formula cell evaluated to a non-error value
            n_eval = 0
            for ref in expected_formula_cells:
                v = get_val(sol, SH4, ref)
                if v is None:
                    continue  # F15 "" blank status is returned as None/'' by the engine
                if isinstance(v, str) and any(v.startswith(e) for e in ERRORS):
                    chk(False, (name, "formula error", ref, v))
                n_eval += 1
            chk(n_eval >= 35, (name, "evaluated formula cells", ">=35", n_eval))
            # CF simulation on the edited file vs model statuses (E/F values supplied from the model)
            overrides = {}
            for i, d in enumerate(model["detail"]):
                rr = 6 + i
                overrides[(rr, 4)] = d["remain"]
                overrides[(rr, 5)] = d["rate"]
                overrides[(rr, 6)] = d["status"]
            overrides[(16, 2)] = model["total_budget"]
            overrides[(16, 3)] = model["total_spent"]
            overrides[(16, 4)] = model["total_remain"]
            overrides[(16, 5)] = model["total_rate"]
            overrides[(16, 6)] = model["total_status"]
            applied, _ = simulate_cf(wbt[SH4], overrides)
            over_rows = {6 + i for i, d in enumerate(model["detail"]) if d["status"] == "초과"}
            warn_rows = {6 + i for i, d in enumerate(model["detail"]) if d["status"] == "주의"}
            chk(rows_with_priority(applied, 1) == over_rows, (name, "CF over rows", sorted(over_rows), sorted(rows_with_priority(applied, 1))))
            chk(rows_with_priority(applied, 2) == warn_rows, (name, "CF warn rows", sorted(warn_rows), sorted(rows_with_priority(applied, 2))))
            total_warn = {16} if (model["total_budget"] > 0 and model["total_rate"] >= 0.9) else set()
            chk(rows_with_priority(applied, 4) == total_warn, (name, "CF total row", sorted(total_warn), sorted(rows_with_priority(applied, 4))))
            scenario_results[name] = dict(total_budget=model["total_budget"], total_spent=model["total_spent"],
                                          total_rate=round(model["total_rate"], 6), total_status=model["total_status"],
                                          result_line=model["result_line"], count_line=model["count_line"],
                                          over_rows=sorted(over_rows), warn_rows=sorted(warn_rows))

        if SH2 in edits:
            st = [wbt[SH2][f"D{6 + i}"].value for i in range(12)]
            applied, _ = simulate_cf(wbt[SH2])
            exp = expected_sheet2(st)
            for prio in (1, 2, 3, 4):
                chk(rows_with_priority(applied, prio) == exp[prio], (name, SH2, f"priority {prio}", sorted(exp[prio]), sorted(rows_with_priority(applied, prio))))
            chk(len(applied) == len(exp[1] | exp[2] | exp[3] | exp[4]) * 7, (name, SH2, "coloured cells", len(applied)))
            scenario_results[name] = {k: sorted(v) for k, v in exp.items() if isinstance(k, int)}

        if SH3 in edits:
            codes = [wbt[SH3][f"B{6 + i}"].value for i in range(12)]
            applied, _ = simulate_cf(wbt[SH3])
            exp = expected_sheet3(codes)
            for prio in (1, 2):
                chk(rows_with_priority(applied, prio) == exp[prio], (name, SH3, f"priority {prio}", sorted(exp[prio]), sorted(rows_with_priority(applied, prio))))
            scenario_results[name] = {k: sorted(v) for k, v in exp.items()}

        shutil.rmtree(tmp, ignore_errors=True)

    # ---------- base example: engine values match model ----------
    xl = formulas.ExcelModel().loads(str(XLSX)).finish()
    sol = xl.calculate()
    for i, d in enumerate(base_model["detail"]):
        rr = 6 + i
        for col, exp in (("D", d["remain"]), ("E", d["rate"])):
            got = get_val(sol, SH4, f"{col}{rr}")
            chk(abs(float(got) - float(exp)) < 1e-6, ("BASE", f"{col}{rr}", exp, got))
        chk(str(get_val(sol, SH4, f"F{rr}")) == d["status"], ("BASE", f"F{rr}", d["status"], get_val(sol, SH4, f"F{rr}")))
    for col, exp in (("B16", base_model["total_budget"]), ("C16", base_model["total_spent"]),
                     ("D16", base_model["total_remain"]), ("E16", base_model["total_rate"])):
        got = get_val(sol, SH4, col)
        chk(abs(float(got) - float(exp)) < 1e-6, ("BASE", col, exp, got))
    chk(str(get_val(sol, SH4, "F16")) == base_model["total_status"], ("BASE", "F16", base_model["total_status"], get_val(sol, SH4, "F16")))
    chk(str(get_val(sol, SH4, "B18")) == base_model["result_line"], ("BASE", "B18", base_model["result_line"], get_val(sol, SH4, "B18")))
    chk(str(get_val(sol, SH4, "B19")) == base_model["count_line"], ("BASE", "B19", base_model["count_line"], get_val(sol, SH4, "B19")))
    for ref in expected_formula_cells:
        v = get_val(sol, SH4, ref)
        if isinstance(v, str):
            chk(not any(v.startswith(e) for e in ERRORS), ("BASE", "formula error", ref, v))
    scenario_results["BASE"] = dict(total_budget=base_model["total_budget"], total_spent=base_model["total_spent"],
                                    total_rate=round(base_model["total_rate"], 6), total_status=base_model["total_status"],
                                    result_line=base_model["result_line"], count_line=base_model["count_line"],
                                    over_rows=sorted(exp4_over), warn_rows=sorted(exp4_warn))

    # ---------- 6. PII scan ----------
    blobs = []
    for s in wb.worksheets:
        for row in s.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    blobs.append(c.value)
    blob = "\n".join(blobs)
    for pname, rx in PII_PATTERNS.items():
        hits = rx.findall(blob)
        chk(not hits, ("pii", pname, hits[:5]))
    summary["cell_strings"] = len(blobs)

    # ---------- report ----------
    print("==================================================")
    print(f"checks: {total_checks}, failures: {len(failures)}")
    if failures:
        for f in failures[:60]:
            print("  FAIL", f)
        sys.exit(1)

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump({"checks": total_checks, "failures": 0, "rules": rule_dump,
                   "summary": summary, "scenarios": scenario_results}, fh, ensure_ascii=False, indent=1)
    print("ALL PASS —", out_path)
    for name, res in scenario_results.items():
        print(" ", name, "→", res.get("result_line", res))


if __name__ == "__main__":
    main()

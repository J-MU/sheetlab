#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Create the English and Japanese editions of the SheetLab guide #4 and #5 workbooks.

The Korean workbooks stay the single source of layout, styles, rules and formulas.
This script loads each Korean .xlsx, renames sheets and defined names, swaps every
translated string / formula literal / validation text, applies localized number
formats and (for English, where the sample is in USD) localized sample amounts,
then saves the localized .xlsx next to the Korean one.

Config lives in scripts/i18n_cf.py and scripts/i18n_dropdown.py.

Usage (from the repository root):
    python3 scripts/localize_workbooks.py            # build all four
    python3 scripts/localize_workbooks.py --lang en  # one language
"""
import argparse
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))

import i18n_cf
import i18n_dropdown

ROOT = Path(__file__).resolve().parent.parent
DL = ROOT / "assets" / "downloads"

IDENT_RE = re.compile(r"[가-힣A-Za-z_][가-힣A-Za-z0-9_.]*")


def split_formula(f):
    """Yield (kind, text) pieces: ('str', content) for quoted literals, ('code', text) otherwise."""
    i, n = 0, len(f)
    buf = []
    while i < n:
        if f[i] == '"':
            if buf:
                yield "code", "".join(buf)
                buf = []
            j = i + 1
            content = []
            while j < n:
                if f[j] == '"':
                    if j + 1 < n and f[j + 1] == '"':
                        content.append('"')
                        j += 2
                        continue
                    break
                content.append(f[j])
                j += 1
            yield "str", "".join(content)
            i = j + 1
        else:
            buf.append(f[i])
            i += 1
    if buf:
        yield "code", "".join(buf)


def localize_formula(f, cfg):
    """Translate a formula / validation expression / CF rule."""
    fm = cfg.get("formulas", {})
    names = cfg.get("names", {})
    out = []
    for kind, text in split_formula(f):
        if kind == "str":
            new = fm.get(text, text)
            out.append('"' + new.replace('"', '""') + '"')
        else:
            code = text

            def repl(m):
                tok = m.group(0)
                if tok in names:
                    return names[tok]
                return tok

            # never touch function names or cell refs: mapping keys are Korean names only
            out.append(IDENT_RE.sub(repl, code))
    return "".join(out)


def localize_text(s, cfg):
    txt = cfg.get("text", {})
    if s in txt:
        return txt[s]
    return None


def localize_workbook(src, dst, cfg):
    wb = openpyxl.load_workbook(src)
    text = cfg.get("text", {})
    missing = set()

    # ---- 0. language-specific summary formulas (sentence structure differs) ----
    for ko_title, cells in cfg.get("summary_formulas", {}).items():
        ws = wb[ko_title]
        for ref, formula in cells.items():
            ws[ref] = formula

    # ---- 1. sheet names ----
    for ws in wb.worksheets:
        old = ws.title
        if old in cfg["sheets"]:
            ws.title = cfg["sheets"][old]

    # ---- 2. defined names ----
    name_map = cfg.get("names", {})
    if name_map and len(wb.defined_names):
        old_defs = [(dn.name, dn.attr_text) for dn in list(wb.defined_names.values())]
        for dn in list(wb.defined_names.values()):
            del wb.defined_names[dn.name]
        for old_name, attr in old_defs:
            new_name = name_map.get(old_name, old_name)
            attr2 = attr
            for ko_sheet, new_sheet in cfg["sheets"].items():
                attr2 = attr2.replace(f"'{ko_sheet}'!", f"'{new_sheet}'!")
            wb.defined_names.add(DefinedName(new_name, attr_text=attr2))

    # ---- 3. cells ----
    num_over = cfg.get("numeric", {})
    divide = cfg.get("divide", {})
    won_fmt = cfg.get("won_fmt")
    for ws in wb.worksheets:
        ko_title = next((k for k, v in cfg["sheets"].items() if v == ws.title), ws.title)
        overrides = num_over.get(ko_title, {})
        div_cols = divide.get(ko_title, {})
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if won_fmt and isinstance(c.number_format, str) and "원" in c.number_format:
                    c.number_format = c.number_format.replace('#,##0"원"', won_fmt)
                if v is None:
                    continue
                if c.data_type == "f" and isinstance(v, str):
                    c.value = localize_formula(v, cfg)
                    continue
                if isinstance(v, str):
                    new = text.get(v)
                    if new is None:
                        if re.search(r"[가-힣]", v):
                            missing.add(v)
                        new = v
                    old_dt = c.data_type
                    c.value = new
                    if old_dt == "s":
                        c.data_type = "s"
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    spec = div_cols.get(c.column_letter)
                    if spec is not None:
                        d, first, last = spec if isinstance(spec, tuple) else (spec, 6, 15)
                    else:
                        d, first, last = 1, 0, 0
                    if c.column_letter in div_cols and first <= c.row <= last:
                        if d != 1:
                            if v % d == 0:
                                c.value = v // d
                            else:
                                c.value = round(v / d, 2)
                if won_fmt and isinstance(c.number_format, str) and "원" in c.number_format:
                    c.number_format = c.number_format.replace('#,##0"원"', won_fmt)
        for ref, val in overrides.items():
            if val is not None:
                ws[ref] = val

    # ---- 4. data validations ----
    dv_attrs = ("errorTitle", "error", "promptTitle", "prompt")
    for ws in wb.worksheets:
        for dv in ws.data_validations.dataValidation:
            for attr in ("formula1", "formula2"):
                val = getattr(dv, attr)
                if isinstance(val, str) and val:
                    setattr(dv, attr, localize_formula(val, cfg))
            for attr in dv_attrs:
                val = getattr(dv, attr)
                if isinstance(val, str) and val:
                    new = text.get(val)
                    if new is None:
                        if re.search(r"[가-힣]", val):
                            missing.add(val)
                        new = val
                    setattr(dv, attr, new)

    # ---- 5. conditional-formatting rule formulas ----
    for ws in wb.worksheets:
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                if rule.type == "expression" and rule.formula:
                    rule.formula = [localize_formula(x, cfg) for x in rule.formula]

    # ---- 6. workbook properties ----
    props = cfg.get("props", {})
    for k, v in props.items():
        setattr(wb.properties, k, v)

    wb.save(dst)

    # ---- 7. report leftovers ----
    left = sorted(missing)
    print(f"  wrote {dst.relative_to(ROOT)} ({dst.stat().st_size:,} bytes); untranslated strings: {len(left)}")
    for s in left[:40]:
        print("   MISS:", repr(s[:120]))
    return left


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lang", choices=["en", "ja"], action="append")
    args = ap.parse_args()
    langs = args.lang or ["en", "ja"]
    jobs = [
        ("conditional-formatting-practice.xlsx", "conditional-formatting-practice-{}.xlsx", i18n_cf.LANG),
        ("dropdown-dependent-practice.xlsx", "dropdown-dependent-practice-{}.xlsx", i18n_dropdown.LANG),
    ]
    bad = 0
    for src_name, dst_pat, langmap in jobs:
        for lang in langs:
            print(f"[{src_name} → {lang}]")
            left = localize_workbook(DL / src_name, DL / dst_pat.format(lang), langmap[lang])
            bad += len(left)
    if bad:
        print(f"WARNING: {bad} untranslated Korean strings remain")
        sys.exit(1)


if __name__ == "__main__":
    main()

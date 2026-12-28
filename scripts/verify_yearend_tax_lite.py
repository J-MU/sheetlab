# -*- coding: utf-8 -*-
"""Independent verification of assets/downloads/yearend-tax-2026-calculator-lite.xlsx.

- Evaluates the workbook with the `formulas` engine (real Excel formula evaluation).
- Re-implements every 2026 rule independently in plain Python and compares every calculated cell.
- Runs the shipped example plus 4 extra scenarios (low income, family, high income, zero-credit edge).
- Checks that no personal information of the owner is present in the workbook.

Usage:  python3 scripts/verify_yearend_tax_lite.py [--out path.json]
"""
import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "assets" / "downloads" / "yearend-tax-2026-calculator-lite.xlsx"
SH = "2_환급_간이계산기"

INPUT_CELLS = {
    "S": "B7", "paid_tax": "B8", "base_n": "B9", "nat_pension": "B10", "health_ins": "B11",
    "card": "B12", "check": "B13", "market": "B14", "transit": "B15", "culture": "B16",
    "children_card": "B17", "pension_sav": "B18", "retire_pension": "B19", "rent_ok": "B20",
    "rent": "B21", "insurance": "B22", "medical_self": "B23", "edu_self": "B24",
    "edu_k12": "B25", "edu_k12_n": "B26", "child_tax": "B27", "married": "B28",
    "donation": "B29", "hometown": "B30", "cheongyak": "B31", "cheongyak_ok": "B32",
}

CELLS = {
    "wd": "B36", "personal": "B37", "pen_ins": "B38", "special": "B39", "housing_savings": "B40",
    "min_use": "B42", "card_total": "B43", "card_avail": "B44", "base_cap": "B45", "basic": "B46",
    "add_target": "B47", "add_cap": "B48", "add": "B49", "card": "B50", "composite_excess": "B51",
    "tax_base": "B52", "computed_tax": "B56", "earned_credit": "B57", "child_credit": "B58",
    "marriage": "B59", "elig": "B60", "pension_credit": "B61", "rent_credit": "B62",
    "ins_credit": "B63", "medical_credit": "B64", "edu_credit": "B65", "donation_credit": "B66",
    "hometown_credit": "B67", "standard_credit": "B68", "total_credits": "B69", "determined": "B70",
    "local": "B71", "total_tax": "B72", "paid": "B76", "paid_local": "B77", "total_paid": "B78",
    "diff": "B79", "eff_rate": "B81",
}


def xl_round(x):
    """Excel ROUND(): half away from zero (Python round() is banker's rounding)."""
    return int(x + 0.5) if x >= 0 else -int(-x + 0.5)


def py_model(v):
    """Independent Python re-implementation of the 2026 lite rules (all in 원)."""
    S = v["S"]

    # 근로소득공제
    if S <= 5_000_000:
        wd = S * 0.70
    elif S <= 15_000_000:
        wd = 3_500_000 + (S - 5_000_000) * 0.40
    elif S <= 45_000_000:
        wd = 7_500_000 + (S - 15_000_000) * 0.15
    elif S <= 100_000_000:
        wd = 12_000_000 + (S - 45_000_000) * 0.05
    else:
        wd = 14_750_000 + (S - 100_000_000) * 0.02
    wd = min(S, 20_000_000, wd)

    personal = v["base_n"] * 1_500_000
    pen_ins = v["nat_pension"]
    special = v["health_ins"]
    housing_savings = min(v["cheongyak"], 3_000_000) * 0.40 if (v["cheongyak_ok"] == "예" and S <= 70_000_000) else 0

    A, B2, C, D, E = v["card"], v["check"], v["market"], v["transit"], v["culture"]
    T = S * 0.25
    cult_rate = 0.30 if S <= 70_000_000 else 0.15
    cult_in_th = E if S <= 70_000_000 else 0
    if T <= 0:
        excl = 0
    elif A >= T:
        excl = T * 0.15
    elif A + B2 + cult_in_th >= T:
        excl = A * 0.15 + (T - A) * 0.30
    elif A + B2 + cult_in_th + C + D >= T:
        excl = A * 0.15 + (B2 + cult_in_th) * 0.30 + (T - A - B2 - cult_in_th) * 0.40
    else:
        excl = A * 0.15 + B2 * 0.30 + E * cult_rate + C * 0.40 + D * 0.40
    card_avail = max(0.0, A * 0.15 + B2 * 0.30 + E * cult_rate + C * 0.40 + D * 0.40 - excl)

    base_cap = 3_000_000 if S <= 70_000_000 else 2_500_000
    ch = min(max(v["children_card"], 0), 2)
    if ch == 1:
        base_cap += 500_000 if S <= 70_000_000 else 250_000
    elif ch >= 2:
        base_cap += 1_000_000 if S <= 70_000_000 else 500_000
    basic = min(card_avail, base_cap)
    add_target = C * 0.40 + D * 0.40 + (E * 0.30 if S <= 70_000_000 else 0)
    add_cap = 3_000_000 if S <= 70_000_000 else 2_000_000
    add = min(max(0.0, card_avail - basic), add_target, add_cap)
    card = basic + add

    composite_excess = max(0.0, housing_savings + card - 25_000_000)
    tax_base = max(0.0, S - wd - personal - pen_ins - special - housing_savings - card + composite_excess)

    brackets = [(14_000_000, 0.06, 0), (50_000_000, 0.15, 840_000), (88_000_000, 0.24, 6_240_000),
                (150_000_000, 0.35, 15_360_000), (300_000_000, 0.38, 37_060_000),
                (500_000_000, 0.40, 94_060_000), (1_000_000_000, 0.42, 174_060_000),
                (float("inf"), 0.45, 384_060_000)]
    lower = [0, 14_000_000, 50_000_000, 88_000_000, 150_000_000, 300_000_000, 500_000_000, 1_000_000_000]
    for i, (hi, rate, base) in enumerate(brackets):
        if tax_base <= hi:
            computed_tax = base + (tax_base - lower[i]) * rate
            break

    raw = computed_tax * 0.55 if computed_tax <= 1_300_000 else 715_000 + (computed_tax - 1_300_000) * 0.30
    if S <= 33_000_000:
        cap = 740_000
    elif S <= 70_000_000:
        cap = max(660_000, 740_000 - (S - 33_000_000) * 0.008)
    elif S <= 120_000_000:
        cap = max(500_000, 660_000 - (S - 70_000_000) * 0.5)
    else:
        cap = max(200_000, 500_000 - (S - 120_000_000) * 0.5)
    earned_credit = min(raw, cap)

    n = v["child_tax"]
    child_credit = 0 if n <= 0 else (250_000 if n == 1 else (550_000 if n == 2 else 550_000 + (n - 2) * 400_000))
    marriage = 500_000 if v["married"] == "예" else 0

    elig = min(v["pension_sav"], 6_000_000) + min(v["retire_pension"], max(0, 9_000_000 - min(v["pension_sav"], 6_000_000)))
    pen_rate = 0.15 if S <= 55_000_000 else 0.12
    pension_credit = elig * pen_rate

    if v["rent_ok"] == "예" and S <= 80_000_000:
        rent_credit = min(v["rent"], 10_000_000) * (0.17 if S <= 55_000_000 else 0.15)
    else:
        rent_credit = 0

    ins_credit = min(v["insurance"], 1_000_000) * 0.12
    medical_credit = max(0.0, v["medical_self"] - S * 0.03) * 0.15
    edu_credit = (v["edu_self"] + min(v["edu_k12"], v["edu_k12_n"] * 3_000_000)) * 0.15

    don = v["donation"]
    donation_credit = don * 0.15 if don <= 10_000_000 else 1_500_000 + (don - 10_000_000) * 0.30

    home = v["hometown"]
    if home <= 100_000:
        hometown_credit = home * 100 / 110
    elif home <= 200_000:
        hometown_credit = 100_000 * 100 / 110 + (home - 100_000) * 0.40
    else:
        hometown_credit = 100_000 * 100 / 110 + 100_000 * 0.40 + (home - 200_000) * 0.15

    special_credits = rent_credit + ins_credit + medical_credit + edu_credit + donation_credit
    standard_credit = 0 if special_credits >= 130_000 else 130_000 - special_credits

    total_credits = (earned_credit + child_credit + marriage + pension_credit + rent_credit + ins_credit +
                     medical_credit + edu_credit + donation_credit + hometown_credit + standard_credit)
    determined = max(0.0, computed_tax - total_credits)
    local = xl_round(determined * 0.1)
    total_tax = determined + local
    paid = v["paid_tax"]
    paid_local = xl_round(paid * 0.1)
    total_paid = paid + paid_local
    diff = total_paid - total_tax
    eff_rate = determined / S if S else 0

    # Excel TEXT(x,"#,##0") rounds half away from zero
    if diff >= 0:
        result_line = f"예상 환급 {xl_round(diff):,}원"
    else:
        result_line = f"예상 추가 납부 {xl_round(-diff):,}원"

    return dict(
        wd=wd, personal=personal, pen_ins=pen_ins, special=special, housing_savings=housing_savings,
        min_use=T, card_total=A + B2 + C + D + E, card_avail=card_avail, base_cap=base_cap, basic=basic,
        add_target=add_target, add_cap=add_cap, add=add, card=card, composite_excess=composite_excess,
        tax_base=tax_base, computed_tax=computed_tax, earned_credit=earned_credit, child_credit=child_credit,
        marriage=marriage, elig=elig, pension_credit=pension_credit, rent_credit=rent_credit,
        ins_credit=ins_credit, medical_credit=medical_credit, edu_credit=edu_credit,
        donation_credit=donation_credit, hometown_credit=hometown_credit, standard_credit=standard_credit,
        total_credits=total_credits, determined=determined, local=local, total_tax=total_tax,
        paid=paid, paid_local=paid_local, total_paid=total_paid, diff=diff, eff_rate=eff_rate,
        result_line=result_line,
    )


EXAMPLE = dict(S=50_000_000, paid_tax=1_700_000, base_n=1, nat_pension=2_250_000, health_ins=2_400_000,
               card=10_000_000, check=5_000_000, market=600_000, transit=1_200_000, culture=300_000,
               children_card=0, pension_sav=3_000_000, retire_pension=0, rent_ok="예", rent=6_000_000,
               insurance=600_000, medical_self=300_000, edu_self=0, edu_k12=0, edu_k12_n=0,
               child_tax=0, married="아니오", donation=0, hometown=100_000, cheongyak=2_400_000,
               cheongyak_ok="예")

SC_LOW = dict(EXAMPLE, S=30_000_000, paid_tax=350_000, base_n=1, nat_pension=1_350_000, health_ins=1_450_000,
              card=0, check=0, market=0, transit=0, culture=0, children_card=0, pension_sav=0,
              retire_pension=0, rent_ok="아니오", rent=0, insurance=0, medical_self=0, edu_self=0,
              edu_k12=0, edu_k12_n=0, child_tax=0, married="아니오", donation=0, hometown=0,
              cheongyak=0, cheongyak_ok="아니오")

SC_FAMILY = dict(EXAMPLE, S=62_000_000, paid_tax=3_200_000, base_n=3, nat_pension=2_790_000,
                 health_ins=3_000_000, card=15_000_000, check=8_000_000, market=1_500_000,
                 transit=1_800_000, culture=600_000, children_card=2, pension_sav=4_000_000,
                 retire_pension=3_000_000, rent_ok="예", rent=8_000_000, insurance=1_200_000,
                 medical_self=1_000_000, edu_self=0, edu_k12=3_600_000, edu_k12_n=2, child_tax=2,
                 married="예", donation=1_500_000, hometown=250_000, cheongyak=2_400_000, cheongyak_ok="예")

SC_HIGH = dict(EXAMPLE, S=85_000_000, paid_tax=8_000_000, base_n=2, nat_pension=3_800_000,
               health_ins=4_000_000, card=22_000_000, check=9_000_000, market=2_000_000,
               transit=2_400_000, culture=500_000, children_card=1, pension_sav=5_000_000,
               retire_pension=4_000_000, rent_ok="예", rent=10_000_000, insurance=1_500_000,
               medical_self=2_000_000, edu_self=3_000_000, edu_k12=6_000_000, edu_k12_n=1,
               child_tax=1, married="아니오", donation=12_000_000, hometown=1_000_000,
               cheongyak=3_000_000, cheongyak_ok="예")

SC_EDGE = dict(EXAMPLE, S=20_000_000, paid_tax=100_000, base_n=1, nat_pension=900_000, health_ins=900_000,
               card=1_500_000, check=500_000, market=0, transit=0, culture=0, children_card=0,
               pension_sav=0, retire_pension=0, rent_ok="아니오", rent=0, insurance=0, medical_self=0,
               edu_self=0, edu_k12=0, edu_k12_n=0, child_tax=0, married="아니오", donation=0,
               hometown=200_000, cheongyak=0, cheongyak_ok="아니오")

SCENARIOS = [("EXAMPLE", EXAMPLE), ("LOW_30M", SC_LOW), ("FAMILY_62M", SC_FAMILY),
             ("HIGH_85M", SC_HIGH), ("EDGE_20M", SC_EDGE)]

PII_PATTERNS = {
    "email": re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
    "mobile": re.compile(r"01[016789][-. ]?\d{3,4}[-. ]?\d{4}"),
    "rrn": re.compile(r"\d{6}-\d{7}"),
    "url": re.compile(r"https?://"),
}


def write_inputs(path, v):
    wb = openpyxl.load_workbook(path)
    ws = wb[SH]
    for k, ref in INPUT_CELLS.items():
        ws[ref] = v[k]
    wb.save(path)


def get_val(sol, sheet, ref):
    target_suffix = f"{sheet}'!{ref}".upper()
    for k, v in sol.items():
        if k.upper().endswith(target_suffix):
            try:
                return v.value[0, 0]
            except Exception:
                return v
    raise KeyError(f"{sheet}!{ref} not found")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(ROOT.parent / "tmp" / "yearend-tax-lite-verify.json"))
    args = ap.parse_args()

    import formulas

    total_checks = 0
    failures = []
    results = {}

    for name, v in SCENARIOS:
        tmp = tempfile.mkdtemp()
        p = os.path.join(tmp, "case.xlsx")
        shutil.copy(XLSX, p)
        write_inputs(p, v)
        py = py_model(v)
        xl = formulas.ExcelModel().loads(p).finish()
        sol = xl.calculate()
        results[name] = {k: (round(val, 4) if isinstance(val, float) else val) for k, val in py.items()}
        print(f"\n=== {name} ===")
        for key, ref in CELLS.items():
            expected = py[key]
            got = get_val(sol, SH, ref)
            try:
                got_f = float(got)
            except Exception:
                got_f = got
            ok = isinstance(got_f, (int, float)) and abs(float(got_f) - float(expected)) < 0.01
            total_checks += 1
            if not ok:
                failures.append((name, key, ref, expected, got))
                print(f"  FAIL {key:18s} {ref:4s} expected={expected:,.2f} got={got!r}")
        line = get_val(sol, SH, "B80")
        total_checks += 1
        if str(line) != py["result_line"]:
            failures.append((name, "result_line", "B80", py["result_line"], line))
            print(f"  FAIL result line expected={py['result_line']!r} got={line!r}")
        print("  결과 한 줄:", line, "| 결정세액:", f"{py['determined']:,.0f}",
              "| 세액공제 합계:", f"{py['total_credits']:,.2f}", "| 과세표준:", f"{py['tax_base']:,.0f}")
        shutil.rmtree(tmp, ignore_errors=True)

    # PII scan: the workbook XML should contain no emails, phone numbers, RRNs or URLs
    wb_text = []
    wb_check = openpyxl.load_workbook(XLSX)
    for s in wb_check.worksheets:
        for row in s.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    wb_text.append(c.value)
    blob = "\n".join(wb_text)
    found_pii = {name: rx.findall(blob) for name, rx in PII_PATTERNS.items() if rx.search(blob)}
    total_checks += 1
    if found_pii:
        failures.append(("workbook", "pii", "cells", {}, found_pii))

    # Data validation / sheet inventory check
    wb = wb_check
    total_checks += 1
    if wb.sheetnames != ["1_사용방법", "2_환급_간이계산기"]:
        failures.append(("workbook", "sheets", "-", ["1_사용방법", "2_환급_간이계산기"], wb.sheetnames))
    ws = wb[SH]
    dv_count = len(ws.data_validations.dataValidation)
    total_checks += 1
    if dv_count != 3:
        failures.append(("workbook", "data_validations", "-", 3, dv_count))

    print("\n==================================================")
    print(f"checks: {total_checks}, failures: {len(failures)}")
    if failures:
        for f in failures[:50]:
            print("  ", f)
        sys.exit(1)

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(results, fh, ensure_ascii=False, indent=1)
    print("ALL PASS —", out_path)


if __name__ == "__main__":
    main()

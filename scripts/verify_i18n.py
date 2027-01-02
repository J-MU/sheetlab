#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Independent verification of the localized (English / Japanese) SheetLab workbooks.

    assets/downloads/conditional-formatting-practice-en.xlsx  /  -ja.xlsx
    assets/downloads/dropdown-dependent-practice-en.xlsx      /  -ja.xlsx

What it checks, per workbook and language
  1. Structure parity with the Korean original: same sheets (renamed), same merged
     cells, same formula-cell positions per sheet, same validation/conditional-formatting
     ranges and priorities, same number of rows/columns.  A localization may change text
     and values, never the layout or the logic.
  2. No Korean characters left anywhere: cells, data-validation texts, CF rules, defined
     names, document properties.
  3. Every formula cell is evaluated with a standalone mini Excel engine (independent of
     the `formulas` package) and compared with a plain-Python model spelled out in this
     file, on the shipped example and on edited scenarios.
  4. The `formulas` engine recalculates the same scenarios and must agree (cells that need
     INDIRECT over a defined name are covered by the standalone engine only, as in the
     Korean verifier).
  5. Conditional-formatting rules: range, priority, formula text and colours against an
     expectation written out here (not imported from the builder), plus a per-cell
     simulation of the rules over the whole applied range.
  6. Data-validation rules: every field (range, type, operator, source, allow-blank, error
     and prompt texts) against an expectation, the stored values all pass, and negative
     controls (wrong word, other language, out-of-range date/number) are rejected.
  7. The localized sample data is consistent with the article: the totals quoted in the
     English/Japanese posts are recomputed here.
  8. No personal information (emails, phone numbers, IDs, URLs, owner tokens).

Usage:  python3 scripts/verify_i18n.py            # all four workbooks
        python3 scripts/verify_i18n.py --lang en
"""
import argparse
import json
import re
import sys
from collections import Counter
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))

from verify_dropdown_dependent import (  # noqa: E402  (reuse the verified engines)
    MiniExcel, Err, RangeVal, to_num, to_text, truthy, xround, norm_scalar,
    dv_accept, defined_range_values, match_value, sqref_cells,
    PII_PATTERNS, ERRORS, blank, get_val,
)
from verify_conditional_formatting import simulate_cf as sim_cf_full  # noqa: E402
import verify_dropdown_dependent as vdd  # noqa: E402

# The Korean verifier's tokenizer knows Hangul names only; the Japanese edition uses kanji/kana
# defined names (支出項目, ステータス一覧 …), so widen the non-ASCII name token.
vdd.TOKEN_RE = re.compile(r"""
    \s*(?:
      (?P<str>"(?:[^"]|"")*")
    | (?P<range>\$?[A-Z]{1,2}\$?\d+\s*:\s*\$?[A-Z]{1,2}\$?\d+)
    | (?P<ref>\$?[A-Z]{1,2}\$?\d+)
    | (?P<num>\d+(?:\.\d+)?)
    | (?P<op><>|>=|<=|[=<>()+\-*/,&])
    | (?P<name>[A-Za-z_][A-Za-z0-9_.]*)
    | (?P<kname>[^\x00-\x7F][^\s(),=<>+\-*/&"':]*)
    )""", re.X)
vdd._AST_CACHE.clear()
import i18n_cf
import i18n_dropdown

ROOT = Path(__file__).resolve().parent.parent
DL = ROOT / "assets" / "downloads"

HANGUL = re.compile(r"[가-힣]")

# ----------------------------------------------------------------------
# Standalone engine: MiniExcel + TEXT()
# ----------------------------------------------------------------------
class MiniExcelT(MiniExcel):
    def call(self, fn, args, sheet):
        if fn == "TEXT":
            v = self.ev(args[0], sheet)
            if isinstance(v, Err):
                return v
            fmt = to_text(self.ev(args[1], sheet)) if len(args) > 1 else ""
            return excel_text(to_num(v), fmt)
        return super().call(fn, args, sheet)


def excel_text(x, fmt):
    if isinstance(x, Err):
        return x
    if fmt == "#,##0":
        return f"{int(xround(x, 0)):,}"
    if fmt == "0.0%":
        v = xround(x * 100, 1)
        return f"{v:.1f}%"
    if fmt == "0%":
        return f"{xround(x * 100, 0):.0f}%"
    return str(x)


# ----------------------------------------------------------------------
# Independent models (localized labels spelled out here, not imported)
# ----------------------------------------------------------------------
STATUS_EN = {"Delayed": "Delayed", "Done": "Done", "In progress": "In progress", "On hold": "On hold"}
STATUS_JA = {"遅延": "遅延", "完了": "完了", "進行中": "進行中", "保留": "保留"}


def cf_status_words(lang):
    return STATUS_EN if lang == "en" else STATUS_JA


def budget_model(lang, rows):
    """rows: 10 x (name, budget, spent) -> localized detail/totals/status/result_line."""
    over_w, near_w, ok_w = ("Over", "Near", "OK") if lang == "en" else ("超過", "注意", "正常")
    detail = []
    for name, b, c in rows:
        rate = c / b if b > 0 else 0.0
        remain = b - c
        if b == 0:
            status = ""
        elif c > b:
            status = over_w
        elif rate >= 0.9:
            status = near_w
        else:
            status = ok_w
        detail.append(dict(name=name, budget=b, spent=c, remain=remain, rate=rate, status=status))
    tb = sum(r[1] for r in rows)
    tc = sum(r[2] for r in rows)
    trate = tc / tb if tb > 0 else 0.0
    if tb == 0:
        tstatus = ""
    elif tc > tb:
        tstatus = over_w
    elif trate >= 0.9:
        tstatus = near_w
    else:
        tstatus = ok_w
    if tc > tb:
        diff = tb and (tc - tb)
        result = (f"Over budget by ${int(xround(tc - tb, 0)):,} — trim your spending" if lang == "en"
                  else f"予算超過 {int(xround(tc - tb, 0)):,}円 — 支出を減らしましょう")
    else:
        spare = 0 if tb == 0 else 1 - trate
        result = (f"Within budget — ${int(xround(tb - tc, 0)):,} left ({excel_text(spare, '0.0%')} spare)"
                  if lang == "en" else
                  f"予算内 — {int(xround(tb - tc, 0)):,}円 残り({excel_text(spare, '0.0%')} 余裕)")
    n_over = sum(1 for d in detail if d["status"] == over_w)
    n_near = sum(1 for d in detail if d["status"] == near_w)
    n_ok = sum(1 for d in detail if d["status"] == ok_w)
    count_line = (f"{n_over} over · {n_near} near · {n_ok} OK" if lang == "en"
                  else f"{n_over}項目 超過 · {n_near}項目 注意 · {n_ok}項目 正常")
    return dict(detail=detail, total_budget=tb, total_spent=tc, total_remain=tb - tc, total_rate=trate,
                total_status=tstatus, result_line=result, count_line=count_line)


# ---- guide #4 expected rule spec, typed out per language -------------------
CF_RULES_EN = {
    "2_Row_Highlight": [
        dict(priority=1, ranges="A6:G17", formula='$D6="Delayed"', fill="FEE2E2", font="991B1B", bold=False),
        dict(priority=2, ranges="A6:G17", formula='$D6="Done"', fill="D1FAE5", font="065F46", bold=False),
        dict(priority=3, ranges="A6:G17", formula='$D6="In progress"', fill="DBEAFE", font="1D4ED8", bold=False),
        dict(priority=4, ranges="A6:G17", formula='$D6="On hold"', fill="E2E8F0", font="475569", bold=False),
    ],
    "3_Duplicates": [
        dict(priority=1, ranges="B6:B19", formula='AND($B6<>"",COUNTIF($B$6:$B6,$B6)>1)', fill="FEE2E2", font="991B1B", bold=True),
        dict(priority=2, ranges="A6:F19", formula='AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)', fill="FEF3C7", font="92400E", bold=False),
    ],
    "4_Budget_Alert": [
        dict(priority=1, ranges="A6:F15", formula="AND($B6>0,$C6>$B6)", fill="FEE2E2", font="991B1B", bold=True),
        dict(priority=2, ranges="A6:F15", formula="AND($B6>0,$E6>=0.9,$C6<=$B6)", fill="FEF3C7", font="92400E", bold=False),
        dict(priority=3, ranges="E6:E15", type="dataBar", bar_color="10B981", bar_start=0.0, bar_end=1.0),
        dict(priority=4, ranges="A16:F16", formula="AND($B$16>0,$E$16>=0.9)", fill="FEF3C7", font="92400E", bold=False),
    ],
}
CF_RULES_JA = {
    "2_行全体の色分け": [
        dict(priority=1, ranges="A6:G17", formula='$D6="遅延"', fill="FEE2E2", font="991B1B", bold=False),
        dict(priority=2, ranges="A6:G17", formula='$D6="完了"', fill="D1FAE5", font="065F46", bold=False),
        dict(priority=3, ranges="A6:G17", formula='$D6="進行中"', fill="DBEAFE", font="1D4ED8", bold=False),
        dict(priority=4, ranges="A6:G17", formula='$D6="保留"', fill="E2E8F0", font="475569", bold=False),
    ],
    "3_重複値": [
        dict(priority=1, ranges="B6:B19", formula='AND($B6<>"",COUNTIF($B$6:$B6,$B6)>1)', fill="FEE2E2", font="991B1B", bold=True),
        dict(priority=2, ranges="A6:F19", formula='AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)', fill="FEF3C7", font="92400E", bold=False),
    ],
    "4_予算オーバー警告": [
        dict(priority=1, ranges="A6:F15", formula="AND($B6>0,$C6>$B6)", fill="FEE2E2", font="991B1B", bold=True),
        dict(priority=2, ranges="A6:F15", formula="AND($B6>0,$E6>=0.9,$C6<=$B6)", fill="FEF3C7", font="92400E", bold=False),
        dict(priority=3, ranges="E6:E15", type="dataBar", bar_color="10B981", bar_start=0.0, bar_end=1.0),
        dict(priority=4, ranges="A16:F16", formula="AND($B$16>0,$E$16>=0.9)", fill="FEF3C7", font="92400E", bold=False),
    ],
}

CF_SAMPLE_EN = [
    ("Food", 700, 744), ("Transport & phone", 360, 336), ("Housing & utilities", 500, 500),
    ("Coffee & snacks", 160, 173), ("Shopping", 200, 184), ("Hobbies & culture", 120, 90),
    ("Health & fitness", 240, 240), ("Gifts & events", 100, 40), ("Subscriptions", 80, 77),
    ("Other", 100, 20),
]
CF_SAMPLE_JA = [
    ("食費", 35000, 37200), ("交通・通信", 18000, 16800), ("住居・管理費", 25000, 25000),
    ("カフェ・間食", 8000, 8650), ("ショッピング", 10000, 9200), ("趣味・文化", 6000, 4500),
    ("健康・運動", 12000, 12000), ("冠婚葬祭・贈り物", 5000, 2000), ("サブスク", 4000, 3850),
    ("その他", 5000, 1000),
]
CF_STATUSES_EN = ["Done", "Done", "In progress", "In progress", "In progress", "Delayed",
                  "Delayed", "Done", "Done", "On hold", "On hold", "Done"]
CF_STATUSES_JA = ["完了", "完了", "進行中", "進行中", "進行中", "遅延",
                  "遅延", "完了", "完了", "保留", "保留", "完了"]
CF_CODES = ["A-1031", "A-1042", "A-1036", "A-1055", "A-1049", "A-1042",
            "A-1058", "A-1063", "A-1055", "A-1070", "A-1074", "A-1042"]

# ---- guide #5 expected spec -------------------------------------------
DROP_SHEETS_EN = ["1_How_to_use", "2_Basic_Dropdown", "3_Dependent_Dropdown", "4_Input_Form", "5_Reference_Data"]
DROP_SHEETS_JA = ["1_使い方", "2_基本ドロップダウン", "3_連動ドロップダウン", "4_入力フォーム", "5_基準データ"]

DROP_NAMES_EN = {
    "ExpenseItem": ("'5_Reference_Data'!$A$7:$A$14", ["Food", "Transport", "Phone", "Housing",
                                                      "Books & training", "Medical", "Gifts & events", "Other"]),
    "ExpenseCode": ("'5_Reference_Data'!$B$7:$B$14", ["E-1001", "E-1002", "E-1003", "E-1004",
                                                      "E-1005", "E-1006", "E-1007", "E-1008"]),
    "ExpenseAccount": ("'5_Reference_Data'!$C$7:$C$14", ["Welfare expenses", "Travel & transport", "Phone",
                                                         "Rent paid", "Training", "Welfare expenses",
                                                         "Entertainment", "Miscellaneous"]),
    "ExpenseRate": ("'5_Reference_Data'!$D$7:$D$14", [0.1, 0, 0.1, 0, 0, 0, 0.1, 0.1]),
    "ExpenseEvidence": ("'5_Reference_Data'!$E$7:$E$14", ["Card slip", "Card slip", "Tax invoice", "Bank transfer",
                                                          "Receipt", "Receipt", "Tax invoice", "Simple receipt"]),
    "ExpenseTable": ("'5_Reference_Data'!$A$7:$F$14", None),
    "StatusList": ("'5_Reference_Data'!$A$18:$A$22", ["Received", "In review", "Approved", "Rejected", "Completed"]),
    "CategoryList": ("'5_Reference_Data'!$B$26:$E$26", ["Stationery", "IT", "Benefits", "Facilities"]),
    "Stationery": ("'5_Reference_Data'!$B$27:$B$30", ["Pens & pencils", "Paper & envelopes",
                                                      "Desk accessories", "Files & binders"]),
    "IT": ("'5_Reference_Data'!$C$27:$C$30", ["Monitors & peripherals", "Cables & adapters", "Storage", "Software"]),
    "Benefits": ("'5_Reference_Data'!$D$27:$D$30", ["Coffee & snacks", "Company events",
                                                    "Commuter support", "Health check"]),
    "Facilities": ("'5_Reference_Data'!$E$27:$E$30", ["Lighting", "Heating & cooling",
                                                      "Cleaning supplies", "Repairs"]),
}
DROP_NAMES_JA = {
    "支出項目": ("'5_基準データ'!$A$7:$A$14", ["食費", "交通費", "通信費", "住居・管理費",
                                               "書籍・研修", "医療・健康", "慶弔", "その他"]),
    "支出コード": ("'5_基準データ'!$B$7:$B$14", ["E-1001", "E-1002", "E-1003", "E-1004",
                                                 "E-1005", "E-1006", "E-1007", "E-1008"]),
    "支出勘定": ("'5_基準データ'!$C$7:$C$14", ["福利厚生費", "旅費交通費", "通信費", "支払家賃",
                                               "教育訓練費", "福利厚生費", "接待交際費", "雑費"]),
    "消費税率": ("'5_基準データ'!$D$7:$D$14", [0.1, 0, 0.1, 0, 0, 0, 0.1, 0.1]),
    "支出証憑": ("'5_基準データ'!$E$7:$E$14", ["カード伝票", "カード伝票", "請求書", "振込",
                                               "領収書", "領収書", "請求書", "簡易領収書"]),
    "支出表": ("'5_基準データ'!$A$7:$F$14", None),
    "ステータス一覧": ("'5_基準データ'!$A$18:$A$22", ["受付", "検討中", "承認", "差戻し", "完了"]),
    "大分類一覧": ("'5_基準データ'!$B$26:$E$26", ["事務用品", "情報機器", "福利厚生", "施設管理"]),
    "事務用品": ("'5_基準データ'!$B$27:$B$30", ["筆記具", "用紙・封筒", "デスク用品", "ファイル・バインダー"]),
    "情報機器": ("'5_基準データ'!$C$27:$C$30", ["モニター・周辺機器", "ケーブル・アダプター", "ストレージ", "ソフトウェア"]),
    "福利厚生": ("'5_基準データ'!$D$27:$D$30", ["コーヒー・お菓子", "社内イベント", "交通費補助", "健康診断"]),
    "施設管理": ("'5_基準データ'!$E$27:$E$30", ["照明", "空調", "清掃用品", "補修・修理"]),
}

# sample rows of guide #5 (localized item words; amounts are per language)
DROP_ITEMS_EN = ["Food", "Transport", "Phone", "Books & training", "Food", "Medical", "Gifts & events",
                 "Transport", "Housing", "Other"]
DROP_ITEMS_JA = ["食費", "交通費", "通信費", "書籍・研修", "食費", "医療・健康", "慶弔",
                 "交通費", "住居・管理費", "その他"]
DROP_SUPPLY_EN = [120, 550, 390, 280, 185, 150, 1000, 125, 2500, 90]   # net amounts in dollars
DROP_SUPPLY_JA = [12000, 55000, 39000, 28000, 18500, 15000, 100000, 12500, 250000, 9000]
DROP_AMOUNT_EN = [144, 318, 470, 189, 430, 556, 400, 320, 225, 590]   # form estimates in dollars
DROP_AMOUNT_JA = [14400, 31800, 47000, 18900, 43000, 55600, 40000, 32000, 22500, 59000]
DROP_UNIT_EN = [48, 159, 235, 189, 215, 139, 80, 320, 75, 590]
DROP_UNIT_JA = [4800, 15900, 23500, 18900, 21500, 13900, 8000, 32000, 7500, 59000]


def drop_model(lang, wb):
    """Localized Python model of sheets 2-5, driven by the workbook's own input cells."""
    s2, s3, s4, s5 = (wb[DROP_SHEETS_EN[1]] if lang == "en" else wb[DROP_SHEETS_JA[1]],
                      wb[DROP_SHEETS_EN[2]] if lang == "en" else wb[DROP_SHEETS_JA[2]],
                      wb[DROP_SHEETS_EN[3]] if lang == "en" else wb[DROP_SHEETS_JA[3]],
                      wb[DROP_SHEETS_EN[4]] if lang == "en" else wb[DROP_SHEETS_JA[4]])
    names = DROP_NAMES_EN if lang == "en" else DROP_NAMES_JA
    K = list(names)
    k_item, k_code, k_acct, k_rate, k_evid, k_table, k_status, k_catlist = K[:8]
    table = {}
    items = names[k_item][1]
    for i, item in enumerate(items):
        table[item] = dict(code=names[k_code][1][i], account=names[k_acct][1][i],
                           rate=names[k_rate][1][i], evidence=names[k_evid][1][i])
    out2, out3, out4 = {}, {}, {}
    vat_sum = net_sum = total_sum = 0
    for i in range(12):
        rr = 6 + i
        item = s2[f"C{rr}"].value
        amt = s2[f"H{rr}"].value
        if blank(item) or item not in table:
            d = e = f = g = ""
        else:
            rec = table[item]
            d, e, f, g = rec["code"], rec["account"], rec["evidence"], rec["rate"]
        out2[f"D{rr}"], out2[f"E{rr}"], out2[f"F{rr}"], out2[f"G{rr}"] = d, e, f, g
        if blank(amt) or g == "":
            out2[f"I{rr}"] = out2[f"J{rr}"] = ""
        else:
            vat = xround(amt * g, 0)
            out2[f"I{rr}"] = vat
            out2[f"J{rr}"] = amt + vat
    out2["H18"] = sum(s2[f"H{6 + i}"].value for i in range(12) if isinstance(s2[f"H{6 + i}"].value, (int, float)))
    out2["I18"] = sum(v for k, v in out2.items() if re.fullmatch(r"I\d+", k) and isinstance(v, (int, float)))
    out2["J18"] = sum(v for k, v in out2.items() if re.fullmatch(r"J\d+", k) and isinstance(v, (int, float)))

    status_ok = "Match" if lang == "en" else "一致"
    mismatch = "Category mismatch" if lang == "en" else "大分類と不一致"
    checkcat = "Check category" if lang == "en" else "大分類を確認"
    for i in range(12):
        rr = 6 + i
        cat, sub = s3[f"C{rr}"].value, s3[f"D{rr}"].value
        qty, unit = s3[f"F{rr}"].value, s3[f"G{rr}"].value
        out3[f"H{rr}"] = "" if (blank(qty) or blank(unit)) else qty * unit
        if blank(cat) or blank(sub):
            out3[f"I{rr}"] = ""
        elif cat not in names[k_catlist][1]:
            out3[f"I{rr}"] = checkcat
        elif sub in names[cat][1]:
            out3[f"I{rr}"] = status_ok
        else:
            out3[f"I{rr}"] = mismatch
    out3["H18"] = sum(v for k, v in out3.items() if re.fullmatch(r"H\d+", k) and isinstance(v, (int, float)))

    v_dup = "Duplicate request ID" if lang == "en" else "申請番号の重複"
    v_missing = "Missing required field" if lang == "en" else "必須項目の未入力"
    v_mis = "Category mismatch" if lang == "en" else "大分類・小分類の不一致"
    v_ok = "OK" if lang == "en" else "正常"
    rows4 = [tuple(s4[f"{c}{6 + i}"].value for c in "ABCDEFGH") for i in range(12)]
    cnt = Counter(r[0] for r in rows4 if not blank(r[0]))
    for i, r in enumerate(rows4):
        rr = 6 + i
        req = r[0]
        if blank(req):
            out4[f"I{rr}"] = ""
        elif cnt[req] > 1:
            out4[f"I{rr}"] = v_dup
        elif any(blank(x) for x in r[1:]):
            out4[f"I{rr}"] = v_missing
        elif r[2] not in names[k_catlist][1] or r[3] not in names[r[2]][1]:
            out4[f"I{rr}"] = v_mis
        else:
            out4[f"I{rr}"] = v_ok
    n = sum(1 for r in rows4 if not blank(r[0]))
    ok = sum(1 for v in out4.values() if v == v_ok)
    bad = sum(1 for v in out4.values() if v in (v_dup, v_missing, v_mis))
    out4["B19"] = (f"Requests {n} · OK {ok} · needs attention {bad}" if lang == "en"
                   else f"申請 {n}件 · チェック正常 {ok}件 · 要確認 {bad}件")
    out4["B20"] = sum(r[6] for r in rows4 if isinstance(r[6], (int, float)))
    rec, rev = ("Received", "In review") if lang == "en" else ("受付", "検討中")
    out4["E20"] = sum(1 for r in rows4 if r[7] in (rec, rev))
    out5 = {f"{c}32": 4 for c in "BCDE"}
    return {DROP_SHEETS_EN[1] if lang == "en" else DROP_SHEETS_JA[1]: out2,
            DROP_SHEETS_EN[2] if lang == "en" else DROP_SHEETS_JA[2]: out3,
            DROP_SHEETS_EN[3] if lang == "en" else DROP_SHEETS_JA[3]: out4,
            DROP_SHEETS_EN[4] if lang == "en" else DROP_SHEETS_JA[4]: out5}


def name_keys(lang):
    """Defined-name keys in table order (item, code, account, rate, evidence, table, status, catlist, cat...)."""
    return list((DROP_NAMES_EN if lang == "en" else DROP_NAMES_JA).keys())


def drop_dv_expected(lang):
    """Expected data-validation spec, typed out per language."""
    if lang == "en":
        return {
            "2_Basic_Dropdown": [
                dict(sqref="C6:C17", type="list", formula1="ExpenseItem", allow_blank=True, errorStyle="stop",
                     errorTitle="Pick from the list", error="Only items that are in the list can be entered.",
                     promptTitle="Expense item",
                     prompt="Pick from the list. The list changes the moment you edit 5_Reference_Data A7:A14."),
            ],
            "3_Dependent_Dropdown": [
                dict(sqref="C6:C17", type="list", formula1="CategoryList", allow_blank=True, errorStyle="stop",
                     errorTitle="Pick from the list",
                     error="Only Stationery, IT, Benefits or Facilities can be entered.",
                     promptTitle="Category", prompt="Pick a category and the subcategory list in column D follows it."),
                dict(sqref="D6:D17", type="list", formula1="INDIRECT($C6)", allow_blank=True, errorStyle="stop",
                     errorTitle="Choose a category first",
                     error="Pick the category in column C first, then choose from that list.",
                     promptTitle="Subcategory",
                     prompt="Only the subcategories of the selected category (Stationery etc.) appear."),
            ],
            "4_Input_Form": [
                dict(sqref="A6:A17", type="custom", formula1="COUNTIF($A$6:$A$17,A6)=1", allow_blank=False,
                     errorStyle="stop", errorTitle="This request ID already exists",
                     error="A request ID can be registered only once. Enter a new one such as REQ-011.",
                     promptTitle="Request ID", prompt="Enter a REQ-011 style ID once (no duplicates)."),
                dict(sqref="B6:B17", type="date", operator="between", formula1="46023", formula2="46752",
                     allow_blank=False, errorStyle="stop", errorTitle="Check the date",
                     error="Only dates between 2026-01-01 and 2027-12-31 are accepted.",
                     promptTitle="Request date", prompt="For example 2026-12-30 (a real date)."),
                dict(sqref="C6:C17", type="list", formula1="CategoryList", allow_blank=False, errorStyle="stop",
                     errorTitle="Choose a category", error="Choose Stationery, IT, Benefits or Facilities.",
                     promptTitle="Category", prompt="Pick the category first."),
                dict(sqref="D6:D17", type="list", formula1="INDIRECT($C6)", allow_blank=False, errorStyle="stop",
                     errorTitle="Choose a category first",
                     error="Pick the category in column C first, then choose from that list.",
                     promptTitle="Subcategory", prompt="Only subcategories of the category in column C appear."),
                dict(sqref="E6:E17", type="custom", formula1='AND(E6<>"",LEN(TRIM(E6))>=2)', allow_blank=False,
                     errorStyle="stop", errorTitle="Enter an item",
                     error="Enter at least 2 characters, blanks removed.",
                     promptTitle="Item", prompt="For example Gel pen 0.5 (12-pack)"),
                dict(sqref="F6:F17", type="whole", operator="between", formula1="1", formula2="99",
                     allow_blank=False, errorStyle="stop", errorTitle="Quantity 1\u201399",
                     error="Enter a whole number between 1 and 99.", promptTitle="Qty",
                     prompt="Whole number 1\u201399"),
                dict(sqref="G6:G17", type="decimal", operator="greaterThan", formula1="0", allow_blank=False,
                     errorStyle="stop", errorTitle="Check the amount",
                     error="Enter an estimated amount greater than 0 (whole currency units).",
                     promptTitle="Est. amount", prompt="A number in dollars (for example 144)"),
                dict(sqref="H6:H17", type="list", formula1="StatusList", allow_blank=False, errorStyle="stop",
                     errorTitle="Choose a status",
                     error="Only Received, In review, Approved, Rejected or Completed can be entered.",
                     promptTitle="Status", prompt="Received · In review · Approved · Rejected · Completed"),
            ],
        }
    return {
        "2_基本ドロップダウン": [
            dict(sqref="C6:C17", type="list", formula1="支出項目", allow_blank=True, errorStyle="stop",
                 errorTitle="リストから選んでください", error="項目はリストにある値のみ入力できます。",
                 promptTitle="支出項目",
                 prompt="リストから選んでください。リストは 5_基準データ A7:A14 を直せばすぐ変わります。"),
        ],
        "3_連動ドロップダウン": [
            dict(sqref="C6:C17", type="list", formula1="大分類一覧", allow_blank=True, errorStyle="stop",
                 errorTitle="リストから選んでください",
                 error="事務用品・情報機器・福利厚生・施設管理 のいずれか 1 つだけ入力できます。",
                 promptTitle="大分類", prompt="大分類を選ぶと D 列の小分類リストがそれに合わせて変わります。"),
            dict(sqref="D6:D17", type="list", formula1="INDIRECT($C6)", allow_blank=True, errorStyle="stop",
                 errorTitle="先に大分類を選んでください",
                 error="先に C 列の大分類を選び、そのリストから選んでください。",
                 promptTitle="小分類", prompt="選んだ大分類(事務用品など)の小分類だけがリストに出ます。"),
        ],
        "4_入力フォーム": [
            dict(sqref="A6:A17", type="custom", formula1="COUNTIF($A$6:$A$17,A6)=1", allow_blank=False,
                 errorStyle="stop", errorTitle="すでにある申請番号です",
                 error="申請番号は 1 回だけ登録できます。REQ-011 のような新しい番号を入力してください。",
                 promptTitle="申請番号", prompt="REQ-011 の形式で 1 回だけ入力してください(重複禁止)。"),
            dict(sqref="B6:B17", type="date", operator="between", formula1="46023", formula2="46752",
                 allow_blank=False, errorStyle="stop", errorTitle="日付を確認してください",
                 error="2026-01-01 〜 2027-12-31 の間の日付だけ入力できます。",
                 promptTitle="申請日", prompt="例: 2026-12-30(日付の形式)。"),
            dict(sqref="C6:C17", type="list", formula1="大分類一覧", allow_blank=False, errorStyle="stop",
                 errorTitle="大分類を選んでください", error="事務用品・情報機器・福利厚生・施設管理 から選んでください。",
                 promptTitle="大分類", prompt="先に大分類を選んでください。"),
            dict(sqref="D6:D17", type="list", formula1="INDIRECT($C6)", allow_blank=False, errorStyle="stop",
                 errorTitle="先に大分類を選んでください",
                 error="先に C 列の大分類を選び、そのリストから選んでください。",
                 promptTitle="小分類", prompt="C 列の大分類に合う小分類だけが出ます。"),
            dict(sqref="E6:E17", type="custom", formula1='AND(E6<>"",LEN(TRIM(E6))>=2)', allow_blank=False,
                 errorStyle="stop", errorTitle="品目を入力してください",
                 error="空白を除いて 2 文字以上で入力してください。",
                 promptTitle="品目", prompt="例: ジェルペン 0.5(12 本入)"),
            dict(sqref="F6:F17", type="whole", operator="between", formula1="1", formula2="99",
                 allow_blank=False, errorStyle="stop", errorTitle="数量は 1\u301c99",
                 error="1 から 99 までの整数で入力してください。", promptTitle="数量",
                 prompt="1\u301c99 の整数"),
            dict(sqref="G6:G17", type="decimal", operator="greaterThan", formula1="0", allow_blank=False,
                 errorStyle="stop", errorTitle="金額を確認してください",
                 error="予定金額は 0 より大きい数値で入力してください(円単位)。",
                 promptTitle="予定金額", prompt="通貨単位の数値(例: 14400)"),
            dict(sqref="H6:H17", type="list", formula1="ステータス一覧", allow_blank=False, errorStyle="stop",
                 errorTitle="ステータスを選んでください",
                 error="受付・検討中・承認・差戻し・完了 のいずれか 1 つだけ入力できます。",
                 promptTitle="ステータス", prompt="受付・検討中・承認・差戻し・完了"),
        ],
    }


# ----------------------------------------------------------------------
# helpers
# ----------------------------------------------------------------------
def cf_rules_of(ws):
    out = []
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            item = dict(priority=rule.priority, ranges=str(cf.sqref))
            if rule.type == "expression":
                item.update(type="expression", formula=rule.formula[0],
                            fill=rule.dxf.fill.bgColor.rgb[-6:] if rule.dxf and rule.dxf.fill else None,
                            font=rule.dxf.font.color.rgb[-6:] if rule.dxf and rule.dxf.font and rule.dxf.font.color else None,
                            bold=bool(rule.dxf.font.b) if rule.dxf and rule.dxf.font and rule.dxf.font.b else False)
            elif rule.type == "dataBar":
                item.update(type="dataBar", bar_color=rule.dataBar.color.rgb[-6:],
                            bar_start=float(rule.dataBar.cfvo[0].val), bar_end=float(rule.dataBar.cfvo[1].val))
            out.append(item)
    out.sort(key=lambda x: x["priority"])
    return out


def dv_rules_of(ws):
    out = []
    for dv in ws.data_validations.dataValidation:
        out.append(dict(sqref=str(dv.sqref), type=dv.type, operator=dv.operator, formula1=dv.formula1,
                        formula2=dv.formula2, allow_blank=bool(dv.allow_blank), errorStyle=dv.errorStyle,
                        errorTitle=dv.errorTitle, error=dv.error, promptTitle=dv.promptTitle, prompt=dv.prompt))
    return out


def sim_applied(ws, sheet, mx):
    """Run the worksheet's real CF rules with formula cells supplied by the mini engine."""
    overrides = {}
    for row in ws.iter_rows():
        for c in row:
            if c.data_type == "f":
                overrides[(c.row, c.column)] = mx.value(sheet, c.coordinate)
    applied, _bars = sim_cf_full(ws, overrides)
    return applied


def rows_with(applied, prio, cols=None):
    return {r for (r, c), p in applied.items() if p == prio and (cols is None or c in cols)}


def all_strings(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    yield ws.title, c.coordinate, c.value
        for dv in ws.data_validations.dataValidation:
            for a in ("errorTitle", "error", "promptTitle", "prompt", "formula1", "formula2"):
                v = getattr(dv, a)
                if isinstance(v, str):
                    yield ws.title, f"DV {dv.sqref} {a}", v
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                if rule.formula:
                    for f in rule.formula:
                        yield ws.title, f"CF {rule.priority}", f


def check_structure(chk, ko, loc, ko_sheets, loc_sheets):
    chk(list(loc.sheetnames) == loc_sheets, ("inventory", "sheet names", loc.sheetnames, loc_sheets))
    chk(len(ko.sheetnames) == len(loc.sheetnames), ("inventory", "sheet count"))
    for ks, ls in zip(ko_sheets, loc_sheets):
        kws, lws = ko[ks], loc[ls]
        chk(kws.dimensions == lws.dimensions, ("layout", ls, "dimensions", kws.dimensions, lws.dimensions))
        chk({str(r) for r in kws.merged_cells.ranges} == {str(r) for r in lws.merged_cells.ranges},
            ("layout", ls, "merged cells"))
        kf = sorted(c.coordinate for row in kws.iter_rows() for c in row if c.data_type == "f")
        lf = sorted(c.coordinate for row in lws.iter_rows() for c in row if c.data_type == "f")
        chk(kf == lf, ("layout", ls, "formula cells", len(kf), len(lf), sorted(set(kf) ^ set(lf))[:6]))
        kd = sorted((str(d.sqref), d.type) for d in kws.data_validations.dataValidation)
        ld = sorted((str(d.sqref), d.type) for d in lws.data_validations.dataValidation)
        chk(kd == ld, ("layout", ls, "validation ranges", kd, ld))
        kc = sorted((str(cf.sqref), r.priority, r.type) for cf in kws.conditional_formatting for r in cf.rules)
        lc = sorted((str(cf.sqref), r.priority, r.type) for cf in lws.conditional_formatting for r in cf.rules)
        chk(kc == lc, ("layout", ls, "cf ranges", kc, lc))
        # same text/number/date kind in every cell that is not a formula
        for row in kws.iter_rows():
            for c in row:
                if c.data_type == "f" or c.value is None:
                    continue
                other = lws[c.coordinate]
                kk = type(c.value).__name__
                lk = type(other.value).__name__
                ok = (kk == lk) or (kk in ("int", "float") and lk in ("int", "float"))
                if kk == "str" and lk == "str":
                    ok = True
                chk(ok, ("types", ls, c.coordinate, kk, lk, repr(c.value)[:20], repr(other.value)[:20]))


def check_no_hangul(chk, wb):
    hits = [(s, ref, v[:40]) for s, ref, v in all_strings(wb) if HANGUL.search(v)]
    for name in wb.defined_names:
        if HANGUL.search(name) or HANGUL.search(wb.defined_names[name].attr_text):
            hits.append(("names", name, wb.defined_names[name].attr_text))
    for attr in ("title", "subject", "description", "keywords", "category"):
        v = getattr(wb.properties, attr)
        if isinstance(v, str) and HANGUL.search(v) and attr != "category":
            hits.append(("props", attr, v))
    chk(not hits, ("localization", "korean text left", hits[:8]))


NAME_TOKEN = re.compile(r"[^\s(),=&<>+\-*/\"'!:$]+")


def mask_names(text, names):
    """Replace defined-name tokens with @NAME@ so formulas can be compared across languages."""
    for n in sorted(names, key=len, reverse=True):
        text = re.sub(r"(?<![A-Za-z0-9_$'!])" + re.escape(n) + r"(?![A-Za-z0-9_])", "@NAME@", text)
    return text


def check_formula_kinds(chk, ko, loc, ko_sheets, loc_sheets, ko_names=None, loc_names=None, skip=()):
    """Every formula keeps its functions/refs; only quoted words and defined names differ."""
    strip = re.compile(r'"[^"]*"')
    ko_names = ko_names or set()
    loc_names = loc_names or set()
    for ks, ls in zip(ko_sheets, loc_sheets):
        for row in ko[ks].iter_rows():
            for c in row:
                if c.data_type != "f" or (ls, c.coordinate) in skip:
                    continue
                a = mask_names(strip.sub('"X"', c.value), ko_names)
                b = mask_names(strip.sub('"X"', loc[ls][c.coordinate].value), loc_names)
                chk(a == b, ("formula", ls, c.coordinate, a, b))


def check_number_formats(chk, wb, lang):
    want = "$" if lang == "en" else "円"
    bad = []
    seen = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                fmt = c.number_format or ""
                if "원" in fmt:
                    bad.append((ws.title, c.coordinate, fmt))
                if want in fmt:
                    seen += 1
    chk(not bad, ("number format", "korean won left", bad[:6]))
    chk(seen > 0, ("number format", "localized currency used", seen))


# ----------------------------------------------------------------------
# guide #4
# ----------------------------------------------------------------------
def verify_cf(lang, out_acc):
    name = f"conditional-formatting-practice-{lang}.xlsx"
    path = DL / name
    ko = openpyxl.load_workbook(DL / "conditional-formatting-practice.xlsx")
    wb = openpyxl.load_workbook(path)
    ko_sheets = list(i18n_cf.SHEETS.keys())
    cfg = i18n_cf.LANG[lang]
    loc_sheets = [cfg["sheets"][s] for s in ko_sheets]
    checks = [0]
    fails = []

    def chk(cond, info):
        checks[0] += 1
        if not cond:
            fails.append(info)

    chk(bool(wb.calculation.fullCalcOnLoad), ("inventory", "fullCalcOnLoad"))
    check_structure(chk, ko, wb, ko_sheets, loc_sheets)
    check_no_hangul(chk, wb)
    check_formula_kinds(chk, ko, wb, ko_sheets, loc_sheets)
    check_number_formats(chk, wb, lang)

    # ---- CF rule spec ----
    exp_rules = CF_RULES_EN if lang == "en" else CF_RULES_JA
    for sheet, expected in exp_rules.items():
        got = cf_rules_of(wb[sheet])
        chk(len(got) == len(expected), (sheet, "rule count", len(expected), len(got)))
        for e, g in zip(expected, got):
            for k, v in e.items():
                chk(g.get(k) == v, (sheet, f"rule p{e['priority']} {k}", v, g.get(k)))

    # ---- status / priority words in the sheet-2 dropdown rule ----
    dv2 = {d["sqref"]: d for d in dv_rules_of(wb[loc_sheets[1]])}
    want_list = ('"Done,In progress,Delayed,On hold"' if lang == "en" else '"完了,進行中,遅延,保留"')
    want_prio = '"High,Medium,Low"' if lang == "en" else '"高,中,低"'
    chk(dv2["D6:D17"]["formula1"] == want_list, ("dv", "D6:D17 list", dv2["D6:D17"]["formula1"]))
    chk(dv2["F6:F17"]["formula1"] == want_prio, ("dv", "F6:F17 list", dv2["F6:F17"]["formula1"]))

    # ---- shipped data ----
    sample = CF_SAMPLE_EN if lang == "en" else CF_SAMPLE_JA
    statuses = CF_STATUSES_EN if lang == "en" else CF_STATUSES_JA
    s2, s3, s4 = (wb[loc_sheets[1]], wb[loc_sheets[2]], wb[loc_sheets[3]])
    file_rows = [(s4[f"A{6 + i}"].value, s4[f"B{6 + i}"].value, s4[f"C{6 + i}"].value) for i in range(10)]
    chk(file_rows == sample, ("data", "budget rows", sample, file_rows))
    chk([s2[f"D{6 + i}"].value for i in range(12)] == statuses, ("data", "statuses"))
    chk([s3[f"B{6 + i}"].value for i in range(12)] == CF_CODES, ("data", "codes"))
    # priorities column values are within the localized list
    prio_ok = ("High", "Medium", "Low") if lang == "en" else ("高", "中", "低")
    chk(all(s2[f"F{6 + i}"].value in prio_ok for i in range(12)), ("data", "priority values"))

    def run_scenario(label, edits):
        wb_c = openpyxl.load_workbook(path)
        for sheet, cells in edits.items():
            for ref, val in cells.items():
                wb_c[sheet][ref] = val
        mx = MiniExcelT(wb_c)
        s2c, s3c, s4c = wb_c[loc_sheets[1]], wb_c[loc_sheets[2]], wb_c[loc_sheets[3]]
        # --- sheet 2/3 CF simulation
        applied2 = sim_applied(s2c, loc_sheets[1], mx)
        by = {}
        for i in range(12):
            by.setdefault(s2c[f"D{6 + i}"].value, set()).add(6 + i)
        exp_prio = {1: by.get("Delayed" if lang == "en" else "遅延", set()),
                    2: by.get("Done" if lang == "en" else "完了", set()),
                    3: by.get("In progress" if lang == "en" else "進行中", set()),
                    4: by.get("On hold" if lang == "en" else "保留", set())}
        for prio, exp_rows in exp_prio.items():
            chk(rows_with(applied2, prio) == exp_rows, (label, loc_sheets[1], f"priority {prio} rows",
                                                        sorted(exp_rows), sorted(rows_with(applied2, prio))))
        applied3 = sim_applied(s3c, loc_sheets[2], mx)
        codes = [s3c[f"B{6 + i}"].value for i in range(12)] + ["", ""]
        counts = Counter(x for x in codes if x)
        dup_rows, repeat_rows, seen = set(), set(), Counter()
        for i, code in enumerate(codes):
            if not code:
                continue
            rr = 6 + i
            if counts[code] > 1:
                dup_rows.add(rr)
            seen[code] += 1
            if seen[code] > 1:
                repeat_rows.add(rr)
        chk(rows_with(applied3, 1) == repeat_rows, (label, loc_sheets[2], "repeat rows", sorted(repeat_rows),
                                                    sorted(rows_with(applied3, 1))))
        chk(rows_with(applied3, 2) == dup_rows, (label, loc_sheets[2], "dup rows", sorted(dup_rows),
                                                 sorted(rows_with(applied3, 2))))
        chk(all((r, c) not in applied3 for r in (18, 19) for c in range(1, 7)), (label, "blank rows uncoloured"))
        # --- sheet 4: every formula cell vs the independent model
        rows = [(s4c[f"A{6 + i}"].value, s4c[f"B{6 + i}"].value, s4c[f"C{6 + i}"].value) for i in range(10)]
        m = budget_model(lang, rows)
        for i, d in enumerate(m["detail"]):
            rr = 6 + i
            for ref, exp in ((f"D{rr}", d["remain"]), (f"E{rr}", d["rate"]), (f"F{rr}", d["status"])):
                got = mx.value(loc_sheets[3], ref)
                ok = match_value(got, exp) if isinstance(exp, str) else (
                    isinstance(got, (int, float)) and abs(got - exp) < 1e-9)
                chk(ok, (label, ref, exp, got))
        for ref, exp in (("B16", m["total_budget"]), ("C16", m["total_spent"]), ("D16", m["total_remain"]),
                         ("E16", m["total_rate"])):
            got = mx.value(loc_sheets[3], ref)
            chk(isinstance(got, (int, float)) and abs(got - exp) < 1e-9, (label, ref, exp, got))
        for ref, exp in (("F16", m["total_status"]), ("B18", m["result_line"]), ("B19", m["count_line"])):
            got = mx.value(loc_sheets[3], ref)
            chk(match_value(got, exp), (label, ref, exp, got))
        # --- `formulas` engine cross-check
        import formulas
        import tempfile, shutil, os
        tmp = tempfile.mkdtemp()
        p = os.path.join(tmp, "case.xlsx")
        shutil.copy(path, p)
        if edits:
            wbt = openpyxl.load_workbook(p)
            for sheet, cells in edits.items():
                for ref, val in cells.items():
                    wbt[sheet][ref] = val
            wbt.save(p)
        sol = formulas.ExcelModel().loads(p).finish().calculate()
        for ref in [f"{c}{r}" for r in range(6, 16) for c in "DEF"] + ["B16", "C16", "D16", "E16", "F16", "B18", "B19"]:
            got = get_val(sol, loc_sheets[3], ref)
            if isinstance(got, str):
                chk(not any(got.startswith(e) for e in ERRORS), (label, "engine error", ref, got))
        for i, d in enumerate(m["detail"]):
            rr = 6 + i
            chk(str(get_val(sol, loc_sheets[3], f"F{rr}")) == d["status"],
                (label, "engine", f"F{rr}", d["status"], get_val(sol, loc_sheets[3], f"F{rr}")))
            chk(abs(float(get_val(sol, loc_sheets[3], f"E{rr}")) - d["rate"]) < 1e-9, (label, "engine", f"E{rr}"))
        chk(abs(float(get_val(sol, loc_sheets[3], "E16")) - m["total_rate"]) < 1e-9, (label, "engine E16"))
        chk(str(get_val(sol, loc_sheets[3], "B18")) == m["result_line"], (label, "engine B18", m["result_line"],
                                                                          get_val(sol, loc_sheets[3], "B18")))
        chk(str(get_val(sol, loc_sheets[3], "B19")) == m["count_line"], (label, "engine B19", m["count_line"],
                                                                         get_val(sol, loc_sheets[3], "B19")))
        shutil.rmtree(tmp, ignore_errors=True)
        return m

    base = run_scenario("BASE", {})
    over = run_scenario("OVER", {loc_sheets[3]: {"C11": (900 if lang == "en" else 9000)}})
    zero = run_scenario("ZERO", {loc_sheets[3]: {"B15": 0, "C15": (50 if lang == "en" else 500)}})
    st = run_scenario("STATUS", {loc_sheets[1]: {"D6": ("Delayed" if lang == "en" else "遅延")}})
    dup = run_scenario("DUP", {loc_sheets[2]: {"B6": "A-1042"}})

    # quoted totals for the article
    chk(base["total_budget"] == (2560 if lang == "en" else 128000), ("article", "total budget", base["total_budget"]))
    chk(base["total_spent"] == (2404 if lang == "en" else 120200), ("article", "total spent"))
    chk(abs(base["total_rate"] - 0.9390625) < 1e-9, ("article", "total rate"))
    chk(base["total_remain"] == (156 if lang == "en" else 7800), ("article", "remaining"))
    chk(over["detail"][5]["status"] == ("Over" if lang == "en" else "超過"), ("article", "C11 over"))
    chk(zero["detail"][9]["status"] == "", ("article", "zero budget row is blank"))
    chk(st["total_spent"] == base["total_spent"], ("article", "status edit leaves totals alone"))

    # ---- DV acceptance + negative controls ----
    mx = MiniExcelT(wb)
    dv_spec = {d["sqref"]: d for d in dv_rules_of(s2)}
    accepted = 0
    for (r, c) in sqref_cells("D6:D17"):
        val = s2.cell(r, c).value
        ok, why = dv_accept(wb, mx, dv_spec["D6:D17"], loc_sheets[1], r, c, val, f"D{r}")
        chk(ok, (loc_sheets[1], "status accepted", val, why))
        accepted += 1
    for (r, c) in sqref_cells("F6:F17"):
        val = s2.cell(r, c).value
        ok, why = dv_accept(wb, mx, dv_spec["F6:F17"], loc_sheets[1], r, c, val, f"F{r}")
        chk(ok, (loc_sheets[1], "priority accepted", val, why))
        accepted += 1
    chk(accepted == 24, ("dv", "accepted cells", 24, accepted))

    def ctl(ref, value, rule, expect_ok, label):
        old = s2[ref].value
        s2[ref] = value
        mx.memo.clear()
        ok, why = dv_accept(wb, mx, rule, loc_sheets[1], s2[ref].row, s2[ref].column, value, ref)
        s2[ref] = old
        mx.memo.clear()
        chk(ok is expect_ok, ("control", label, expect_ok, ok, why))

    ctl("D6", ("Delayed" if lang == "en" else "遅延"), dv_spec["D6:D17"], True, "localized status accepted")
    if lang == "en":
        ctl("D6", "done", dv_spec["D6:D17"], True, "case-insensitive Done accepted")
    ctl("D6", "Blocked", dv_spec["D6:D17"], False, "unknown status rejected")
    ctl("D6", "지연", dv_spec["D6:D17"], False, "korean status rejected")
    ctl("F6", "高" if lang == "en" else "High", dv_spec["F6:F17"], False, "other-language priority rejected")
    ctl("F6", "High" if lang == "en" else "高", dv_spec["F6:F17"], True, "localized priority accepted")

    # ---- PII ----
    blob = "\n".join([v for _s, _r, v in all_strings(wb)] + list(wb.defined_names))
    for pname, rx in PII_PATTERNS.items():
        chk(not rx.findall(blob), ("pii", pname, rx.findall(blob)[:3]))

    out_acc[name] = dict(checks=checks[0], failures=len(fails), sample=dict(
        total_budget=base["total_budget"], total_spent=base["total_spent"],
        total_rate=round(base["total_rate"], 6), remaining=base["total_remain"],
        result_line=base["result_line"], count_line=base["count_line"]))
    return name, checks[0], fails


# ----------------------------------------------------------------------
# guide #5
# ----------------------------------------------------------------------
def verify_drop(lang, out_acc):
    name = f"dropdown-dependent-practice-{lang}.xlsx"
    path = DL / name
    ko = openpyxl.load_workbook(DL / "dropdown-dependent-practice.xlsx")
    wb = openpyxl.load_workbook(path)
    ko_sheets = list(i18n_dropdown.SHEETS.keys())
    cfg = i18n_dropdown.LANG[lang]
    loc_sheets = [cfg["sheets"][s] for s in ko_sheets]
    checks = [0]
    fails = []

    def chk(cond, info):
        checks[0] += 1
        if not cond:
            fails.append(info)

    chk(wb.sheetnames == (DROP_SHEETS_EN if lang == "en" else DROP_SHEETS_JA), ("inventory", "sheet names", wb.sheetnames))
    chk(bool(wb.calculation.fullCalcOnLoad), ("inventory", "fullCalcOnLoad"))
    import zipfile
    with zipfile.ZipFile(path) as z:
        chk(not any("vbaProject" in n for n in z.namelist()), ("inventory", "macro part"))
    check_structure(chk, ko, wb, ko_sheets, loc_sheets)
    check_no_hangul(chk, wb)
    skip = {(ls, ref) for ko_sheet, cells in cfg["summary_formulas"].items()
            for ref in cells for ls in [cfg["sheets"][ko_sheet]]}
    check_formula_kinds(chk, ko, wb, ko_sheets, loc_sheets,
                        ko_names=set(i18n_dropdown.NAMES), loc_names=set(cfg["names"].values()), skip=skip)
    check_number_formats(chk, wb, lang)

    # ---- defined names ----
    exp_names = DROP_NAMES_EN if lang == "en" else DROP_NAMES_JA
    actual = {n: wb.defined_names[n].attr_text for n in wb.defined_names}
    chk(set(actual) == set(exp_names), ("names", "set", sorted(actual), sorted(exp_names)))
    for nm, (ref, values) in exp_names.items():
        chk(actual.get(nm) == ref, ("names", nm, ref, actual.get(nm)))
        if values is not None:
            got = defined_range_values(wb, nm)
            chk(got == values, ("names", f"{nm} values", values, got))
    # VLOOKUP table holds the same 8 x 6 grid as the column names
    tbl = wb[loc_sheets[4]]
    K = name_keys(lang)
    k_item, k_code, k_acct, k_rate, k_evid, k_table, k_status, k_catlist = K[:8]
    items = exp_names[k_item][1]
    for i, item in enumerate(items):
        chk(tbl[f"A{7 + i}"].value == item, ("table", f"A{7 + i}", item, tbl[f"A{7 + i}"].value))
        chk(tbl[f"B{7 + i}"].value == exp_names[k_code][1][i], ("table", f"B{7 + i}"))
        chk(tbl[f"C{7 + i}"].value == exp_names[k_acct][1][i], ("table", f"C{7 + i}"))
        chk(tbl[f"D{7 + i}"].value == exp_names[k_rate][1][i], ("table", f"D{7 + i}"))
        chk(tbl[f"E{7 + i}"].value == exp_names[k_evid][1][i], ("table", f"E{7 + i}"))
    # INDIRECT targets are exactly the category headers
    cats = exp_names[k_catlist][1]
    for j, cat in enumerate(cats):
        col = chr(66 + j)
        chk(tbl[f"{col}26"].value == cat, ("table", f"{col}26 header equals name", cat, tbl[f"{col}26"].value))

    # ---- data validation spec ----
    exp_dv = drop_dv_expected(lang)
    for sheet, expected in exp_dv.items():
        got = {d["sqref"]: d for d in dv_rules_of(wb[sheet])}
        chk(len(got) == len(expected), (sheet, "dv count", len(expected), len(got)))
        for e in expected:
            g = got.get(e["sqref"])
            chk(g is not None, (sheet, "dv missing", e["sqref"]))
            if not g:
                continue
            for k, v in e.items():
                if k == "operator" and v is None:
                    continue
                chk(g.get(k) == v, (sheet, f"dv {e['sqref']} {k}", v, g.get(k)))

    # ---- conditional formatting on the check columns ----
    cf_exp = {
        loc_sheets[2]: [dict(priority=1, ranges="I6:I17", formula=('$I6="Match"' if lang == "en" else '$I6="一致"')),
                        dict(priority=2, ranges="I6:I17",
                             formula=('AND($I6<>"",$I6<>"Match")' if lang == "en" else 'AND($I6<>"",$I6<>"一致")'))],
        loc_sheets[3]: [dict(priority=1, ranges="I6:I17", formula=('$I6="OK"' if lang == "en" else '$I6="正常"')),
                        dict(priority=2, ranges="I6:I17",
                             formula=('AND($I6<>"",$I6<>"OK")' if lang == "en" else 'AND($I6<>"",$I6<>"正常")'))],
    }
    for sheet, expected in cf_exp.items():
        got = cf_rules_of(wb[sheet])
        chk(len(got) == len(expected), (sheet, "cf count", len(expected), len(got)))
        for e, g in zip(expected, got):
            chk(g["priority"] == e["priority"] and g["ranges"] == e["ranges"] and g["formula"] == e["formula"],
                (sheet, "cf rule", e, g))
            chk(g["fill"] == "D1FAE5" if e["priority"] == 1 else g["fill"] == "FEE2E2", (sheet, "cf colour", g))

    # ---- sample data read back ----
    s2, s3, s4 = wb[loc_sheets[1]], wb[loc_sheets[2]], wb[loc_sheets[3]]
    items_local = DROP_ITEMS_EN if lang == "en" else DROP_ITEMS_JA
    supply = DROP_SUPPLY_EN if lang == "en" else DROP_SUPPLY_JA
    amount = DROP_AMOUNT_EN if lang == "en" else DROP_AMOUNT_JA
    unit = DROP_UNIT_EN if lang == "en" else DROP_UNIT_JA
    chk([s2[f"C{6 + i}"].value for i in range(10)] == items_local, ("data", "sheet2 items"))
    chk([s2[f"H{6 + i}"].value for i in range(10)] == supply, ("data", "sheet2 amounts"))
    chk([s3[f"G{6 + i}"].value for i in range(10)] == unit, ("data", "sheet3 unit prices"))
    chk([s4[f"G{6 + i}"].value for i in range(10)] == amount, ("data", "sheet4 estimates"))

    # ---- model vs standalone engine, several scenarios ----
    def run(label, edits):
        wb_c = openpyxl.load_workbook(path)
        for sheet, cells in edits.items():
            for ref, val in cells.items():
                wb_c[sheet][ref] = val
        mx = MiniExcelT(wb_c)
        exp = drop_model(lang, wb_c)
        for sheet, cells in exp.items():
            for ref, want in cells.items():
                got = mx.value(sheet, ref)
                if ref in (f"I{r}" for r in range(6, 18)) or ref == "B19":
                    # check columns are strings
                    ok = match_value(got, want)
                else:
                    ok = match_value(got, want)
                chk(ok, (label, sheet, ref, want, got))
        return wb_c, mx, exp

    base_wb, base_mx, base_exp = run("BASE", {})
    # quoted totals for the article
    s2_side = base_exp[loc_sheets[1]]
    s3_side = base_exp[loc_sheets[2]]
    s4_side = base_exp[loc_sheets[3]]
    if lang == "en":
        chk(s2_side["H18"] == 5390 and s2_side["I18"] == 179 and s2_side["J18"] == 5569,
            ("article", "sheet2 totals", s2_side["H18"], s2_side["I18"], s2_side["J18"]))
        chk(s3_side["H18"] == 3642, ("article", "sheet3 total", s3_side["H18"]))
        chk(s4_side["B20"] == 3642, ("article", "sheet4 total", s4_side["B20"]))
    else:
        chk(s2_side["H18"] == 539000 and s2_side["I18"] == 17850 and s2_side["J18"] == 556850,
            ("article", "sheet2 totals", s2_side["H18"], s2_side["I18"], s2_side["J18"]))
        chk(s3_side["H18"] == 364200, ("article", "sheet3 total"))
        chk(s4_side["B20"] == 364200, ("article", "sheet4 total"))
    chk(all(s4_side[f"I{r}"] == ("OK" if lang == "en" else "正常") for r in range(6, 16)),
        ("article", "all requests OK", s4_side))
    chk(s4_side["E20"] == 5, ("article", "received + in review", s4_side["E20"]))
    chk(all(s3_side[f"I{r}"] == ("Match" if lang == "en" else "一致") for r in range(6, 16)),
        ("article", "all pairs match", s3_side))

    # edited scenarios (change the item, add a spare row, break a category pair, duplicate an ID)
    run("CHANGE", {loc_sheets[1]: {"C6": items_local[1]}})
    run("ADD", {loc_sheets[1]: {"C16": items_local[6], "H16": (500 if lang == "en" else 50000)}})
    run("CLEAR", {loc_sheets[1]: {"C6": None, "H6": None}})
    cat_names = K[8:]
    run("CAT", {loc_sheets[2]: {"C6": cats[1]}})
    run("FIX", {loc_sheets[2]: {"C6": cats[1], "D6": exp_names[cat_names[1]][1][3]}})
    run("BADCAT", {loc_sheets[2]: {"C8": "Nowhere" if lang == "en" else "不明分類"}})
    run("DUPROW", {loc_sheets[3]: {
        "A16": "REQ-002", "B16": date(2026, 12, 30), "C16": cats[0],
        "D16": exp_names[cat_names[0]][1][0], "E16": ("Pencil" if lang == "en" else "鉛筆"),
        "F16": 1, "G16": (100 if lang == "en" else 10000),
        "H16": ("Received" if lang == "en" else "受付")}})
    run("MISSING", {loc_sheets[3]: {"E6": None}})

    # ---- `formulas` engine cross-check (skips INDIRECT-over-name cells) ----
    import formulas, tempfile, shutil, os
    engine_skip = {
        loc_sheets[2]: {f"I{r}" for r in range(6, 18)},
        loc_sheets[3]: {f"I{r}" for r in range(6, 18)} | {"B19"},
    }
    for label, edits in (("BASE", {}), ("CHANGE", {loc_sheets[1]: {"C6": items_local[1]}}),
                         ("DUPROW", {loc_sheets[3]: {"A16": "REQ-002"}})):
        tmp = tempfile.mkdtemp()
        p = os.path.join(tmp, "case.xlsx")
        shutil.copy(path, p)
        if edits:
            wbt = openpyxl.load_workbook(p)
            for sheet, cells in edits.items():
                for ref, val in cells.items():
                    wbt[sheet][ref] = val
            wbt.save(p)
        wbc = openpyxl.load_workbook(p)
        exp = drop_model(lang, wbc)
        sol = formulas.ExcelModel().loads(p).finish().calculate()
        n = 0
        for sheet, cells in exp.items():
            for ref, want in cells.items():
                if ref in engine_skip.get(sheet, set()):
                    continue
                got = get_val(sol, sheet, ref)
                if isinstance(got, str):
                    chk(not any(got.startswith(e) for e in ERRORS), (label, "engine error", sheet, ref, got))
                chk(match_value(got, want), (label, "engine", sheet, ref, want, got))
                n += 1
        shutil.rmtree(tmp, ignore_errors=True)
        base_exp[f"engine_cells_{label}"] = n

    # ---- data-validation acceptance over the stored values + negative controls ----
    mx = MiniExcelT(wb)
    dv_all = {s: {d["sqref"]: d for d in dv_rules_of(wb[s])} for s in loc_sheets[1:4]}
    accepted = blanks = 0
    for sheet in loc_sheets[1:4]:
        for rule in dv_all[sheet].values():
            for (r, c) in sqref_cells(rule["sqref"]):
                val = wb[sheet].cell(r, c).value
                if blank(val):
                    if not rule["allow_blank"]:
                        blanks += 1
                    continue
                ok, why = dv_accept(wb, mx, rule, sheet, r, c, val, f"{get_column_letter(c)}{r}")
                chk(ok, (sheet, "dv accept", f"{get_column_letter(c)}{r}", why, repr(val)))
                accepted += ok
    chk(accepted == 110, ("dv", "accepted non-blank cells", 110, accepted))
    chk(blanks == 16, ("dv", "blank cells in required ranges", 16, blanks))

    def ctl(sheet, ref, value, rule, expect_ok, label):
        ws = wb[sheet]
        old = ws[ref].value
        ws[ref] = value
        mx.memo.clear()
        ok, why = dv_accept(wb, mx, rule, sheet, ws[ref].row, ws[ref].column, value, ref)
        ws[ref] = old
        mx.memo.clear()
        chk(ok is expect_ok, ("control", label, expect_ok, ok, why, repr(value)))

    r4 = dv_all[loc_sheets[3]]
    r3 = dv_all[loc_sheets[2]]
    r2 = dv_all[loc_sheets[1]]
    ctl(loc_sheets[3], "A6", "REQ-002", r4["A6:A17"], False, "duplicate id rejected")
    ctl(loc_sheets[3], "A16", "REQ-011", r4["A6:A17"], True, "new id accepted")
    ctl(loc_sheets[3], "A6", "", r4["A6:A17"], False, "blank id rejected")
    ctl(loc_sheets[3], "B6", date(2025, 12, 31), r4["B6:B17"], False, "date before range rejected")
    ctl(loc_sheets[3], "B6", date(2027, 12, 31), r4["B6:B17"], True, "last day accepted")
    ctl(loc_sheets[3], "C6", cats[1], r4["C6:C17"], True, "category accepted")
    ctl(loc_sheets[3], "C6", "Nowhere", r4["C6:C17"], False, "unknown category rejected")
    ctl(loc_sheets[3], "D7", exp_names[cat_names[0]][1][0], r4["D6:D17"], False, "wrong subcategory rejected")
    ctl(loc_sheets[3], "D7", exp_names[cat_names[1]][1][1], r4["D6:D17"], True, "right subcategory accepted")
    ctl(loc_sheets[3], "E6", "a", r4["E6:E17"], False, "1-character item rejected")
    ctl(loc_sheets[3], "E6", ("Pen" if lang == "en" else "ペン"), r4["E6:E17"], True, "short but valid item accepted")
    ctl(loc_sheets[3], "F6", 0, r4["F6:F17"], False, "quantity 0 rejected")
    ctl(loc_sheets[3], "F6", 1.5, r4["F6:F17"], False, "fractional quantity rejected")
    ctl(loc_sheets[3], "G6", -1, r4["G6:G17"], False, "negative amount rejected")
    ctl(loc_sheets[3], "H6", "Pending", r4["H6:H17"], False, "status outside list rejected")
    ctl(loc_sheets[3], "H6", ("In review" if lang == "en" else "検討中"), r4["H6:H17"], True, "listed status accepted")
    ctl(loc_sheets[2], "D6", exp_names[cat_names[1]][1][1], r3["D6:D17"], False, "sheet3 wrong subcategory rejected")
    ctl(loc_sheets[2], "D6", exp_names[cat_names[0]][1][3], r3["D6:D17"], True, "sheet3 right subcategory accepted")
    ctl(loc_sheets[1], "C6", ("Meals" if lang == "en" else "食事代"), r2["C6:C17"], False, "unknown item rejected")

    # ---- CF simulation on the check columns ----
    for sheet, good in ((loc_sheets[2], "Match" if lang == "en" else "一致"),
                        (loc_sheets[3], "OK" if lang == "en" else "正常")):
        applied = sim_applied(wb[sheet], sheet, base_mx)
        exp_green = {(6 + i, 9) for i in range(12) if base_exp[sheet][f"I{6 + i}"] == good}
        exp_red = {(6 + i, 9) for i in range(12) if base_exp[sheet][f"I{6 + i}"] not in ("", good)}
        chk({k for k, p in applied.items() if p == 1} == exp_green, (sheet, "cf green", sorted(exp_green)))
        chk({k for k, p in applied.items() if p == 2} == exp_red, (sheet, "cf red", sorted(exp_red)))

    # ---- PII ----
    blob = "\n".join([v for _s, _r, v in all_strings(wb)]
                     + [wb.defined_names[n].attr_text for n in wb.defined_names]
                     + [str(getattr(wb.properties, a)) for a in ("title", "description", "keywords")])
    for pname, rx in PII_PATTERNS.items():
        chk(not rx.findall(blob), ("pii", pname, rx.findall(blob)[:3]))

    out_acc[name] = dict(checks=checks[0], failures=len(fails), sample=dict(
        sheet2_net=s2_side["H18"], sheet2_vat=s2_side["I18"], sheet2_total=s2_side["J18"],
        sheet3_total=s3_side["H18"], form_summary=s4_side["B19"], form_total=s4_side["B20"],
        in_progress=s4_side["E20"]))
    return name, checks[0], fails


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lang", action="append", choices=["en", "ja"])
    ap.add_argument("--out", default=str(ROOT.parent / "tmp" / "i18n-verify.json"))
    args = ap.parse_args()
    langs = args.lang or ["en", "ja"]
    acc = {}
    bad = 0
    for lang in langs:
        for fn in (verify_cf, verify_drop):
            name, n, fails = fn(lang, acc)
            print(f"{name}: checks={n} failures={len(fails)}")
            if fails:
                bad += 1
                for f in fails[:25]:
                    print("   FAIL", f)
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as fh:
        json.dump(acc, fh, ensure_ascii=False, indent=1)
    print("ALL PASS" if not bad else f"{bad} workbook(s) with failures")
    print(json.dumps(acc, ensure_ascii=False, indent=1))
    if bad:
        sys.exit(1)


if __name__ == "__main__":
    main()

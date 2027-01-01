#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Independent verification of assets/downloads/dropdown-dependent-practice.xlsx (SheetLab guide #5).

What it checks
  1. Workbook inventory: 5 sheets in order, no macros, recalc-on-load, no personal data.
  2. Defined names: all 12 names and the exact range each one points to; every list source
     (지출항목, 상태목록, 대분류목록) and every INDIRECT target (사무용품·전산장비·복리후생·시설관리)
     resolves to the independently written expected list.
  3. Data-validation rules: all 11 rules (range, type, operator, formula1/2, allow_blank,
     error style/title/message, input prompt) compared field by field with EXPECTED_DV.
  4. Data-validation acceptance simulator: a standalone Python checker runs the stored rule of
     every cell in every validated range against the shipped values (lists, INDIRECT lists,
     custom COUNTIF / LEN formulas with relative refs shifted per row, dates, whole, decimal).
     Negative controls prove the checker rejects duplicates, wrong category pairs, blank
     required cells, out-of-range dates/numbers and non-list text.
  5. Formula inventory + a standalone mini Excel evaluator (independent of the `formulas`
     package) that parses and evaluates the ACTUAL formula text of every formula cell
     (119 cells) on the shipped example and 12 edited scenarios, comparing with a plain
     Python model of each sheet.
  6. `formulas` engine cross-check on the same scenarios for every formula that does not rely
     on INDIRECT-over-defined-name (the engine bundled here cannot resolve INDIRECT("사무용품")
     to a named range; those 33 cells are covered by the standalone evaluator above).
  7. Conditional-formatting rules on the 확인/검증 columns (range, priority, formula, colours)
     and a rule simulator over every cell of I6:I17 on the shipped data and scenarios.
  8. No personal information anywhere (cells, validation texts, defined names, document props).

Usage:  python3 scripts/verify_dropdown_dependent.py [--out path.json]
"""
import argparse
import json
import math
import os
import re
import shutil
import sys
import tempfile
import zipfile
from collections import Counter
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import range_boundaries

sys.dont_write_bytecode = True

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "assets" / "downloads" / "dropdown-dependent-practice.xlsx"
SH1, SH2, SH3, SH4, SH5 = "1_사용방법", "2_기본_드롭다운_연동", "3_종속_드롭다운", "4_입력폼_실전", "5_기준데이터"
SHEETS = [SH1, SH2, SH3, SH4, SH5]

# ----------------------------------------------------------------------
# Independently written expected spec (NOT imported from the builder)
# ----------------------------------------------------------------------
EXPECTED_NAMES = {
    "지출항목": "'5_기준데이터'!$A$7:$A$14",
    "지출코드": "'5_기준데이터'!$B$7:$B$14",
    "지출계정": "'5_기준데이터'!$C$7:$C$14",
    "지출세율": "'5_기준데이터'!$D$7:$D$14",
    "지출증빙": "'5_기준데이터'!$E$7:$E$14",
    "지출표": "'5_기준데이터'!$A$7:$F$14",
    "상태목록": "'5_기준데이터'!$A$18:$A$22",
    "대분류목록": "'5_기준데이터'!$B$26:$E$26",
    "사무용품": "'5_기준데이터'!$B$27:$B$30",
    "전산장비": "'5_기준데이터'!$C$27:$C$30",
    "복리후생": "'5_기준데이터'!$D$27:$D$30",
    "시설관리": "'5_기준데이터'!$E$27:$E$30",
}

EXPENSE_TABLE = [
    ("식비", "E-1001", "복리후생비", 0.10, "카드전표", "팀장"),
    ("교통비", "E-1002", "여비교통비", 0.00, "카드전표", "팀장"),
    ("통신비", "E-1003", "통신비", 0.10, "세금계산서", "실장"),
    ("주거·관리비", "E-1004", "지급임차료", 0.00, "계좌이체", "실장"),
    ("도서·교육", "E-1005", "교육훈련비", 0.00, "영수증", "팀장"),
    ("의료·건강", "E-1006", "복리후생비", 0.00, "영수증", "팀장"),
    ("경조사", "E-1007", "접대비", 0.10, "세금계산서", "대표"),
    ("기타", "E-1008", "잡비", 0.10, "간이영수증", "팀장"),
]
STATUS_LIST = ["접수", "검토 중", "승인", "반려", "완료"]
CATEGORIES = [
    ("사무용품", ["필기구", "용지·봉투", "데스크용품", "파일·바인더"]),
    ("전산장비", ["모니터·주변기기", "케이블·어댑터", "저장장치", "소프트웨어"]),
    ("복리후생", ["커피·다과", "사내행사", "교통지원", "건강검진"]),
    ("시설관리", ["조명·전등", "냉난방", "청소용품", "보수·수리"]),
]
CATS = dict(CATEGORIES)


def serial(d):
    return (d - date(1899, 12, 30)).days


EXPECTED_DV = {
    SH2: [
        dict(sqref="C6:C17", type="list", operator=None, formula1="지출항목", formula2=None,
             allow_blank=True, errorStyle="stop", errorTitle="목록에서 고르세요",
             error="항목은 목록에 있는 값만 입력할 수 있습니다.",
             promptTitle="지출 항목",
             prompt="목록에서 고르세요. 목록은 5_기준데이터 A7:A14를 고치면 바로 바뀝니다."),
    ],
    SH3: [
        dict(sqref="C6:C17", type="list", operator=None, formula1="대분류목록", formula2=None,
             allow_blank=True, errorStyle="stop", errorTitle="목록에서 고르세요",
             error="사무용품 · 전산장비 · 복리후생 · 시설관리 중 하나만 입력할 수 있습니다.",
             promptTitle="대분류",
             prompt="대분류를 고르면 D열 소분류 목록이 그에 맞게 바뀝니다."),
        dict(sqref="D6:D17", type="list", operator=None, formula1="INDIRECT($C6)", formula2=None,
             allow_blank=True, errorStyle="stop", errorTitle="먼저 대분류를 고르세요",
             error="소분류는 C열 대분류를 고른 뒤 그 목록에서 선택하세요.",
             promptTitle="소분류",
             prompt="선택한 대분류(사무용품 등)의 소분류만 목록에 나옵니다."),
    ],
    SH4: [
        dict(sqref="A6:A17", type="custom", operator=None, formula1="COUNTIF($A$6:$A$17,A6)=1", formula2=None,
             allow_blank=False, errorStyle="stop", errorTitle="이미 있는 신청번호입니다",
             error="신청번호는 한 번만 등록할 수 있습니다. 새 번호(REQ-011 등)를 입력하세요.",
             promptTitle="신청번호", prompt="REQ-011 형식으로 한 번만 입력하세요(중복 금지)."),
        dict(sqref="B6:B17", type="date", operator="between",
             formula1=str(serial(date(2026, 1, 1))), formula2=str(serial(date(2027, 12, 31))),
             allow_blank=False, errorStyle="stop", errorTitle="날짜를 확인하세요",
             error="2026-01-01 ~ 2027-12-31 사이의 날짜만 입력할 수 있습니다.",
             promptTitle="신청일", prompt="예: 2026-12-30 (날짜 형식)."),
        dict(sqref="C6:C17", type="list", operator=None, formula1="대분류목록", formula2=None,
             allow_blank=False, errorStyle="stop", errorTitle="대분류를 고르세요",
             error="사무용품 · 전산장비 · 복리후생 · 시설관리 중에서 고르세요.",
             promptTitle="대분류", prompt="먼저 대분류를 고르세요."),
        dict(sqref="D6:D17", type="list", operator=None, formula1="INDIRECT($C6)", formula2=None,
             allow_blank=False, errorStyle="stop", errorTitle="먼저 대분류를 고르세요",
             error="소분류는 C열 대분류를 고른 뒤 그 목록에서 선택하세요.",
             promptTitle="소분류", prompt="C열 대분류에 맞는 소분류만 나옵니다."),
        dict(sqref="E6:E17", type="custom", operator=None, formula1='AND(E6<>"",LEN(TRIM(E6))>=2)', formula2=None,
             allow_blank=False, errorStyle="stop", errorTitle="품목을 입력하세요",
             error="품목은 빈칸 없이 2글자 이상 입력하세요.",
             promptTitle="품목", prompt="예: 젤펜 0.5 (12자루)"),
        dict(sqref="F6:F17", type="whole", operator="between", formula1="1", formula2="99",
             allow_blank=False, errorStyle="stop", errorTitle="수량은 1~99",
             error="수량은 1에서 99 사이의 정수로 입력하세요.",
             promptTitle="수량", prompt="1~99 정수"),
        dict(sqref="G6:G17", type="decimal", operator="greaterThan", formula1="0", formula2=None,
             allow_blank=False, errorStyle="stop", errorTitle="금액을 확인하세요",
             error="예상금액은 0보다 큰 숫자로 입력하세요(원 단위).",
             promptTitle="예상금액", prompt="원 단위 숫자 (예: 14400)"),
        dict(sqref="H6:H17", type="list", operator=None, formula1="상태목록", formula2=None,
             allow_blank=False, errorStyle="stop", errorTitle="상태를 고르세요",
             error="접수 · 검토 중 · 승인 · 반려 · 완료 중 하나만 입력할 수 있습니다.",
             promptTitle="상태", prompt="접수 · 검토 중 · 승인 · 반려 · 완료"),
    ],
    SH1: [],
    SH5: [],
}

EXPECTED_CF = {
    SH3: [
        dict(priority=1, ranges="I6:I17", formula='$I6="일치"', fill="D1FAE5", font="065F46", bold=False),
        dict(priority=2, ranges="I6:I17", formula='AND($I6<>"",$I6<>"일치")', fill="FEE2E2", font="991B1B", bold=False),
    ],
    SH4: [
        dict(priority=1, ranges="I6:I17", formula='$I6="정상"', fill="D1FAE5", font="065F46", bold=False),
        dict(priority=2, ranges="I6:I17", formula='AND($I6<>"",$I6<>"정상")', fill="FEE2E2", font="991B1B", bold=False),
    ],
}

# shipped example data (independent copy)
EXAMPLE_EXPENSES = [
    ("식비", date(2026, 12, 21), 12000), ("교통비", date(2026, 12, 22), 55000),
    ("통신비", date(2026, 12, 23), 39000), ("도서·교육", date(2026, 12, 24), 28000),
    ("식비", date(2026, 12, 26), 18500), ("의료·건강", date(2026, 12, 27), 15000),
    ("경조사", date(2026, 12, 28), 100000), ("교통비", date(2026, 12, 29), 12500),
    ("주거·관리비", date(2026, 12, 30), 250000), ("기타", date(2026, 12, 30), 9000),
]
EXAMPLE_REQUESTS = [
    ("REQ-001", date(2026, 12, 22), "사무용품", "필기구", "젤펜 0.5 (12자루)", 3, 14400, "승인"),
    ("REQ-002", date(2026, 12, 22), "전산장비", "케이블·어댑터", "USB-C 허브 케이블", 2, 31800, "승인"),
    ("REQ-003", date(2026, 12, 23), "복리후생", "커피·다과", "원두 1kg", 2, 47000, "완료"),
    ("REQ-004", date(2026, 12, 24), "시설관리", "조명·전등", "LED 8W 6개입", 1, 18900, "완료"),
    ("REQ-005", date(2026, 12, 26), "사무용품", "용지·봉투", "A4 복사용지 5권", 2, 43000, "검토 중"),
    ("REQ-006", date(2026, 12, 27), "전산장비", "저장장치", "USB 128GB", 4, 55600, "검토 중"),
    ("REQ-007", date(2026, 12, 28), "복리후생", "사내행사", "간식 꾸러미", 5, 40000, "접수"),
    ("REQ-008", date(2026, 12, 29), "시설관리", "냉난방", "필터 교체 키트", 1, 32000, "접수"),
    ("REQ-009", date(2026, 12, 29), "사무용품", "파일·바인더", "서류 정리함", 3, 22500, "반려"),
    ("REQ-010", date(2026, 12, 30), "전산장비", "모니터·주변기기", "무선 키보드", 1, 59000, "접수"),
]
EXAMPLE_SUPPLIES = [(r[1], r[2], r[3], r[4], r[5], r[6] // r[5]) for r in EXAMPLE_REQUESTS]

FORMULA_CELLS = {
    SH2: sorted([f"{c}{r}" for r in range(6, 18) for c in "DEFGIJ"] + ["H18", "I18", "J18"]),
    SH3: sorted([f"H{r}" for r in range(6, 18)] + [f"I{r}" for r in range(6, 18)] + ["H18"]),
    SH4: sorted([f"I{r}" for r in range(6, 18)] + ["B19", "B20", "E20"]),
    SH5: ["B32", "C32", "D32", "E32"],
    SH1: [],
}


# ----------------------------------------------------------------------
# Independent Python models (plain Python, no Excel engine)
# ----------------------------------------------------------------------
def xround(x, nd=0):
    m = 10 ** nd
    return math.floor(abs(x) * m + 0.5) / m * (1 if x >= 0 else -1)


def blank(v):
    return v is None or (isinstance(v, str) and v == "")


def sheet2_model(rows):
    """rows: 12 × (item, amount). Returns {ref: expected} for D:G, I, J rows 6..17 and H18:I18:J18."""
    table = {r[0]: r for r in EXPENSE_TABLE}
    out = {}
    for i, (item, amt) in enumerate(rows):
        rr = 6 + i
        if blank(item) or item not in table:
            d = e = f = g = ""
        else:
            rec = table[item]
            d, e, g, f = rec[1], rec[2], rec[3], rec[4]   # code, account, rate, evidence
        out[f"D{rr}"], out[f"E{rr}"], out[f"F{rr}"], out[f"G{rr}"] = d, e, f, g
        if blank(amt) or g == "":
            out[f"I{rr}"] = ""
            out[f"J{rr}"] = ""
        else:
            vat = xround(amt * g, 0)
            out[f"I{rr}"] = vat
            out[f"J{rr}"] = amt + vat
    out["H18"] = sum(r[1] for r in rows if isinstance(r[1], (int, float)))
    out["I18"] = sum(v for k, v in out.items() if k.startswith("I") and k[1:].isdigit() and k != "I18"
                     and isinstance(v, (int, float)))
    out["J18"] = sum(v for k, v in out.items() if k.startswith("J") and isinstance(v, (int, float)))
    return out


def sheet3_model(rows):
    """rows: 12 × (cat, sub, qty, unit). Returns {ref: expected} for H, I rows 6..17 and H18."""
    out = {}
    for i, (cat, sub, qty, unit) in enumerate(rows):
        rr = 6 + i
        out[f"H{rr}"] = "" if (blank(qty) or blank(unit)) else qty * unit
        if blank(cat) or blank(sub):
            out[f"I{rr}"] = ""
        elif cat not in CATS:
            out[f"I{rr}"] = "대분류 확인"
        elif sub in CATS[cat]:
            out[f"I{rr}"] = "일치"
        else:
            out[f"I{rr}"] = "대분류와 불일치"
    out["H18"] = sum(v for k, v in out.items() if k.startswith("H") and k[1:].isdigit()
                     and isinstance(v, (int, float)))
    return out


def sheet4_model(rows):
    """rows: 12 × (req, day, cat, sub, name, qty, amount, status)."""
    out = {}
    cnt = Counter(r[0] for r in rows if not blank(r[0]))
    for i, r in enumerate(rows):
        rr = 6 + i
        req = r[0]
        if blank(req):
            out[f"I{rr}"] = ""
            continue
        if cnt[req] > 1:
            out[f"I{rr}"] = "신청번호 중복"
        elif any(blank(x) for x in r[1:]):
            out[f"I{rr}"] = "필수 입력 누락"
        elif r[2] not in CATS or r[3] not in CATS[r[2]]:
            out[f"I{rr}"] = "대분류·소분류 불일치"
        else:
            out[f"I{rr}"] = "정상"
    n = sum(1 for r in rows if not blank(r[0]))
    ok = sum(1 for v in out.values() if v == "정상")
    bad = sum(1 for v in out.values() if v in ("신청번호 중복", "필수 입력 누락", "대분류·소분류 불일치"))
    out["B19"] = f"신청 {n}건 · 검증 정상 {ok}건 · 확인 필요 {bad}건"
    out["B20"] = sum(r[6] for r in rows if isinstance(r[6], (int, float)))
    out["E20"] = sum(1 for r in rows if r[7] in ("접수", "검토 중"))
    return out


def sheet5_model():
    return {f"{c}32": len(subs) for c, (_, subs) in zip("BCDE", CATEGORIES)}


# ----------------------------------------------------------------------
# Standalone mini Excel evaluator (independent of the `formulas` package)
# ----------------------------------------------------------------------
class Err:
    def __init__(self, code):
        self.code = code

    def __repr__(self):
        return self.code


class RangeVal:
    def __init__(self, values, addr=None):
        self.values = values      # flat list of scalar values
        self.addr = addr


TOKEN_RE = re.compile(r"""
    \s*(?:
      (?P<str>"(?:[^"]|"")*")
    | (?P<range>\$?[A-Z]{1,2}\$?\d+\s*:\s*\$?[A-Z]{1,2}\$?\d+)
    | (?P<ref>\$?[A-Z]{1,2}\$?\d+)
    | (?P<num>\d+(?:\.\d+)?)
    | (?P<op><>|>=|<=|[=<>()+\-*/,&])
    | (?P<name>[A-Za-z_][A-Za-z0-9_.]*)
    | (?P<kname>[가-힣][가-힣A-Za-z0-9_.]*)
    )""", re.X)


def tokenize(text):
    toks, pos = [], 0
    while pos < len(text):
        m = TOKEN_RE.match(text, pos)
        if not m:
            if text[pos:].strip() == "":
                break
            raise SyntaxError(f"bad token at {pos}: {text[pos:pos+20]!r}")
        pos = m.end()
        kind = m.lastgroup
        toks.append((kind, m.group(kind)))
    return toks


class Parser:
    """Recursive-descent parser → tuple AST."""

    def __init__(self, toks):
        self.toks, self.i = toks, 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else (None, None)

    def take(self, val=None):
        t = self.peek()
        if val is not None and t[1] != val:
            raise SyntaxError(f"expected {val!r}, got {t}")
        self.i += 1
        return t

    def parse(self):
        node = self.comparison()
        if self.i != len(self.toks):
            raise SyntaxError(f"trailing tokens: {self.toks[self.i:]}")
        return node

    def comparison(self):
        left = self.concat()
        k, v = self.peek()
        if k == "op" and v in ("=", "<>", "<", ">", "<=", ">="):
            self.take()
            right = self.concat()
            return ("cmp", v, left, right)
        return left

    def concat(self):
        node = self.add()
        while self.peek() == ("op", "&"):
            self.take()
            node = ("cat", node, self.add())
        return node

    def add(self):
        node = self.mul()
        while self.peek()[0] == "op" and self.peek()[1] in ("+", "-"):
            op = self.take()[1]
            node = ("bin", op, node, self.mul())
        return node

    def mul(self):
        node = self.unary()
        while self.peek()[0] == "op" and self.peek()[1] in ("*", "/"):
            op = self.take()[1]
            node = ("bin", op, node, self.unary())
        return node

    def unary(self):
        if self.peek() == ("op", "-"):
            self.take()
            return ("neg", self.unary())
        return self.primary()

    def primary(self):
        k, v = self.peek()
        if k == "num":
            self.take()
            return ("num", float(v))
        if k == "str":
            self.take()
            return ("str", v[1:-1].replace('""', '"'))
        if k == "range":
            self.take()
            a, b = [s.strip().replace("$", "") for s in v.split(":")]
            return ("range", a, b)
        if k == "ref":
            self.take()
            return ("ref", v.replace("$", ""))
        if k in ("name", "kname"):
            self.take()
            if self.peek() == ("op", "("):
                self.take("(")
                args = []
                if self.peek() != ("op", ")"):
                    args.append(self.comparison())
                    while self.peek() == ("op", ","):
                        self.take(",")
                        args.append(self.comparison())
                self.take(")")
                return ("call", v.upper() if k == "name" else v, args)
            return ("name", v)
        if (k, v) == ("op", "("):
            self.take("(")
            node = self.comparison()
            self.take(")")
            return node
        raise SyntaxError(f"unexpected token {k}:{v!r}")


_AST_CACHE = {}


def parse_formula(text):
    if text in _AST_CACHE:
        return _AST_CACHE[text]
    body = text[1:] if text.startswith("=") else text
    ast = Parser(tokenize(body)).parse()
    _AST_CACHE[text] = ast
    return ast


def norm_scalar(v):
    if isinstance(v, datetime):
        return serial(v.date()) + (v.hour * 3600 + v.minute * 60 + v.second) / 86400.0
    if isinstance(v, date):
        return serial(v)
    return v


def truthy(v):
    if isinstance(v, Err):
        return v
    if isinstance(v, bool):
        return v
    if v is None:
        return False
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str):
        return v != ""
    return bool(v)


def to_text(v):
    if isinstance(v, Err):
        return v
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def to_num(v):
    if isinstance(v, Err):
        return v
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    raise ValueError(f"not numeric: {v!r}")


def cmp_vals(op, a, b):
    if isinstance(a, Err):
        return a
    if isinstance(b, Err):
        return b
    a = norm_scalar(a)
    b = norm_scalar(b)
    if a is None:
        a = ""
    if b is None:
        b = ""
    if isinstance(a, str) and isinstance(b, str):
        x, y = a.casefold(), b.casefold()
    elif isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool):
        x, y = float(a), float(b)
    elif isinstance(a, (int, float)) and isinstance(b, str):
        x, y = "", b.casefold()      # Excel: any number < any text
        return {"=": False, "<>": True, "<": True, ">": False, "<=": True, ">=": False}[op]
    elif isinstance(a, str) and isinstance(b, (int, float)):
        x, y = a.casefold(), ""
        return {"=": False, "<>": True, "<": False, ">": True, "<=": False, ">=": True}[op]
    else:
        x, y = str(a).casefold(), str(b).casefold()
    if op == "=":
        return x == y
    if op == "<>":
        return x != y
    if op == "<":
        return x < y
    if op == ">":
        return x > y
    if op == "<=":
        return x <= y
    return x >= y


class MiniExcel:
    def __init__(self, wb):
        self.wb = wb
        self.names = {n: wb.defined_names[n].attr_text for n in wb.defined_names}
        self.memo = {}

    # ---- cell access
    def raw(self, sheet, ref):
        return self.wb[sheet][ref].value

    def value(self, sheet, ref):
        key = (sheet, ref.upper())
        if key in self.memo:
            return self.memo[key]
        raw = self.raw(sheet, ref)
        if isinstance(raw, str) and raw.startswith("="):
            self.memo[key] = Err("#CYCLE")
            val = self.eval_text(sheet, raw)
            self.memo[key] = val
        else:
            val = raw
        return val

    def range_values(self, sheet, a, b):
        c1, r1, c2, r2 = range_boundaries(f"{a}:{b}")
        vals = []
        for r in range(min(r1, r2), max(r1, r2) + 1):
            for c in range(min(c1, c2), max(c1, c2) + 1):
                vals.append(self.value(sheet, f"{get_column_letter(c)}{r}"))
        return vals

    def named_range(self, name):
        if name not in self.names:
            return None
        m = re.match(r"^'?(?P<sheet>[^'!]+)'?!\$?(?P<a>[A-Z]{1,2})\$?(?P<ar>\d+)(?::\$?(?P<b>[A-Z]{1,2})\$?(?P<br>\d+))?$",
                     self.names[name])
        if not m:
            return None
        sheet = m.group("sheet")
        a = f"{m.group('a')}{m.group('ar')}"
        if m.group("b"):
            b = f"{m.group('b')}{m.group('br')}"
            return RangeVal(self.range_values(sheet, a, b), (sheet, a, b))
        return RangeVal([self.value(sheet, a)], (sheet, a, a))

    # ---- evaluation
    def eval_text(self, sheet, text):
        try:
            ast = parse_formula(text)
            return self.ev(ast, sheet)
        except Err as e:
            return Err(str(e))
        except (SyntaxError, ValueError, ZeroDivisionError) as e:
            return Err("#VALUE!")

    def ev(self, node, sheet):
        kind = node[0]
        if kind == "num":
            return node[1]
        if kind == "str":
            return node[1]
        if kind == "ref":
            return self.value(sheet, node[1])
        if kind == "range":
            return RangeVal(self.range_values(sheet, node[1], node[2]))
        if kind == "name":
            r = self.named_range(node[1])
            return r if r is not None else Err("#NAME?")
        if kind == "neg":
            v = to_num(self.ev(node[1], sheet))
            return v if isinstance(v, Err) else -v
        if kind == "cmp":
            return cmp_vals(node[1], self.ev(node[2], sheet), self.ev(node[3], sheet))
        if kind == "cat":
            a, b = self.ev(node[1], sheet), self.ev(node[2], sheet)
            if isinstance(a, Err):
                return a
            if isinstance(b, Err):
                return b
            return to_text(a) + to_text(b)
        if kind == "bin":
            a, b = to_num(self.ev(node[2], sheet)), to_num(self.ev(node[3], sheet))
            if isinstance(a, Err):
                return a
            if isinstance(b, Err):
                return b
            op = node[1]
            if op == "+":
                return a + b
            if op == "-":
                return a - b
            if op == "*":
                return a * b
            if op == "/":
                return Err("#DIV/0!") if b == 0 else a / b
        if kind == "call":
            return self.call(node[1], node[2], sheet)
        raise ValueError(f"bad ast {node}")

    def call(self, fn, args, sheet):
        # lazy functions first
        if fn == "IF":
            cond = truthy(self.ev(args[0], sheet))
            if isinstance(cond, Err):
                return cond
            if cond:
                return self.ev(args[1], sheet) if len(args) > 1 else True
            return self.ev(args[2], sheet) if len(args) > 2 else False
        if fn == "IFERROR":
            v = self.ev(args[0], sheet)
            if isinstance(v, Err):
                return self.ev(args[1], sheet)
            return v
        if fn == "OR":
            for a in args:
                t = truthy(self.ev(a, sheet))
                if isinstance(t, Err):
                    return t
                if t:
                    return True
            return False
        if fn == "AND":
            for a in args:
                t = truthy(self.ev(a, sheet))
                if isinstance(t, Err):
                    return t
                if not t:
                    return False
            return True
        vals = [self.ev(a, sheet) for a in args]
        if fn == "ROUND":
            x = to_num(vals[0])
            if isinstance(x, Err):
                return x
            nd = int(to_num(vals[1]))
            return xround(x, nd)
        if fn == "SUM":
            total = 0.0
            for v in vals:
                items = v.values if isinstance(v, RangeVal) else [v]
                for it in items:
                    if isinstance(it, Err):
                        return it
                    if isinstance(it, (int, float)) and not isinstance(it, bool):
                        total += it
            return total
        if fn == "COUNTA":
            n = 0
            for v in vals:
                items = v.values if isinstance(v, RangeVal) else [v]
                for it in items:
                    if isinstance(it, Err):
                        return it
                    if it is not None and it != "":
                        n += 1
            return n
        if fn == "COUNTIF":
            rng, crit = vals[0], vals[1]
            if isinstance(rng, Err):
                return rng
            if isinstance(crit, Err):
                return crit
            if not isinstance(rng, RangeVal):
                rng = RangeVal([rng])
            c = norm_scalar(crit)
            if c is None:
                c = ""
            n = 0
            for it in rng.values:
                if isinstance(it, Err):
                    return it
                it2 = norm_scalar(it)
                if isinstance(c, str):
                    if c == "" and (it2 is None or it2 == ""):
                        n += 1
                    elif isinstance(it2, str) and it2.casefold() == c.casefold():
                        n += 1
                else:
                    if isinstance(it2, (int, float)) and float(it2) == float(c):
                        n += 1
            return n
        if fn == "LEN":
            v = vals[0]
            return v if isinstance(v, Err) else len(to_text(v))
        if fn == "TRIM":
            v = vals[0]
            return v if isinstance(v, Err) else " ".join(to_text(v).split())
        if fn == "INDIRECT":
            v = vals[0]
            if isinstance(v, Err):
                return v
            name = to_text(v).strip()
            r = self.named_range(name)
            if r is not None:
                return r
            m = re.match(r"^'?(?P<sheet>[^'!]+)'?!\$?(?P<a>[A-Z]{1,2})\$?(?P<ar>\d+)(?::\$?(?P<b>[A-Z]{1,2})\$?(?P<br>\d+))?$", name)
            if m and m.group("sheet") in self.wb.sheetnames:
                a = f"{m.group('a')}{m.group('ar')}"
                if m.group("b"):
                    b = f"{m.group('b')}{m.group('br')}"
                    return RangeVal(self.range_values(m.group("sheet"), a, b))
                return RangeVal([self.value(m.group("sheet"), a)])
            return Err("#REF!")
        if fn == "XLOOKUP":
            lookup, larr, rarr = vals[0], vals[1], vals[2]
            not_found = vals[3] if len(vals) > 3 else Err("#N/A")
            for v in (lookup, larr, rarr):
                if isinstance(v, Err):
                    return v
            if not isinstance(larr, RangeVal) or not isinstance(rarr, RangeVal):
                return Err("#VALUE!")
            for i, it in enumerate(larr.values):
                if cmp_vals("=", it, lookup) is True:
                    return rarr.values[i] if i < len(rarr.values) else Err("#REF!")
            return not_found
        return Err("#NAME?")


# ----------------------------------------------------------------------
# Data-validation acceptance checker (independent of MiniExcel formulas)
# ----------------------------------------------------------------------
def defined_range_values(wb, name):
    if name not in wb.defined_names:
        return None
    m = re.match(r"^'?(?P<sheet>[^'!]+)'?!\$?(?P<a>[A-Z]{1,2})\$?(?P<ar>\d+)(?::\$?(?P<b>[A-Z]{1,2})\$?(?P<br>\d+))?$",
                 wb.defined_names[name].attr_text)
    if not m:
        return None
    ws = wb[m.group("sheet")]
    if m.group("b"):
        c1, r1, c2, r2 = range_boundaries(f"{m.group('a')}{m.group('ar')}:{m.group('b')}{m.group('br')}")
    else:
        c1, r1, c2, r2 = range_boundaries(f"{m.group('a')}{m.group('ar')}:{m.group('a')}{m.group('ar')}")
    vals = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            vals.append(ws.cell(r, c).value)
    return vals


def dv_anchor_row(sqref):
    c1, r1, c2, r2 = range_boundaries(str(sqref).split()[0])
    return r1, c1


def shift_formula(text, anchor_row, target_row):
    """Shift relative row references (no leading $) by (target_row - anchor_row), like Excel does per cell."""
    delta = target_row - anchor_row
    if delta == 0:
        return text
    out, i, inq = [], 0, False
    while i < len(text):
        ch = text[i]
        if ch == '"':
            inq = not inq
            out.append(ch)
            i += 1
            continue
        if not inq:
            m = re.match(r"(\$?)([A-Z]{1,2})(\$?)(\d+)", text[i:])
            if m and (i == 0 or not (text[i - 1].isalnum() or text[i - 1] == "_")):
                col_d, col, row_d, row = m.groups()
                new_row = int(row) + (0 if row_d == "$" else delta)
                out.append(f"{col_d}{col}{row_d}{new_row}")
                i += len(m.group(0))
                continue
        out.append(ch)
        i += 1
    return "".join(out)


def resolve_rule_list(wb, rule, sheet, row):
    f1 = rule["formula1"]
    anchor_row, _ = dv_anchor_row(rule["sqref"])
    if f1.upper().startswith("INDIRECT("):
        m = re.match(r"INDIRECT\(\$?([A-Z]{1,2})\$?(\d+)\)", f1, re.I)
        if not m:
            return None
        rr = int(m.group(2)) + (row - anchor_row)
        parent = wb[sheet][f"{m.group(1)}{rr}"].value
        if blank(parent):
            return None
        return defined_range_values(wb, str(parent))
    if f1 in wb.defined_names:
        return defined_range_values(wb, f1)
    if f1.startswith('"') and f1.endswith('"'):
        return [s.strip() for s in f1[1:-1].split(",")]
    return None


def dv_accept(wb, mx, rule, sheet, row, col, value, cell_ref):
    """Return (accepted: bool, reason: str)."""
    rtype = rule["type"]
    if blank(value):
        if not rule["allow_blank"]:
            return False, "blank not allowed"
        return True, "blank allowed"
    if rtype == "list":
        vals = resolve_rule_list(wb, rule, sheet, row)
        if vals is None:
            return False, "list source unresolved"
        return any(cmp_vals("=", value, v) is True for v in vals), "list membership"
    if rtype == "custom":
        anchor_row, _ = dv_anchor_row(rule["sqref"])
        f = shift_formula(rule["formula1"], anchor_row, row)
        res = mx.eval_text(sheet, "=" + f)
        if isinstance(res, Err):
            return False, f"custom error {res}"
        return truthy(res) is True, "custom formula"
    if rtype in ("date", "whole", "decimal"):
        v = norm_scalar(value)
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            return False, "not a number/date"
        if rtype == "whole" and float(v) != int(v):
            return False, "not an integer"
        lo = float(rule["formula1"]) if rule.get("formula1") not in (None, "") else None
        hi = float(rule["formula2"]) if rule.get("formula2") not in (None, "") else None
        op = rule.get("operator") or "between"
        if op == "between":
            ok = (lo is None or v >= lo) and (hi is None or v <= hi)
        elif op == "greaterThan":
            ok = v > lo
        elif op == "lessThan":
            ok = v < lo
        elif op == "greaterThanOrEqual":
            ok = v >= lo
        elif op == "lessThanOrEqual":
            ok = v <= lo
        else:
            raise ValueError(op)
        return ok, f"{rtype} {op}"
    raise ValueError(rtype)


# ----------------------------------------------------------------------
# Conditional-formatting simulator (subset used by the two check columns)
# ----------------------------------------------------------------------
class XStr(str):
    def __eq__(self, other):
        return str(self).casefold() == str(other).casefold()

    def __ne__(self, other):
        return not self.__eq__(other)

    def __hash__(self):
        return hash(str(self).casefold())


def eval_cf_formula(text, trow, tcol, getter, anchor):
    r0, c0 = anchor
    s = text[1:] if text.startswith("=") else text

    def resolve(ref):
        m = re.match(r"^(\$?)([A-Z]{1,2})(\$?)(\d+)$", ref)
        col = column_index_from_string(m.group(2)) + (0 if m.group(1) == "$" else (tcol - c0))
        row = int(m.group(4)) + (0 if m.group(3) == "$" else (trow - r0))
        return row, col

    # replace cell references by literals from the (recalculated) sheet values
    out, i, n, inq = [], 0, len(s), False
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
        m = re.match(r"\$?[A-Z]{1,2}\$?\d+", s[i:])
        if m and (i == 0 or not (s[i - 1].isalnum() or s[i - 1] == "_")):
            rr, cc = resolve(m.group(0))
            v = getter(rr, cc)
            if v is None:
                out.append("None")
            elif isinstance(v, str):
                out.append("XStr(" + repr(v) + ")")
            else:
                out.append(repr(v))
            i += len(m.group(0))
            continue
        if s.startswith("<>", i):
            out.append("!=")
            i += 2
            continue
        if ch == "=":
            out.append("==")
            i += 1
            continue
        out.append(ch)
        i += 1
    py = "".join(out)
    py = re.sub(r"\bAND\s*\(", "AND_(", py)
    return bool(eval(py, {"__builtins__": {}}, {"AND_": lambda *a: all(a), "XStr": XStr}))


def sqref_cells(sqref):
    for part in str(sqref).split():
        c1, r1, c2, r2 = range_boundaries(part)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                yield r, c


def simulate_cf(ws, getter):
    rules = []
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            rules.append((rule.priority, str(cf.sqref), rule))
    rules.sort(key=lambda x: x[0])
    applied = {}
    for priority, sqref, rule in rules:
        if rule.type != "expression":
            continue
        formula = rule.formula[0]
        for (r, c) in sqref_cells(sqref):
            if (r, c) in applied:
                continue
            c1, r1, c2, r2 = range_boundaries(str(sqref).split()[0])
            if eval_cf_formula(formula, r, c, getter, (r1, c1)):
                applied[(r, c)] = priority
    return applied


def get_val(sol, sheet, ref):
    suffix = f"{sheet}'!{ref}".upper()
    for k, v in sol.items():
        if k.upper().endswith(suffix):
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
ERRORS = ("#DIV/0!", "#VALUE!", "#NAME?", "#REF!", "#N/A", "#NUM!", "#NULL!", "Err:", "#CYCLE")


def numer(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def match_value(got, exp, tol=1e-6):
    """Compare an engine/evaluator value against the plain-Python expectation."""
    if isinstance(got, Err):
        return False
    if isinstance(exp, str):
        if exp == "":
            return got is None or got == "" or (isinstance(got, str) and got == "")
        if isinstance(got, str):
            return got == exp
        return False
    if numer(exp):
        if isinstance(got, bool):
            return False
        if isinstance(got, (int, float)):
            return abs(float(got) - float(exp)) <= tol
        return False
    return got == exp


def read_sheet_rows(wb):
    ws2, ws3, ws4 = wb[SH2], wb[SH3], wb[SH4]
    r2 = [(ws2[f"C{6 + i}"].value, ws2[f"H{6 + i}"].value) for i in range(12)]
    r3 = [(ws3[f"C{6 + i}"].value, ws3[f"D{6 + i}"].value, ws3[f"F{6 + i}"].value, ws3[f"G{6 + i}"].value)
          for i in range(12)]
    r4 = [(ws4[f"A{6 + i}"].value, ws4[f"B{6 + i}"].value, ws4[f"C{6 + i}"].value, ws4[f"D{6 + i}"].value,
           ws4[f"E{6 + i}"].value, ws4[f"F{6 + i}"].value, ws4[f"G{6 + i}"].value, ws4[f"H{6 + i}"].value)
          for i in range(12)]
    return r2, r3, r4


def apply_edits_to_wb(wb, edits):
    for sheet, cells in edits.items():
        ws = wb[sheet]
        for ref, val in cells.items():
            ws[ref] = val


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(ROOT.parent / "tmp" / "dropdown-verify.json"))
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

    # ================= 1. inventory =================
    chk(wb.sheetnames == SHEETS, ("inventory", "sheetnames", wb.sheetnames, SHEETS))
    chk(len(wb.sheetnames) >= 4, ("inventory", "sheet count", len(wb.sheetnames)))
    chk(bool(wb.calculation.fullCalcOnLoad), ("inventory", "fullCalcOnLoad"))
    chk(wb.properties.creator == "SheetLab" and wb.properties.lastModifiedBy == "SheetLab",
        ("inventory", "properties", wb.properties.creator, wb.properties.lastModifiedBy))
    with zipfile.ZipFile(XLSX) as z:
        names_zip = z.namelist()
    chk(not any("vbaProject" in n for n in names_zip), ("inventory", "macro part present"))

    # ================= 2. defined names =================
    actual_names = {n: wb.defined_names[n].attr_text for n in wb.defined_names}
    chk(set(actual_names) == set(EXPECTED_NAMES), ("names", "set", sorted(actual_names), sorted(EXPECTED_NAMES)))
    for name, ref in EXPECTED_NAMES.items():
        chk(actual_names.get(name) == ref, ("names", name, ref, actual_names.get(name)))
    # resolve every list name and compare with the independent expected list
    got_items = defined_range_values(wb, "지출항목")
    chk(got_items == [r[0] for r in EXPENSE_TABLE], ("names", "지출항목 values", got_items))
    chk(defined_range_values(wb, "지출코드") == [r[1] for r in EXPENSE_TABLE], ("names", "지출코드 values"))
    chk(defined_range_values(wb, "지출계정") == [r[2] for r in EXPENSE_TABLE], ("names", "지출계정 values"))
    chk(defined_range_values(wb, "지출세율") == [r[3] for r in EXPENSE_TABLE], ("names", "지출세율 values"))
    chk(defined_range_values(wb, "지출증빙") == [r[4] for r in EXPENSE_TABLE], ("names", "지출증빙 values"))
    chk(defined_range_values(wb, "상태목록") == STATUS_LIST, ("names", "상태목록 values"))
    chk(defined_range_values(wb, "대분류목록") == [c for c, _ in CATEGORIES], ("names", "대분류목록 values"))
    for cat, subs in CATEGORIES:
        chk(defined_range_values(wb, cat) == subs, ("names", f"INDIRECT target {cat}", subs, defined_range_values(wb, cat)))
        chk(cat in defined_range_values(wb, "대분류목록"), ("names", f"{cat} in 대분류목록"))
    # VLOOKUP table: 8 rows × 6 cols
    tbl = wb[SH5]
    flat = [tbl.cell(7 + i, 1 + j).value for i in range(8) for j in range(6)]
    exp_flat = [v for row in EXPENSE_TABLE for v in row]
    chk(flat == exp_flat, ("names", "지출표 data", flat[:6], exp_flat[:6]))

    # ================= 3. data-validation spec =================
    dv_dump = {}
    for sheet in SHEETS:
        ws = wb[sheet]
        actual = []
        for dv in ws.data_validations.dataValidation:
            actual.append(dict(sqref=str(dv.sqref), type=dv.type, operator=dv.operator,
                               formula1=dv.formula1, formula2=dv.formula2,
                               allow_blank=bool(dv.allow_blank), errorStyle=dv.errorStyle,
                               errorTitle=dv.errorTitle, error=dv.error,
                               promptTitle=dv.promptTitle, prompt=dv.prompt,
                               showErrorMessage=bool(dv.showErrorMessage),
                               showInputMessage=bool(dv.showInputMessage)))
        dv_dump[sheet] = actual
        exp = EXPECTED_DV[sheet]
        chk(len(actual) == len(exp), (sheet, "dv count", len(exp), len(actual)))
        for e in exp:
            match = [a for a in actual if a["sqref"] == e["sqref"]]
            chk(len(match) == 1, (sheet, "dv sqref", e["sqref"], [a["sqref"] for a in actual]))
            if not match:
                continue
            a = match[0]
            for k, v in e.items():
                chk(a.get(k) == v, (sheet, f"dv {e['sqref']} {k}", v, a.get(k)))
            chk(a["showErrorMessage"] is True and a["showInputMessage"] is True,
                (sheet, f"dv {e['sqref']} message flags", a["showErrorMessage"], a["showInputMessage"]))
            chk(a["formula1"] is not None and a["errorTitle"] and a["error"] and a["prompt"],
                (sheet, f"dv {e['sqref']} texts present"))
    summary["dv_rules"] = sum(len(v) for v in dv_dump.values())

    # ================= 4. formula inventory =================
    formula_cells_actual = {}
    for sheet in SHEETS:
        ws = wb[sheet]
        cells_f = sorted(c.coordinate for row in ws.iter_rows() for c in row
                         if c.data_type == "f")
        formula_cells_actual[sheet] = cells_f
        chk(cells_f == FORMULA_CELLS[sheet], (sheet, "formula cell list", FORMULA_CELLS[sheet], cells_f))
        # guide-sheet texts that begin with '=' must stay text (data_type 's'), never formulas
        if sheet == SH1:
            eq_text = [(c.coordinate, c.data_type) for row in ws.iter_rows() for c in row
                       if isinstance(c.value, str) and c.value.startswith("=") and c.data_type != "s"]
            chk(eq_text == [], (sheet, "'=' guide text must be string cells", eq_text[:5]))
            n_guide = sum(1 for row in ws.iter_rows() for c in row
                          if isinstance(c.value, str) and c.value.startswith("=") and c.data_type == "s")
            chk(n_guide >= 10, (sheet, "guide formula texts present", n_guide))
        else:
            eq_text = sorted(c.coordinate for row in ws.iter_rows() for c in row
                             if isinstance(c.value, str) and c.value.startswith("=") and c.data_type != "f")
            chk(eq_text == [], (sheet, "'=' text cells on data sheets", eq_text[:5]))
    summary["formula_cells"] = {k: len(v) for k, v in formula_cells_actual.items()}
    summary["formula_cells_total"] = sum(len(v) for v in formula_cells_actual.values())

    # key formula contracts (text-level)
    ws2, ws3, ws4, ws5 = wb[SH2], wb[SH3], wb[SH4], wb[SH5]
    chk(ws2["D6"].value == '=IF($C6="","",XLOOKUP($C6,지출항목,지출코드,"",0))', ("contract", "D6", ws2["D6"].value))
    chk(ws2["G6"].value == '=IF($C6="","",XLOOKUP($C6,지출항목,지출세율,"",0))', ("contract", "G6", ws2["G6"].value))
    chk(ws2["I6"].value == '=IF(OR($H6="",$G6=""),"",ROUND($H6*$G6,0))', ("contract", "I6", ws2["I6"].value))
    chk("COUNTIF(INDIRECT($C6),$D6)" in ws3["I6"].value, ("contract", "sheet3 I6", ws3["I6"].value))
    chk("COUNTIF($A$6:$A$17,$A6)>1" in ws4["I6"].value, ("contract", "sheet4 I6", ws4["I6"].value))
    chk("신청번호 중복" in ws4["I6"].value and "필수 입력 누락" in ws4["I6"].value
        and "대분류·소분류 불일치" in ws4["I6"].value and "정상" in ws4["I6"].value, ("contract", "sheet4 I6 labels"))
    chk(ws5["B32"].value == "=COUNTA(B27:B30)", ("contract", "sheet5 B32", ws5["B32"].value))

    # ================= 5. shipped data read back =================
    def dnorm(v):
        if isinstance(v, datetime):
            return v.date()
        if isinstance(v, tuple):
            return tuple(dnorm(x) for x in v)
        return v

    r2, r3, r4 = read_sheet_rows(wb)
    exp_r2 = [(r[0], r[2]) for r in EXAMPLE_EXPENSES]
    chk([dnorm(x) for x in r2[:10]] == [dnorm(x) for x in exp_r2], ("data", "sheet2 rows", exp_r2, r2[:10]))
    exp_r3 = [(r[2], r[3], r[5], r[6] // r[5]) for r in EXAMPLE_REQUESTS]
    chk([dnorm(x) for x in r3[:10]] == [dnorm(x) for x in exp_r3], ("data", "sheet3 rows", exp_r3, r3[:10]))
    exp_r4 = [tuple(r) for r in EXAMPLE_REQUESTS]
    chk([dnorm(x) for x in r4[:10]] == [dnorm(x) for x in exp_r4], ("data", "sheet4 rows", exp_r4, r4[:10]))
    # dates equal by calendar day (openpyxl returns datetime)
    for i in range(10):
        got = wb[SH2][f"B{6 + i}"].value
        chk(isinstance(got, (datetime, date)) and got.date() == EXAMPLE_EXPENSES[i][1] if isinstance(got, datetime)
            else got == EXAMPLE_EXPENSES[i][1], ("data", f"sheet2 B{6 + i}", EXAMPLE_EXPENSES[i][1], got))
    # blank ready rows 16-17 in every sheet
    for i in (10, 11):
        rr = 6 + i
        chk(all(blank(wb[SH2][f"{c}{rr}"].value) for c in "ABCH"), ("data", f"sheet2 blank row {rr}"))
        chk(all(blank(wb[SH3][f"{c}{rr}"].value) for c in "ABCDEFG"), ("data", f"sheet3 blank row {rr}"))
        chk(all(blank(wb[SH4][f"{c}{rr}"].value) for c in "ABCDEFGH"), ("data", f"sheet4 blank row {rr}"))

    # ================= 6. data-validation acceptance simulation =================
    mx = MiniExcel(wb)
    dv_pass, dv_blank_untouched, dv_fail = 0, 0, []
    for sheet in (SH2, SH3, SH4):
        ws = wb[sheet]
        for rule in dv_dump[sheet]:
            for (r, c) in sqref_cells(rule["sqref"]):
                val = ws.cell(r, c).value
                ref = f"{get_column_letter(c)}{r}"
                if blank(val):
                    if rule["allow_blank"] is False:
                        dv_blank_untouched += 1
                    continue
                ok, why = dv_accept(wb, mx, rule, sheet, r, c, val, ref)
                chk(ok, (sheet, f"dv accept {ref}", why, repr(val)))
                if ok:
                    dv_pass += 1
                else:
                    dv_fail.append((sheet, ref, why))
    summary["dv_cells_accepted"] = dv_pass
    summary["dv_blank_cells_in_required_ranges"] = dv_blank_untouched
    summary["dv_cells_rejected"] = len(dv_fail)
    # independent expected count of non-blank cells inside validated ranges:
    #   sheet2 C6:C17 -> 10 ; sheet3 C6:C17 & D6:D17 -> 20 ; sheet4 A6:H17 rows 6..15 -> 80  => 110
    #   required (allow_blank=False) ranges: sheet4 A..H rows 16-17 are untouched blanks -> 8 x 2 = 16
    chk(dv_pass == 110, ("dv", "accepted non-blank cells", 110, dv_pass))
    chk(dv_blank_untouched == 16, ("dv", "untouched blank cells in required ranges", 16, dv_blank_untouched))

    # ---------- negative controls: the checker must reject bad input ----------
    control_total = 0

    def set_and_test(sheet, ref, value, rule, expect_ok, label):
        nonlocal control_total
        control_total += 1
        ws = wb[sheet]
        old = ws[ref].value
        ws[ref] = value
        mx.memo.clear()
        r = ws[ref].row
        c = ws[ref].column
        ok, why = dv_accept(wb, mx, rule, sheet, r, c, ws[ref].value, ref)
        ws[ref] = old
        mx.memo.clear()
        chk(ok is expect_ok, ("control", label, expect_ok, ok, why, repr(value)))

    rule4 = {x["sqref"]: x for x in dv_dump[SH4]}
    rule3 = {x["sqref"]: x for x in dv_dump[SH3]}
    rule2 = {x["sqref"]: x for x in dv_dump[SH2]}
    # duplicates
    set_and_test(SH4, "A6", "REQ-002", rule4["A6:A17"], False, "dup A6=REQ-002 rejected")
    set_and_test(SH4, "A16", "REQ-001", rule4["A6:A17"], False, "dup A16=REQ-001 rejected")
    set_and_test(SH4, "A16", "REQ-011", rule4["A6:A17"], True, "new A16=REQ-011 accepted")
    set_and_test(SH4, "A6", "", rule4["A6:A17"], False, "blank A6 rejected")
    # dates
    set_and_test(SH4, "B6", date(2025, 12, 31), rule4["B6:B17"], False, "date 2025-12-31 rejected")
    set_and_test(SH4, "B6", date(2028, 1, 1), rule4["B6:B17"], False, "date 2028-01-01 rejected")
    set_and_test(SH4, "B6", date(2026, 1, 1), rule4["B6:B17"], True, "date 2026-01-01 accepted")
    set_and_test(SH4, "B6", date(2027, 12, 31), rule4["B6:B17"], True, "date 2027-12-31 accepted")
    set_and_test(SH4, "B6", "어제", rule4["B6:B17"], False, "date text rejected")
    # lists
    set_and_test(SH4, "C6", "없는분류", rule4["C6:C17"], False, "cat not in list rejected")
    set_and_test(SH4, "C6", "전산장비", rule4["C6:C17"], True, "cat in list accepted")
    set_and_test(SH2, "C6", "식대", rule2["C6:C17"], False, "sheet2 unknown item rejected")
    set_and_test(SH2, "C6", "복리후생비", rule2["C6:C17"], False, "sheet2 account name rejected")
    set_and_test(SH4, "H6", "대기", rule4["H6:H17"], False, "status 대기 rejected")
    set_and_test(SH4, "H6", "검토 중", rule4["H6:H17"], True, "status 검토 중 accepted")
    # INDIRECT lists
    set_and_test(SH4, "D7", "필기구", rule4["D6:D17"], False, "sub not in selected cat rejected")
    set_and_test(SH4, "D7", "모니터·주변기기", rule4["D6:D17"], True, "sub in selected cat accepted")
    set_and_test(SH4, "D16", "필기구", rule4["D6:D17"], False, "sub with blank parent rejected")
    set_and_test(SH3, "D6", "저장장치", rule3["D6:D17"], False, "sheet3 sub mismatch rejected")
    set_and_test(SH3, "D6", "파일·바인더", rule3["D6:D17"], True, "sheet3 sub match accepted")
    # custom text rules
    set_and_test(SH4, "E6", "a", rule4["E6:E17"], False, "1-char item rejected")
    set_and_test(SH4, "E6", "   ", rule4["E6:E17"], False, "whitespace item rejected")
    set_and_test(SH4, "E6", "ab", rule4["E6:E17"], True, "2-char item accepted")
    set_and_test(SH4, "E6", "  펜 12 ", rule4["E6:E17"], True, "padded 2-char item accepted after TRIM")
    set_and_test(SH4, "E6", "  펜 ", rule4["E6:E17"], False, "padded 1-char item rejected after TRIM")
    set_and_test(SH4, "E6", "", rule4["E6:E17"], False, "blank item rejected by custom rule")
    # whole number
    for v, exp in ((0, False), (1, True), (99, True), (100, False), (1.5, False), (-3, False), ("두개", False)):
        set_and_test(SH4, "F6", v, rule4["F6:F17"], exp, f"whole qty {v!r}")
    # decimal
    for v, exp in ((0, False), (-100, False), (0.5, True), (14400, True), ("만원", False)):
        set_and_test(SH4, "G6", v, rule4["G6:G17"], exp, f"decimal amount {v!r}")
    summary["dv_control_cases"] = control_total

    # ================= 7. scenarios: standalone evaluator + formulas engine =================
    scenarios = [
        ("BASE", {}),
        ("S2_CHANGE", {SH2: {"C6": "교통비"}}),
        ("S2_ADD", {SH2: {"C16": "경조사", "H16": 50000}}),
        ("S2_CLEAR", {SH2: {"C6": None, "H6": None}}),
        ("S2_NOTFOUND", {SH2: {"C7": "여비"}}),
        ("S3_CHANGE_CAT", {SH3: {"C6": "전산장비"}}),
        ("S3_FIX", {SH3: {"C6": "전산장비", "D6": "소프트웨어"}}),
        ("S3_ADD", {SH3: {"C16": "복리후생", "D16": "건강검진", "F16": 2, "G16": 15000}}),
        ("S3_BADCAT", {SH3: {"C8": "없는분류"}}),
        ("S4_DUP", {SH4: {"A16": "REQ-002", "B16": date(2026, 12, 30), "C16": "사무용품",
                          "D16": "필기구", "E16": "볼펜", "F16": 1, "G16": 10000, "H16": "접수"}}),
        ("S4_MISSING", {SH4: {"E6": None}}),
        ("S4_MISMATCH", {SH4: {"D7": "필기구"}}),
        ("S4_BADNAME", {SH4: {"C8": "없는분류", "D8": "아무거나"}}),
    ]
    ENGINE_SKIP = {
        SH3: {f"I{r}" for r in range(6, 18)},
        SH4: {f"I{r}" for r in range(6, 18)} | {"B19"},
    }

    def expected_for(wb_cur):
        a, b, c = read_sheet_rows(wb_cur)
        return {SH2: sheet2_model(a), SH3: sheet3_model(b), SH4: sheet4_model(c), SH5: sheet5_model()}

    scenario_results = {}
    engine_cells_checked = 0
    evaluator_cells_checked = 0

    for name, edits in scenarios:
        # ---- in-memory workbook for the standalone evaluator (and CF simulation)
        wb_cur = openpyxl.load_workbook(XLSX)
        if edits:
            apply_edits_to_wb(wb_cur, edits)
        exp = expected_for(wb_cur)
        mx_cur = MiniExcel(wb_cur)
        for sheet in (SH2, SH3, SH4, SH5):
            chk(set(exp[sheet]) == set(FORMULA_CELLS[sheet]), (name, sheet, "model coverage",
                                                               sorted(set(FORMULA_CELLS[sheet]) ^ set(exp[sheet]))))
            for ref in FORMULA_CELLS[sheet]:
                got = mx_cur.value(sheet, ref)
                evaluator_cells_checked += 1
                chk(match_value(got, exp[sheet][ref]), (name, sheet, ref, "evaluator", exp[sheet][ref], got))
        # ---- CF simulation on the check columns (using evaluator outputs)
        for sheet, green_label in ((SH3, "일치"), (SH4, "정상")):
            ws_cur = wb_cur[sheet]
            getter = lambda r, c, s=sheet: mx_cur.value(s, f"{get_column_letter(c)}{r}")
            applied = simulate_cf(ws_cur, getter)
            exp_green = {(6 + i, 9) for i in range(12) if exp[sheet][f"I{6 + i}"] == green_label}
            exp_red = {(6 + i, 9) for i in range(12) if exp[sheet][f"I{6 + i}"] not in ("", green_label)}
            got_green = {k for k, p in applied.items() if p == 1}
            got_red = {k for k, p in applied.items() if p == 2}
            chk(got_green == exp_green, (name, sheet, "CF green cells", sorted(exp_green), sorted(got_green)))
            chk(got_red == exp_red, (name, sheet, "CF red cells", sorted(exp_red), sorted(got_red)))

        # ---- formulas engine on a temp file
        tmp = tempfile.mkdtemp()
        p = os.path.join(tmp, "case.xlsx")
        shutil.copy(XLSX, p)
        if edits:
            wbt = openpyxl.load_workbook(p)
            apply_edits_to_wb(wbt, edits)
            wbt.save(p)
        xl = formulas.ExcelModel().loads(p).finish()
        sol = xl.calculate()
        for sheet in (SH2, SH3, SH4, SH5):
            skip = ENGINE_SKIP.get(sheet, set())
            for ref in FORMULA_CELLS[sheet]:
                exp_v = exp[sheet][ref]
                if ref in skip:
                    continue
                got = get_val(sol, sheet, ref)
                engine_cells_checked += 1
                # formula error guard
                if isinstance(got, str):
                    chk(not any(got.startswith(e) for e in ERRORS), (name, sheet, ref, "engine error", got))
                chk(match_value(got, exp_v), (name, sheet, ref, "engine", exp_v, got))
        shutil.rmtree(tmp, ignore_errors=True)
        scenario_results[name] = {
            "sheet2": {k: exp[SH2][k] for k in ("H18", "I18", "J18")},
            "sheet3": {k: exp[SH3][k] for k in ("H18", "I6", "I7", "I8", "I16")},
            "sheet4": {k: exp[SH4][k] for k in ("I6", "I7", "I8", "I16", "B19", "B20", "E20")},
        }

    summary["engine_cell_checks"] = engine_cells_checked
    summary["evaluator_cell_checks"] = evaluator_cells_checked
    summary["engine_skipped_cells"] = sorted({f"{s}!{r}" for s, refs in ENGINE_SKIP.items() for r in refs})

    # ================= 8. CF rule spec =================
    cf_dump = {}
    for sheet in (SH3, SH4):
        ws = wb[sheet]
        actual = []
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                actual.append(dict(priority=rule.priority, ranges=str(cf.sqref), formula=rule.formula[0],
                                   fill=rule.dxf.fill.bgColor.rgb[-6:], font=rule.dxf.font.color.rgb[-6:],
                                   bold=bool(rule.dxf.font.b)))
        actual.sort(key=lambda x: x["priority"])
        cf_dump[sheet] = actual
        exp_cf = EXPECTED_CF[sheet]
        chk(len(actual) == len(exp_cf), (sheet, "cf count", len(exp_cf), len(actual)))
        for e, a in zip(exp_cf, actual):
            for k, v in e.items():
                chk(a.get(k) == v, (sheet, f"cf p{e['priority']} {k}", v, a.get(k)))
    for sheet in (SH1, SH2, SH5):
        chk(sum(len(cf.rules) for cf in wb[sheet].conditional_formatting) == 0, (sheet, "unexpected cf"))
    # base CF sets (sanity printout)
    mx0 = MiniExcel(wb)
    base_cf = {}
    for sheet, label in ((SH3, "일치"), (SH4, "정상")):
        applied = simulate_cf(wb[sheet], lambda r, c, s=sheet: mx0.value(s, f"{get_column_letter(c)}{r}"))
        base_cf[sheet] = {"green": sorted({r for (r, c), p in applied.items() if p == 1}),
                          "red": sorted({r for (r, c), p in applied.items() if p == 2})}
        chk(all(wb[sheet][f"I{r}"].value for r in base_cf[sheet]["green"]), (sheet, "green rows have check text"))
    summary["cf_base"] = base_cf

    # ================= 9. PII scan =================
    blobs = []
    for s in wb.worksheets:
        for row in s.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    blobs.append(c.value)
        for dv in s.data_validations.dataValidation:
            for attr in ("errorTitle", "error", "promptTitle", "prompt", "formula1", "formula2"):
                v = getattr(dv, attr)
                if isinstance(v, str):
                    blobs.append(v)
    blobs.extend(actual_names.keys())
    blobs.extend(actual_names.values())
    blobs.append(str(wb.properties.title))
    blobs.append(str(wb.properties.description))
    blob = "\n".join(b for b in blobs if b)
    for pname, rx in PII_PATTERNS.items():
        hits = rx.findall(blob)
        chk(not hits, ("pii", pname, hits[:5]))
    summary["scanned_strings"] = len(blobs)

    # ================= report =================
    print("==================================================")
    print(f"checks: {total_checks}, failures: {len(failures)}")
    if failures:
        for f in failures[:60]:
            print("  FAIL", f)
        sys.exit(1)

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump({"checks": total_checks, "failures": 0, "summary": summary,
                   "dv": dv_dump, "names": actual_names, "cf": cf_dump,
                   "scenarios": scenario_results}, fh, ensure_ascii=False, indent=1)
    print("ALL PASS —", out_path)
    print("  dv rules:", summary["dv_rules"], "| dv accepted cells:", summary["dv_cells_accepted"],
          "| dv rejected cells:", summary["dv_cells_rejected"], "| positive/negative controls:",
          summary["dv_control_cases"], "| untouched blanks in required ranges:",
          summary["dv_blank_cells_in_required_ranges"])
    print("  formula cells:", summary["formula_cells_total"], summary["formula_cells"])
    print("  engine cell checks:", summary["engine_cell_checks"], "| evaluator cell checks:",
          summary["evaluator_cell_checks"], "| engine-skipped:",
          len(summary["engine_skipped_cells"]))
    for name, res in scenario_results.items():
        print(" ", name, "→ s2:", res["sheet2"], "| s4:", res["sheet4"]["B19"], "| s3 I6:", res["sheet3"]["I6"])


if __name__ == "__main__":
    main()

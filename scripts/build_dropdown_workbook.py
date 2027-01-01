#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build dropdown-dependent-practice.xlsx (SheetLab guide #5).

Sheets
  1_사용방법             — how to use, data-validation & defined-name answer key, 4-step how-to, FAQ
  2_기본_드롭다운_연동    — 10 expense rows + 2 ready rows; 항목 dropdown → 코드·계정과목·증빙·부가세율 (XLOOKUP), VAT & total
  3_종속_드롭다운         — 10 supply-request rows; 대분류 dropdown → 소분류 dropdown via INDIRECT + defined names, mismatch check
  4_입력폼_실전           — 10 request-form rows + 2 blank rows; unique ID, date, dependent list, text, number rules, 검증 열
  5_기준데이터           — list source tables: expense code table, status list, category → subcategory columns (named ranges)

All names, amounts and dates are fictional. No personal information. No macros.
Run from the repository root:  python3 scripts/build_dropdown_workbook.py
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "downloads" / "dropdown-dependent-practice.xlsx"

# ---------- palette (SheetLab emerald) ----------
EMERALD_900 = "064E3B"
EMERALD_800 = "065F46"
EMERALD_700 = "047857"
EMERALD_500 = "10B981"
EMERALD_100 = "D1FAE5"
EMERALD_50 = "ECFDF5"
AMBER_700 = "B45309"
AMBER_50 = "FFFBEB"
INK = "0F172A"
INK2 = "1E293B"
MUTED = "475569"
LINE = "CBD5E1"
LINE_SOFT = "E2E8F0"
SOFT = "F8FAFC"
INPUT_FILL = "E0F2FE"   # light blue input cells
INPUT_LINE = "3B82F6"
INPUT_FONT = "1D4ED8"
CALC_FILL = "F1F5F9"
WHITE = "FFFFFF"
TEAL = "0F766E"

# conditional-formatting colours (also used by the renderer / verifier)
CF_RED_FILL, CF_RED_FONT = "FEE2E2", "991B1B"
CF_GREEN_FILL, CF_GREEN_FONT = "D1FAE5", "065F46"

THIN = Side(style="thin", color=LINE)
THIN_SOFT = Side(style="thin", color=LINE_SOFT)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_INPUT = Border(left=Side(style="thin", color=INPUT_LINE), right=Side(style="thin", color=INPUT_LINE),
                      top=Side(style="thin", color=INPUT_LINE), bottom=Side(style="thin", color=INPUT_LINE))

FONT_NAME = "맑은 고딕"
WON = '#,##0"원"'
PCT = "0%"
DATE_FMT = "yyyy-mm-dd"

wb = Workbook()
wb.calculation.fullCalcOnLoad = True
wb.properties.creator = "SheetLab"
wb.properties.lastModifiedBy = "SheetLab"
wb.properties.title = "엑셀 드롭다운 목록 + 선택값 연동 실전 3종 — 예제 워크북"
wb.properties.subject = "SheetLab guide #5 practice workbook"
wb.properties.keywords = "Excel, data validation, dropdown, INDIRECT, XLOOKUP, defined names"
wb.properties.description = "SheetLab 5편 무료 예제 워크북. 100% 가상 데이터, 매크로 없음."
wb.properties.category = "Excel template"


def cell(ws, ref, value=None, *, size=10, bold=False, color=INK2, fill=None, border=BORDER,
         fmt=None, h="left", v="center", wrap=False, italic=False, as_text=False):
    c = ws[ref]
    if value is not None:
        c.value = value
        # text that begins with '=' (e.g. a rule formula shown in the guide sheet)
        # must stay text, not become a formula
        if as_text and isinstance(value, str) and value.startswith("="):
            c.data_type = "s"
    c.font = Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.border = border
    c.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    if fmt:
        c.number_format = fmt
    return c


def merge(ws, rng, value=None, **kw):
    ws.merge_cells(rng)
    first = rng.split(":")[0]
    c = cell(ws, first, value, **kw)
    border = kw.get("border", BORDER)
    fill = kw.get("fill")
    for row in ws[rng]:
        for cc in row:
            if border:
                cc.border = border
            if fill:
                cc.fill = PatternFill("solid", fgColor=fill)
    return c


def section(ws, rng, text):
    return merge(ws, rng, text, size=11.5, bold=True, color=WHITE, fill=EMERALD_800,
                 border=Border(bottom=Side(style="thin", color=EMERALD_900)), h="left")


def cf_rule(formula, fill, font_color, bold=False):
    return FormulaRule(formula=[formula], fill=PatternFill(bgColor=fill),
                       font=Font(color=font_color, bold=bold), stopIfTrue=False)


def serial(d):
    """Excel 1900-date-system serial number for a date."""
    return (d - date(1899, 12, 30)).days


# ======================================================================
# Shared fictional data (also mirrored in scripts/verify_dropdown_dependent.py)
# ======================================================================
EXPENSE_HDR = ["항목", "코드", "계정과목", "부가세율", "기본 증빙", "담당 승인"]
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

STATUS_HDR = ["상태", "의미", "다음 단계"]
STATUS_TABLE = [
    ("접수", "담당자에게 새로 들어온 신청", "검토 시작"),
    ("검토 중", "예산·재고를 확인하는 중", "승인 또는 반려"),
    ("승인", "구매 진행이 확정됨", "발주 · 입고"),
    ("반려", "예산 초과·중복 등으로 반려", "신청자에게 안내"),
    ("완료", "구매·지급까지 끝남", "지출 결의 마감"),
]

CATEGORIES = [
    ("사무용품", ["필기구", "용지·봉투", "데스크용품", "파일·바인더"]),
    ("전산장비", ["모니터·주변기기", "케이블·어댑터", "저장장치", "소프트웨어"]),
    ("복리후생", ["커피·다과", "사내행사", "교통지원", "건강검진"]),
    ("시설관리", ["조명·전등", "냉난방", "청소용품", "보수·수리"]),
]

EXPENSES = [  # sheet 2: (항목, 사용일, 공급가액)
    ("식비", date(2026, 12, 21), 12000),
    ("교통비", date(2026, 12, 22), 55000),
    ("통신비", date(2026, 12, 23), 39000),
    ("도서·교육", date(2026, 12, 24), 28000),
    ("식비", date(2026, 12, 26), 18500),
    ("의료·건강", date(2026, 12, 27), 15000),
    ("경조사", date(2026, 12, 28), 100000),
    ("교통비", date(2026, 12, 29), 12500),
    ("주거·관리비", date(2026, 12, 30), 250000),
    ("기타", date(2026, 12, 30), 9000),
]

REQUESTS = [  # sheets 3 & 4: (신청번호, 신청일, 대분류, 소분류, 품목, 수량, 금액/단가, 상태)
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

# Sheet 3 shows the same requests as unit-price rows: (신청일, 대분류, 소분류, 품목, 수량, 단가)
SUPPLIES = [
    (r[1], r[2], r[3], r[4], r[5], r[6] // r[5]) for r in REQUESTS
]

DISCLAIMER = ("※ SheetLab 5편 「엑셀 드롭다운 목록 + 선택값 연동 실전 3종 (데이터 유효성 검사)」의 무료 예제 워크북입니다. "
              "이름·금액·날짜는 모두 가상의 예시이며 실제 인물·계정과 무관합니다. "
              "파란 칸이 입력 칸이고, 셀을 누르면 오른쪽 화살표(드롭다운)가 나타납니다. 매크로는 없습니다.")


# ======================================================================
# SHEET 5 (built first so names can be defined) : 5_기준데이터
# ======================================================================
ws5 = wb.active
ws5.title = "5_기준데이터"
ws5.sheet_properties.tabColor = MUTED
for k, v in {"A": 22, "B": 18, "C": 18, "D": 14, "E": 18, "F": 14}.items():
    ws5.column_dimensions[k].width = v

ws5.row_dimensions[1].height = 30
merge(ws5, "A1:F1", "기준 데이터 — 드롭다운 목록 원본 (여기를 고치면 드롭다운과 수식이 바로 따라옵니다)",
      size=17, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws5, "A2:F2", "표 A 지출 항목 코드표 8개  ·  표 B 신청 상태 5개  ·  표 C 대분류별 소분류 4×4  ·  이름 정의 12개  ·  100% 가상 데이터",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws5.row_dimensions[3].height = 40
merge(ws5, "A3:F3", DISCLAIMER, size=9.5, color=AMBER_700, fill=AMBER_50, wrap=True,
      border=Border(left=Side(style="medium", color=AMBER_700), right=THIN, top=THIN, bottom=THIN))

# ---- Table A: expense code table (rows 7..14)
section(ws5, "A5:F5", "표 A. 지출 항목 코드표 — 2_기본_드롭다운_연동의 드롭다운 원본 · 이름 정의 지출항목 · 지출코드 · 지출계정 · 지출증빙 · 지출세율 · 지출표")
for i, h in enumerate(EXPENSE_HDR):
    cell(ws5, f"{chr(65 + i)}6", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws5.row_dimensions[6].height = 24
for i, row in enumerate(EXPENSE_TABLE):
    rr = 7 + i
    ws5.row_dimensions[rr].height = 24
    cell(ws5, f"A{rr}", row[0], bold=True, color=EMERALD_800)
    cell(ws5, f"B{rr}", row[1], h="center", bold=True)
    cell(ws5, f"C{rr}", row[2], h="center")
    cell(ws5, f"D{rr}", row[3], h="center", fmt=PCT)
    cell(ws5, f"E{rr}", row[4], h="center")
    cell(ws5, f"F{rr}", row[5], h="center")

# ---- Table B: status list (rows 18..22)
section(ws5, "A16:F16", "표 B. 신청 상태 목록 — 4_입력폼_실전의 상태 드롭다운 (이름 정의 상태목록)")
for i, h in enumerate(STATUS_HDR):
    cell(ws5, f"{chr(65 + i)}17", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws5.row_dimensions[17].height = 24
for i, row in enumerate(STATUS_TABLE):
    rr = 18 + i
    ws5.row_dimensions[rr].height = 22
    cell(ws5, f"A{rr}", row[0], bold=True, color=EMERALD_800, h="center")
    cell(ws5, f"B{rr}", row[1], h="left", color=MUTED)
    cell(ws5, f"C{rr}", row[2], h="center", color=MUTED)

# ---- Table C: dependent lists (header row 26 = 대분류 list, items 27..30)
section(ws5, "A24:E24", "표 C. 종속 드롭다운 — 26행 머리글이 대분류 목록, 각 열이 이름 정의(사무용품·전산장비·복리후생·시설관리)가 됩니다 (이름 정의 대분류목록 = B26:E26)")
ws5.row_dimensions[26].height = 24
cell(ws5, "A26", "대분류 →", bold=True, color=EMERALD_800, h="right", fill=EMERALD_50)
for j, (cat, subs) in enumerate(CATEGORIES):
    col = chr(66 + j)  # B..E
    cell(ws5, f"{col}26", cat, bold=True, color=WHITE, fill=TEAL, h="center")
    for i, sub in enumerate(subs):
        rr = 27 + i
        ws5.row_dimensions[rr].height = 22
        cell(ws5, f"{col}{rr}", sub, h="center", color=EMERALD_800, bold=False)

cell(ws5, "A32", "소분류 개수", bold=True, color=MUTED, h="right", fill=SOFT)
for j in range(4):
    col = chr(66 + j)
    cell(ws5, f"{col}32", f"=COUNTA({col}27:{col}30)", h="center", color=MUTED, fill=CALC_FILL)

merge(ws5, "A34:F34",
      "이름 정의 규칙: 대분류 이름(사무용품·전산장비·복리후생·시설관리)을 그대로 이름 정의로 만들면 D열의 =INDIRECT($C6)가 고른 대분류의 목록을 찾아옵니다. "
      "표 A의 항목(B7:B14)을 고치면 2_기본_드롭다운_연동의 드롭다운과 XLOOKUP 결과가 즉시 바뀝니다.",
      size=9, color=MUTED, wrap=True, border=None)
ws5.row_dimensions[34].height = 30

ws5.freeze_panes = "A1"
ws5.sheet_view.showGridLines = False
ws5.page_setup.orientation = "landscape"
ws5.page_setup.fitToWidth = 1
ws5.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ======================================================================
# Defined names (12)
# ======================================================================
REF = "'5_기준데이터'!"
DEFINED = {
    "지출항목": f"{REF}$A$7:$A$14",
    "지출코드": f"{REF}$B$7:$B$14",
    "지출계정": f"{REF}$C$7:$C$14",
    "지출세율": f"{REF}$D$7:$D$14",
    "지출증빙": f"{REF}$E$7:$E$14",
    "지출표": f"{REF}$A$7:$F$14",
    "상태목록": f"{REF}$A$18:$A$22",
    "대분류목록": f"{REF}$B$26:$E$26",
    "사무용품": f"{REF}$B$27:$B$30",
    "전산장비": f"{REF}$C$27:$C$30",
    "복리후생": f"{REF}$D$27:$D$30",
    "시설관리": f"{REF}$E$27:$E$30",
}
for name, ref in DEFINED.items():
    wb.defined_names.add(DefinedName(name, attr_text=ref))


# ======================================================================
# SHEET 2 : 2_기본_드롭다운_연동
# ======================================================================
ws2 = wb.create_sheet("2_기본_드롭다운_연동")
ws2.sheet_properties.tabColor = EMERALD_500
for k, v in {"A": 6, "B": 12, "C": 13, "D": 10, "E": 13, "F": 13, "G": 9, "H": 12, "I": 11, "J": 12}.items():
    ws2.column_dimensions[k].width = v

ws2.row_dimensions[1].height = 30
merge(ws2, "A1:J1", "① 기본 드롭다운 + 코드 자동 연동 — 지출 결의 대장 (가상)",
      size=17, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws2, "A2:J2", "C열 항목을 드롭다운에서 고르면 D~G열 코드·계정과목·증빙·부가세율이 XLOOKUP으로 자동 입력되고, H열 공급가액만 넣으면 부가세·합계가 계산됩니다",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws2.row_dimensions[3].height = 32
merge(ws2, "A3:J3",
      '핵심 수식  D6 =IF($C6="","",XLOOKUP($C6,지출항목,지출코드,"",0))   ·   I6 =IF(OR($H6="",$G6=""),"",ROUND($H6*$G6,0))   ·   드롭다운 C6:C17 원본 = 이름 정의 지출항목',
      size=9.5, color=EMERALD_800, fill=EMERALD_50, wrap=True)

for i, h in enumerate(["번호", "사용일", "항목", "코드", "계정과목", "증빙", "부가세율", "공급가액", "부가세", "합계"]):
    cell(ws2, f"{chr(65 + i)}5", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws2.row_dimensions[5].height = 24

for i in range(12):  # rows 6..17 (10 data + 2 ready rows)
    rr = 6 + i
    ws2.row_dimensions[rr].height = 24
    if i < len(EXPENSES):
        item, day, amount = EXPENSES[i]
        cell(ws2, f"A{rr}", i + 1, h="center", color=MUTED)
        cell(ws2, f"B{rr}", day, h="center", fmt=DATE_FMT)
        cell(ws2, f"C{rr}", item, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws2, f"H{rr}", amount, h="right", fmt=WON, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    else:
        cell(ws2, f"A{rr}", None, h="center", color=MUTED)
        cell(ws2, f"B{rr}", None, h="center", fmt=DATE_FMT)
        cell(ws2, f"C{rr}", None, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws2, f"H{rr}", None, h="right", fmt=WON, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws2, f"D{rr}", f'=IF($C{rr}="","",XLOOKUP($C{rr},지출항목,지출코드,"",0))', h="center", bold=True, fill=CALC_FILL)
    cell(ws2, f"E{rr}", f'=IF($C{rr}="","",XLOOKUP($C{rr},지출항목,지출계정,"",0))', h="center", fill=CALC_FILL)
    cell(ws2, f"F{rr}", f'=IF($C{rr}="","",XLOOKUP($C{rr},지출항목,지출증빙,"",0))', h="center", fill=CALC_FILL)
    cell(ws2, f"G{rr}", f'=IF($C{rr}="","",XLOOKUP($C{rr},지출항목,지출세율,"",0))', h="center", fmt=PCT, fill=CALC_FILL)
    cell(ws2, f"I{rr}", f'=IF(OR($H{rr}="",$G{rr}=""),"",ROUND($H{rr}*$G{rr},0))', h="right", fmt=WON, fill=CALC_FILL)
    cell(ws2, f"J{rr}", f'=IF(OR($H{rr}="",$G{rr}=""),"",$H{rr}+$I{rr})', h="right", fmt=WON, bold=True, fill=CALC_FILL)

ws2.row_dimensions[18].height = 26
merge(ws2, "A18:G18", "합계 (10건 + 예비 2행 자동 포함)", size=10.5, bold=True, color=EMERALD_900, fill=EMERALD_50, h="right")
for col in "HIJ":
    cell(ws2, f"{col}18", f"=SUM({col}6:{col}17)", h="right", fmt=WON, bold=True, fill=EMERALD_50, color=EMERALD_900)

dv2 = DataValidation(type="list", formula1="지출항목", allow_blank=True,
                     showErrorMessage=True, errorStyle="stop",
                     errorTitle="목록에서 고르세요",
                     error="항목은 목록에 있는 값만 입력할 수 있습니다.",
                     showInputMessage=True, promptTitle="지출 항목",
                     prompt="목록에서 고르세요. 목록은 5_기준데이터 A7:A14를 고치면 바로 바뀝니다.")
ws2.add_data_validation(dv2)
dv2.add("C6:C17")

ws2.row_dimensions[20].height = 24
merge(ws2, "A20:J20",
      '파란 칸 C6:C17(항목 · 드롭다운) · H6:H17(공급가액) = 입력 칸   ·   회색 칸 D:G·I:J = 수식   ·   16~17행은 비어 있어도 수식이 미리 들어 있어 C열에 항목을 고르면 바로 계산됩니다.',
      size=9, color=MUTED, border=None)

ws2.freeze_panes = "A6"
ws2.sheet_view.showGridLines = False
ws2.page_setup.orientation = "landscape"
ws2.page_setup.fitToWidth = 1
ws2.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ======================================================================
# SHEET 3 : 3_종속_드롭다운
# ======================================================================
ws3 = wb.create_sheet("3_종속_드롭다운")
ws3.sheet_properties.tabColor = EMERALD_500
for k, v in {"A": 6, "B": 12, "C": 12, "D": 17, "E": 24, "F": 7, "G": 11, "H": 12, "I": 15}.items():
    ws3.column_dimensions[k].width = v

ws3.row_dimensions[1].height = 30
merge(ws3, "A1:I1", "② 종속(연동) 드롭다운 — 대분류를 고르면 소분류 목록이 그에 맞게 바뀝니다 (가상)",
      size=17, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws3, "A2:I2", "C열 대분류를 고르면 D열 드롭다운이 =INDIRECT($C6)로 그 대분류의 소분류만 보여 줍니다 · I열은 대분류와 소분류가 어긋났는지 자동으로 확인합니다",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws3.row_dimensions[3].height = 32
merge(ws3, "A3:I3",
      '핵심 수식  D열 데이터 유효성 검사 =INDIRECT($C6)   ·   I6 =IF(OR($C6="",$D6=""),"",IFERROR(IF(COUNTIF(INDIRECT($C6),$D6)=0,"대분류와 불일치","일치"),"대분류 확인"))   ·   이름 정의: 대분류목록 · 사무용품 · 전산장비 · 복리후생 · 시설관리',
      size=9.5, color=EMERALD_800, fill=EMERALD_50, wrap=True)

for i, h in enumerate(["번호", "신청일", "대분류", "소분류", "품명", "수량", "단가", "금액", "확인"]):
    cell(ws3, f"{chr(65 + i)}5", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws3.row_dimensions[5].height = 24

for i in range(12):  # rows 6..17
    rr = 6 + i
    ws3.row_dimensions[rr].height = 24
    if i < len(SUPPLIES):
        day, cat, sub, name, qty, unit = SUPPLIES[i]
        cell(ws3, f"A{rr}", i + 1, h="center", color=MUTED)
        cell(ws3, f"B{rr}", day, h="center", fmt=DATE_FMT)
        cell(ws3, f"C{rr}", cat, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws3, f"D{rr}", sub, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws3, f"E{rr}", name, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws3, f"F{rr}", qty, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws3, f"G{rr}", unit, h="right", fmt=WON, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    else:
        cell(ws3, f"A{rr}", None, h="center", color=MUTED)
        cell(ws3, f"B{rr}", None, h="center", fmt=DATE_FMT)
        for col in "CD":
            cell(ws3, f"{col}{rr}", None, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws3, f"E{rr}", None, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws3, f"F{rr}", None, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws3, f"G{rr}", None, h="right", fmt=WON, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws3, f"H{rr}", f'=IF(OR($F{rr}="",$G{rr}=""),"",$F{rr}*$G{rr})', h="right", fmt=WON, bold=True, fill=CALC_FILL)
    cell(ws3, f"I{rr}",
         f'=IF(OR($C{rr}="",$D{rr}=""),"",IFERROR(IF(COUNTIF(INDIRECT($C{rr}),$D{rr})=0,"대분류와 불일치","일치"),"대분류 확인"))',
         h="center", bold=True, fill=CALC_FILL)

ws3.row_dimensions[18].height = 26
merge(ws3, "A18:G18", "합계 금액 (10건 + 예비 2행 자동 포함)", size=10.5, bold=True, color=EMERALD_900, fill=EMERALD_50, h="right")
cell(ws3, "H18", "=SUM(H6:H17)", h="right", fmt=WON, bold=True, fill=EMERALD_50, color=EMERALD_900)
cell(ws3, "I18", None, fill=EMERALD_50)

dv3_cat = DataValidation(type="list", formula1="대분류목록", allow_blank=True,
                         showErrorMessage=True, errorStyle="stop",
                         errorTitle="목록에서 고르세요",
                         error="사무용품 · 전산장비 · 복리후생 · 시설관리 중 하나만 입력할 수 있습니다.",
                         showInputMessage=True, promptTitle="대분류",
                         prompt="대분류를 고르면 D열 소분류 목록이 그에 맞게 바뀝니다.")
ws3.add_data_validation(dv3_cat)
dv3_cat.add("C6:C17")

dv3_sub = DataValidation(type="list", formula1="INDIRECT($C6)", allow_blank=True,
                         showErrorMessage=True, errorStyle="stop",
                         errorTitle="먼저 대분류를 고르세요",
                         error="소분류는 C열 대분류를 고른 뒤 그 목록에서 선택하세요.",
                         showInputMessage=True, promptTitle="소분류",
                         prompt="선택한 대분류(사무용품 등)의 소분류만 목록에 나옵니다.")
ws3.add_data_validation(dv3_sub)
dv3_sub.add("D6:D17")

# check column colour (ties back to guide #4 conditional formatting)
ws3.conditional_formatting.add("I6:I17", cf_rule('$I6="일치"', CF_GREEN_FILL, CF_GREEN_FONT))
ws3.conditional_formatting.add("I6:I17", cf_rule('AND($I6<>"",$I6<>"일치")', CF_RED_FILL, CF_RED_FONT))

ws3.row_dimensions[20].height = 24
merge(ws3, "A20:I20",
      '파란 칸 C6:G17 = 입력 칸   ·   C열 대분류(드롭다운 =대분류목록) → D열 소분류(드롭다운 =INDIRECT($C6))   ·   I열 확인은 4편 조건부 서식으로 일치=초록 / 불일치=빨강입니다.',
      size=9, color=MUTED, border=None)

ws3.freeze_panes = "A6"
ws3.sheet_view.showGridLines = False
ws3.page_setup.orientation = "landscape"
ws3.page_setup.fitToWidth = 1
ws3.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ======================================================================
# SHEET 4 : 4_입력폼_실전
# ======================================================================
ws4 = wb.create_sheet("4_입력폼_실전")
ws4.sheet_properties.tabColor = EMERALD_500
for k, v in {"A": 11, "B": 12, "C": 12, "D": 17, "E": 22, "F": 7, "G": 12, "H": 10, "I": 17}.items():
    ws4.column_dimensions[k].width = v

ws4.row_dimensions[1].height = 30
merge(ws4, "A1:I1", "③ 실무 입력 폼 — 비품 구매 신청 (중복·오타·빈 칸을 데이터 유효성 검사로 막습니다) · 가상",
      size=16, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws4, "A2:I2", "신청번호는 중복 금지 · 신청일은 2026~2027년만 · 대분류→소분류는 종속 드롭다운 · 품목은 2글자 이상 · 수량은 1~99 정수 · 금액은 0보다 큼 · 상태는 목록에서만",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws4.row_dimensions[3].height = 32
merge(ws4, "A3:I3",
      '검증 열 I6 =IF($A6="","",IF(COUNTIF($A$6:$A$17,$A6)>1,"신청번호 중복",IF(OR($B6="",$C6="",$D6="",$E6="",$F6="",$G6="",$H6=""),"필수 입력 누락",IF(IFERROR(COUNTIF(INDIRECT($C6),$D6),0)=0,"대분류·소분류 불일치","정상"))))',
      size=9.5, color=EMERALD_800, fill=EMERALD_50, wrap=True)

for i, h in enumerate(["신청번호", "신청일", "대분류", "소분류", "품목", "수량", "예상금액", "상태", "검증"]):
    cell(ws4, f"{chr(65 + i)}5", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws4.row_dimensions[5].height = 24

for i in range(12):  # rows 6..17 (10 filled + 2 blank input rows)
    rr = 6 + i
    ws4.row_dimensions[rr].height = 24
    if i < len(REQUESTS):
        req, day, cat, sub, name, qty, amount, status = REQUESTS[i]
        cell(ws4, f"A{rr}", req, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"B{rr}", day, h="center", fmt=DATE_FMT, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"C{rr}", cat, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"D{rr}", sub, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"E{rr}", name, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"F{rr}", qty, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"G{rr}", amount, h="right", fmt=WON, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"H{rr}", status, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    else:
        cell(ws4, f"A{rr}", None, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"B{rr}", None, h="center", fmt=DATE_FMT, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"C{rr}", None, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"D{rr}", None, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"E{rr}", None, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"F{rr}", None, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"G{rr}", None, h="right", fmt=WON, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
        cell(ws4, f"H{rr}", None, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws4, f"I{rr}",
         f'=IF($A{rr}="","",IF(COUNTIF($A$6:$A$17,$A{rr})>1,"신청번호 중복",IF(OR($B{rr}="",$C{rr}="",$D{rr}="",$E{rr}="",$F{rr}="",$G{rr}="",$H{rr}=""),"필수 입력 누락",IF(IFERROR(COUNTIF(INDIRECT($C{rr}),$D{rr}),0)=0,"대분류·소분류 불일치","정상"))))',
         h="center", bold=True, fill=CALC_FILL)

# ---- data validation rules (8)
DV4 = []
dv = DataValidation(type="custom", formula1="COUNTIF($A$6:$A$17,A6)=1", allow_blank=False,
                    showErrorMessage=True, errorStyle="stop",
                    errorTitle="이미 있는 신청번호입니다",
                    error="신청번호는 한 번만 등록할 수 있습니다. 새 번호(REQ-011 등)를 입력하세요.",
                    showInputMessage=True, promptTitle="신청번호",
                    prompt="REQ-011 형식으로 한 번만 입력하세요(중복 금지).")
ws4.add_data_validation(dv); dv.add("A6:A17"); DV4.append(dv)

dv = DataValidation(type="date", operator="between",
                    formula1=str(serial(date(2026, 1, 1))), formula2=str(serial(date(2027, 12, 31))),
                    allow_blank=False, showErrorMessage=True, errorStyle="stop",
                    errorTitle="날짜를 확인하세요",
                    error="2026-01-01 ~ 2027-12-31 사이의 날짜만 입력할 수 있습니다.",
                    showInputMessage=True, promptTitle="신청일",
                    prompt="예: 2026-12-30 (날짜 형식).")
ws4.add_data_validation(dv); dv.add("B6:B17"); DV4.append(dv)

dv = DataValidation(type="list", formula1="대분류목록", allow_blank=False,
                    showErrorMessage=True, errorStyle="stop",
                    errorTitle="대분류를 고르세요",
                    error="사무용품 · 전산장비 · 복리후생 · 시설관리 중에서 고르세요.",
                    showInputMessage=True, promptTitle="대분류",
                    prompt="먼저 대분류를 고르세요.")
ws4.add_data_validation(dv); dv.add("C6:C17"); DV4.append(dv)

dv = DataValidation(type="list", formula1="INDIRECT($C6)", allow_blank=False,
                    showErrorMessage=True, errorStyle="stop",
                    errorTitle="먼저 대분류를 고르세요",
                    error="소분류는 C열 대분류를 고른 뒤 그 목록에서 선택하세요.",
                    showInputMessage=True, promptTitle="소분류",
                    prompt="C열 대분류에 맞는 소분류만 나옵니다.")
ws4.add_data_validation(dv); dv.add("D6:D17"); DV4.append(dv)

dv = DataValidation(type="custom", formula1='AND(E6<>"",LEN(TRIM(E6))>=2)', allow_blank=False,
                    showErrorMessage=True, errorStyle="stop",
                    errorTitle="품목을 입력하세요",
                    error="품목은 빈칸 없이 2글자 이상 입력하세요.",
                    showInputMessage=True, promptTitle="품목",
                    prompt="예: 젤펜 0.5 (12자루)")
ws4.add_data_validation(dv); dv.add("E6:E17"); DV4.append(dv)

dv = DataValidation(type="whole", operator="between", formula1="1", formula2="99",
                    allow_blank=False, showErrorMessage=True, errorStyle="stop",
                    errorTitle="수량은 1~99",
                    error="수량은 1에서 99 사이의 정수로 입력하세요.",
                    showInputMessage=True, promptTitle="수량",
                    prompt="1~99 정수")
ws4.add_data_validation(dv); dv.add("F6:F17"); DV4.append(dv)

dv = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                    allow_blank=False, showErrorMessage=True, errorStyle="stop",
                    errorTitle="금액을 확인하세요",
                    error="예상금액은 0보다 큰 숫자로 입력하세요(원 단위).",
                    showInputMessage=True, promptTitle="예상금액",
                    prompt="원 단위 숫자 (예: 14400)")
ws4.add_data_validation(dv); dv.add("G6:G17"); DV4.append(dv)

dv = DataValidation(type="list", formula1="상태목록", allow_blank=False,
                    showErrorMessage=True, errorStyle="stop",
                    errorTitle="상태를 고르세요",
                    error="접수 · 검토 중 · 승인 · 반려 · 완료 중 하나만 입력할 수 있습니다.",
                    showInputMessage=True, promptTitle="상태",
                    prompt="접수 · 검토 중 · 승인 · 반려 · 완료")
ws4.add_data_validation(dv); dv.add("H6:H17"); DV4.append(dv)

# ---- check column colouring (ties back to guide #4)
ws4.conditional_formatting.add("I6:I17", cf_rule('$I6="정상"', CF_GREEN_FILL, CF_GREEN_FONT))
ws4.conditional_formatting.add("I6:I17", cf_rule('AND($I6<>"",$I6<>"정상")', CF_RED_FILL, CF_RED_FONT))

# ---- summary block (rows 19-20)
ws4.row_dimensions[19].height = 28
cell(ws4, "A19", "요약", bold=True, color=WHITE, fill=EMERALD_700)
merge(ws4, "B19:I19",
      '="신청 "&COUNTA($A$6:$A$17)&"건 · 검증 정상 "&COUNTIF($I$6:$I$17,"정상")&"건 · 확인 필요 "&(COUNTIF($I$6:$I$17,"신청번호 중복")+COUNTIF($I$6:$I$17,"필수 입력 누락")+COUNTIF($I$6:$I$17,"대분류·소분류 불일치"))&"건"',
      size=10.5, bold=True, color=EMERALD_900, fill=EMERALD_100)

ws4.row_dimensions[20].height = 26
cell(ws4, "A20", "예상금액 합계", bold=True, color=EMERALD_800, fill=EMERALD_50)
merge(ws4, "B20:C20", "=SUM($G$6:$G$17)", h="right", size=10.5, bold=True, color=EMERALD_900, fill=EMERALD_50, fmt=WON)
cell(ws4, "D20", "접수·검토 중", bold=True, color=EMERALD_800, fill=EMERALD_50, h="center")
cell(ws4, "E20", '=COUNTIF($H$6:$H$17,"접수")+COUNTIF($H$6:$H$17,"검토 중")', h="center", size=10.5, bold=True, color=EMERALD_900, fill=EMERALD_50)
cell(ws4, "F20", "건", size=9, color=MUTED, border=None)

ws4.row_dimensions[22].height = 24
merge(ws4, "A22:I22",
      '파란 칸 A6:H17 = 입력 칸(모두 데이터 유효성 검사가 걸려 있음)   ·   회색 칸 I6:I17 = 검증 수식   ·   16~17행은 빈 입력 줄입니다. 붙여넣기에는 유효성 검사가 걸리지 않으므로 I열 검증과 조건부 서식이 한 번 더 잡아 줍니다.',
      size=9, color=MUTED, border=None)

ws4.freeze_panes = "A6"
ws4.sheet_view.showGridLines = False
ws4.page_setup.orientation = "landscape"
ws4.page_setup.fitToWidth = 1
ws4.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ======================================================================
# SHEET 1 : 1_사용방법
# ======================================================================
ws1 = wb.create_sheet("1_사용방법", 0)
ws1.sheet_properties.tabColor = EMERALD_700
for k, v in {"A": 20, "B": 30, "C": 46, "D": 42}.items():
    ws1.column_dimensions[k].width = v

ws1.row_dimensions[1].height = 30
merge(ws1, "A1:D1", "엑셀 드롭다운 목록 + 선택값 연동 실전 3종 — 예제 워크북",
      size=18, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws1, "A2:D2", "기본 드롭다운·코드 자동 연동 · 종속(연동) 드롭다운 · 실무 입력 폼 · 시트 5개 · 데이터 유효성 검사 11개 · 이름 정의 12개 · 매크로 없음",
      size=10.5, color=MUTED, fill=EMERALD_50, border=None)
ws1.row_dimensions[3].height = 50
merge(ws1, "A3:D3", DISCLAIMER, size=10, color=AMBER_700, fill=AMBER_50, wrap=True,
      border=Border(left=Side(style="medium", color=AMBER_700), right=THIN, top=THIN, bottom=THIN))

r = 5
section(ws1, f"A{r}:D{r}", "① 시트 안내 — 무엇을 배우고, 무엇을 바꿔 보나")
r += 1
for col, txt in zip("ABCD", ["시트", "무엇을 배우나", "검증 규칙", "바꿔 볼 것"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
sheets_guide = [
    ("2_기본_드롭다운_연동",
     "C열 항목 드롭다운에서 고르면 D~G열 코드·계정과목·증빙·부가세율이 XLOOKUP으로 자동 입력됩니다",
     "데이터 유효성 검사 1개 · C6:C17 목록",
     "C6의 '식비'를 '교통비'로 바꿔 코드·부가세율(10%→0%)·합계가 따라 바뀌는지 보기"),
    ("3_종속_드롭다운",
     "C열 대분류를 고르면 D열 소분류 드롭다운이 =INDIRECT($C6)로 그 대분류의 소분류만 보여 줍니다",
     "데이터 유효성 검사 2개 · C6:C17, D6:D17",
     "C6을 '사무용품' → '전산장비'로 바꾸고 D6 드롭다운을 열어 목록이 바뀌었는지 보기"),
    ("4_입력폼_실전",
     "신청번호 중복, 날짜 범위, 종속 드롭다운, 품목 2글자 이상, 수량 1~99 정수, 금액 > 0, 상태 목록을 한 화면에서 막습니다",
     "데이터 유효성 검사 8개 · A6:H17",
     "A16에 REQ-002를 입력해 중복 오류 메시지 보기 · C7을 바꿔 I7 '대분류·소분류 불일치' 보기"),
    ("5_기준데이터",
     "모든 드롭다운 목록의 원본(표 A 지출 코드표 · 표 B 상태 · 표 C 대분류별 소분류)과 이름 정의가 여기 있습니다",
     "— (원본 데이터 · 이름 정의 12개)",
     "표 A의 A7 '식비'를 '식대'로 바꾸면 2번 시트 드롭다운과 수식이 바로 따라 바뀝니다"),
]
for row in sheets_guide:
    r += 1
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{r}", val, wrap=True, bold=(col == "A"),
             color=(EMERALD_800 if col == "A" else INK2), size=9.5)
    ws1.row_dimensions[r].height = 44
r += 2

section(ws1, f"A{r}:D{r}", "② 데이터 유효성 검사 정답표 (데이터 > 데이터 유효성 검사에서 그대로 확인됩니다)")
r += 1
for col, txt in zip("ABCD", ["시트 · 적용 범위", "유형 · 조건", "원본 목록 / 수식", "오류 메시지 (스타일 중지)"]) :
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
dv_table = [
    ("2_기본_드롭다운_연동 · C6:C17", "목록 (드롭다운)", "=지출항목  →  '5_기준데이터'!$A$7:$A$14", "목록에서 고르세요 — 항목은 목록에 있는 값만"),
    ("3_종속_드롭다운 · C6:C17", "목록 (드롭다운)", "=대분류목록  →  '5_기준데이터'!$B$26:$E$26", "목록에서 고르세요 — 대분류 4개 중 하나만"),
    ("3_종속_드롭다운 · D6:D17", "목록 · INDIRECT", "=INDIRECT($C6)  →  고른 대분류의 이름 정의", "먼저 대분류를 고르세요 — C열을 먼저 고르세요"),
    ("4_입력폼_실전 · A6:A17", "사용자 지정 (중복 금지)", "=COUNTIF($A$6:$A$17,A6)=1", "이미 있는 신청번호입니다 — 한 번만 등록"),
    ("4_입력폼_실전 · B6:B17", "날짜 · 사이 (2026-01-01 ~ 2027-12-31)", "DATE(2026,1,1) ~ DATE(2027,12,31)", "날짜를 확인하세요 — 범위 밖 날짜 차단"),
    ("4_입력폼_실전 · C6:C17", "목록 (드롭다운)", "=대분류목록", "대분류를 고르세요 — 4개 중에서"),
    ("4_입력폼_실전 · D6:D17", "목록 · INDIRECT", "=INDIRECT($C6)", "먼저 대분류를 고르세요 — C열을 먼저"),
    ("4_입력폼_실전 · E6:E17", "사용자 지정 (빈 칸·짧은 글 금지)", '=AND(E6<>"",LEN(TRIM(E6))>=2)', "품목을 입력하세요 — 2글자 이상"),
    ("4_입력폼_실전 · F6:F17", "정수 · 사이 (1 ~ 99)", "1 ~ 99", "수량은 1~99 — 정수만"),
    ("4_입력폼_실전 · G6:G17", "10진수 · 다음보다 큼 (0)", "> 0", "금액을 확인하세요 — 0보다 큰 숫자"),
    ("4_입력폼_실전 · H6:H17", "목록 (드롭다운)", "=상태목록  →  '5_기준데이터'!$A$18:$A$22", "상태를 고르세요 — 5개 중 하나만"),
]
for i, row in enumerate(dv_table, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), as_text=True,
             color=(EMERALD_800 if col == "A" else INK2), size=9.5)
    ws1.row_dimensions[rr].height = 28
r += len(dv_table) + 2

section(ws1, f"A{r}:D{r}", "③ 이름 정의 12개 (수식 > 이름 관리자에서 확인 · 수정)")
r += 1
for col, txt in zip("ABCD", ["이름", "가리키는 범위", "쓰는 곳", "왜 이름으로 만드나"]) :
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
names_table = [
    ("지출항목", "'5_기준데이터'!$A$7:$A$14", "2번 시트 C열 드롭다운 원본 · XLOOKUP 찾을 범위", "목록이 늘어도 이름만 고치면 됨"),
    ("지출코드 · 지출계정 · 지출증빙 · 지출세율", "$B$7:$B$14 · $C$7:$C$14 · $E$7:$E$14 · $D$7:$D$14", "XLOOKUP이 돌려줄 값 범위", "열 순서가 바뀌어도 수식이 안 깨짐"),
    ("지출표", "'5_기준데이터'!$A$7:$F$14", "VLOOKUP 호환 수식의 표 범위", "VLOOKUP은 표 전체가 필요"),
    ("상태목록", "'5_기준데이터'!$A$18:$A$22", "4번 시트 H열 상태 드롭다운", "상태 문구를 한 곳에서 관리"),
    ("대분류목록", "'5_기준데이터'!$B$26:$E$26", "3·4번 시트 C열 대분류 드롭다운", "26행 머리글 = 대분류 4개"),
    ("사무용품 · 전산장비 · 복리후생 · 시설관리", "각 열의 27~30행 ($B$27:$B$30 등)", "D열 =INDIRECT($C6)가 찾는 목록", "대분류 이름과 이름 정의가 같아야 함"),
]
for i, row in enumerate(names_table, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), as_text=True,
             color=(EMERALD_800 if col == "A" else INK2), size=9.5)
    ws1.row_dimensions[rr].height = 30
r += len(names_table) + 2

section(ws1, f"A{r}:D{r}", "④ 기본 드롭다운 만들기 — 4단계")
r += 1
for col, txt in zip("ABCD", ["단계", "할 일", "어디서 · 무엇을", "확인할 것"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
steps1 = [
    ("1", "목록 원본 준비", "5_기준데이터 A7:A14처럼 목록이 될 값만 한 줄로 늘어놓습니다. 빈 칸이 끼면 목록 끝이 잘립니다.", "목록에 빈 칸이 없는지"),
    ("2", "드롭다운 걸 범위 선택", "2_기본_드롭다운_연동의 C6:C17을 고릅니다(빈 예비 행까지 넉넉히).", "범위의 첫 셀이 C6인지"),
    ("3", "데이터 > 데이터 유효성 검사 > 설정", "허용: '목록' · 원본: =지출항목 (또는 ='5_기준데이터'!$A$7:$A$14) · '드롭다운 표시' 체크.", "원본 칸에 = 와 이름"),
    ("4", "오류 메시지 입력 후 확인", "'잘못된 데이터 입력 시'에서 스타일 '중지' · 제목 '목록에서 고르세요' · 메시지 입력. 입력 메시지 탭에서 안내 문구도 넣습니다.", "목록 밖 값을 입력해 오류 확인"),
]
for i, row in enumerate(steps1, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col in "AB"), as_text=True,
             color=(EMERALD_800 if col == "B" else INK2), size=9.5)
    ws1.row_dimensions[rr].height = 34
r += len(steps1) + 2

section(ws1, f"A{r}:D{r}", "⑤ 종속 드롭다운 만들기 — 이름 정의 4단계 (INDIRECT)")
r += 1
for col, txt in zip("ABCD", ["단계", "할 일", "어디서 · 무엇을", "확인할 것"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
steps2 = [
    ("1", "대분류 목록 만들기", "5_기준데이터 B26:E26에 사무용품·전산장비·복리후생·시설관리 머리글을 두고, 그 아래 각 열에 소분류를 적습니다.", "머리글과 대분류 글자가 한 글자까지 같아야 함"),
    ("2", "대분류 이름을 이름 정의로", "각 열의 머리글(사무용품 등)을 선택 > 수식 > 이름 정의 > 이름이 '사무용품', 범위가 $B$27:$B$30인지 확인.", "이름 = 대분류 글자 그대로"),
    ("3", "대분류 드롭다운", "C6:C17에 데이터 유효성 검사 > 목록 > 원본 =대분류목록.", "C열에 4개가 나오는지"),
    ("4", "소분류 드롭다운", "D6:D17에 데이터 유효성 검사 > 목록 > 원본 =INDIRECT($C6). $C6은 범위 첫 행(D6) 기준 상대참조라 아래 행은 $C7·$C8로 따라 내려갑니다.", "C6을 바꾸면 D6 목록이 바뀌는지"),
]
for i, row in enumerate(steps2, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col in "AB"), as_text=True,
             color=(EMERALD_800 if col == "B" else INK2), size=9.5)
    ws1.row_dimensions[rr].height = 40
r += len(steps2) + 2

section(ws1, f"A{r}:D{r}", "⑥ XLOOKUP / VLOOKUP 호환 수식 (2_기본_드롭다운_연동의 D~G열)")
r += 1
for col, txt in zip("ABCD", ["함수", "수식 예시 (D6 코드)", "되는 버전", "메모"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
compat = [
    ("XLOOKUP (워크북에 들어 있는 수식)",
     '=IF($C6="","",XLOOKUP($C6,지출항목,지출코드,"",0))',
     "Excel 365 · Excel 2021 · Google Sheets · LibreOffice 24+",
     "찾을 범위가 어느 열이든 되고, 없으면 \"\"를 돌려줌"),
    ("VLOOKUP (Excel 2019 이하 호환)",
     '=IF($C6="","",VLOOKUP($C6,지출표,2,FALSE))',
     "Excel 2007 이상 · Google Sheets · LibreOffice",
     "표의 첫 열에서 찾고 2번째 열을 돌려줌 · 정확히 일치(FALSE) 필수"),
    ("INDEX + MATCH (왼쪽 열 조회 호환)",
     '=IF($C6="","",INDEX(지출코드,MATCH($C6,지출항목,0)))',
     "모든 버전 · Google Sheets · LibreOffice",
     "VLOOKUP으로 못 하는 왼쪽 열 조회도 가능"),
]
for i, row in enumerate(compat, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), as_text=True,
             color=(EMERALD_800 if col == "A" else INK2), size=9.5)
    ws1.row_dimensions[rr].height = 30
r += len(compat) + 2

section(ws1, f"A{r}:D{r}", "⑦ Google Sheets에서도 쓰려면")
r += 1
gs_notes = [
    "메뉴: 데이터 > 데이터 확인 > 범위에 표를 추가 > 기준: '드롭다운' > 기준을 '범위에서'로 두고 목록 범위를 잡습니다. (또는 셀 메뉴 > 드롭다운)",
    "이름 정의는 데이터 > 이름이 지정된 범위에서 만듭니다. 대분류별 이름(사무용품 등)을 만든 뒤 소분류 범위에 =INDIRECT($C6)를 쓰면 종속 드롭다운이 그대로 동작합니다.",
    "'잘못된 데이터 거부'를 켜고 도움말 텍스트에 오류 안내를 적으면 Excel의 오류 메시지와 같은 역할을 합니다. 빈 칸 금지에 해당하는 옵션은 없으므로 검증 열 수식으로 확인하세요.",
    "xlsx를 통째로 올리면 데이터 확인·이름이 대부분 유지되지만, 원본이 '지출항목' 같은 이름 대신 빈칸으로 보이면 기준을 '범위에서'로 다시 지정하세요.",
]
for t in gs_notes:
    merge(ws1, f"A{r}:D{r}", "• " + t, wrap=True, size=9.5)
    ws1.row_dimensions[r].height = 30
    r += 1
r += 1

section(ws1, f"A{r}:D{r}", "⑧ 바꿔 보기 — 이 셀들이 입력 칸입니다")
r += 1
for col, txt in zip("ABCD", ["시트", "입력 칸", "이렇게 바꿔 보기", "기대 결과"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
tests = [
    ("2_기본_드롭다운_연동", "C6:C17 (항목) · H6:H17 (공급가액)", "C6을 '식비' → '교통비'로",
     "D6 코드 E-1001 → E-1002, 계정과목 여비교통비, 부가세율 10% → 0%, 부가세 1,200 → 0원, 합계 13,200 → 12,000원"),
    ("2_기본_드롭다운_연동", "16~17행 예비 줄", "C16에 '경조사', H16에 50000 입력",
     "D16 E-1007 · E16 접대비 · F16 세금계산서 · G16 10% · I16 5,000원 · J16 55,000원이 자동으로 채워집니다"),
    ("3_종속_드롭다운", "C6 (대분류)", "D6의 드롭다운을 연 상태에서 C6을 '사무용품' → '전산장비'로",
     "D6 목록이 필기구·용지·봉투… 4개에서 모니터·주변기기·케이블·어댑터… 4개로 바뀝니다. D6 값(필기구)이 목록에 없으면 I6이 '대분류와 불일치'로 바뀝니다"),
    ("4_입력폼_실전", "A16:H17 (빈 입력 줄)", "A16에 REQ-002를 입력",
     "저장 번호 중복! 오류 제목 '이미 있는 신청번호입니다'가 뜨고 입력이 막힙니다. 붙여넣기로 중복이 들어오면 I열이 '신청번호 중복'으로 표시됩니다"),
    ("4_입력폼_실전", "E6 (품목)", "E6을 'a' 한 글자로 바꾸기",
     "오류 제목 '품목을 입력하세요'가 뜨고 막힙니다(공백을 뺀 2글자 이상)"),
    ("4_입력폼_실전", "F6 (수량)", "F6에 0 또는 1.5 입력",
     "오류 제목 '수량은 1~99'가 뜨고 막힙니다(1~99 정수만)"),
]
for i, row in enumerate(tests, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), size=9.5,
             color=(EMERALD_800 if col == "A" else INK2))
    ws1.row_dimensions[rr].height = 40
r += len(tests) + 2

section(ws1, f"A{r}:D{r}", "⑨ 자주 묻는 질문 (FAQ)")
r += 1
faqs = [
    ("Q1. 드롭다운 화살표가 안 보이는데요?",
     "A. 데이터 > 데이터 유효성 검사 > 설정에서 허용이 '목록'인지, '드롭다운 표시'가 체크되어 있는지 확인하세요. 범위가 일부만 잡혀 있거나 시트가 보호되어 있어도 화살표가 안 보입니다."),
    ("Q2. 목록 밖의 값을 입력했는데 그냥 들어가요.",
     "A. 유효성 검사 창의 '잘못된 데이터 입력 시' 탭에서 스타일이 '중지'인지, '잘못된 데이터 입력 시' 오류 상자를 표시가 체크되어 있는지 보세요. 다른 시트에서 복사해 붙여넣은 값에는 유효성 검사가 적용되지 않으므로 검증 열(4번 시트 I열)로 한 번 더 확인합니다."),
    ("Q3. 종속 드롭다운에서 D열을 눌렀는데 목록이 안 열려요.",
     "A. 먼저 C열 대분류를 고르세요. =INDIRECT($C6)는 C6 값과 이름이 똑같은 이름 정의를 찾습니다. 이름 정의 이름(사무용품 등)과 대분류 글자가 한 글자라도 다르면(띄어쓰기 포함) 찾지 못합니다."),
    ("Q4. 이름 정의를 엑셀에서 어떻게 만드나요?",
     "A. 목록이 될 셀 범위(예: B26:E26 또는 B27:B30)를 선택하고 수식 > 이름 정의 > 이름 칸에 '사무용품'처럼 대분류 글자 그대로 입력합니다. 수식 > 이름 관리자에서 나중에 범위를 고칠 수 있습니다."),
    ("Q5. Excel 2019 이하에서 XLOOKUP 수식이 #NAME?으로 나와요.",
     "A. XLOOKUP은 Excel 365·2021부터 있습니다. D~G열 수식을 ⑥의 VLOOKUP 호환 수식(=IF($C6=\"\",\"\",VLOOKUP($C6,지출표,2,FALSE)))으로 바꾸면 Excel 2007 이상에서도 동작합니다(2=코드, 3=계정과목, 4=부가세율, 5=증빙)."),
    ("Q6. 매크로가 필요한가요?",
     "A. 아니요. 모든 기능이 데이터 유효성 검사·이름 정의·일반 수식·조건부 서식만으로 동작합니다. .xlsx 하나, 매크로 없음."),
]
for q, a in faqs:
    merge(ws1, f"A{r}:D{r}", q, bold=True, color=EMERALD_900, fill=EMERALD_50)
    r += 1
    merge(ws1, f"A{r}:D{r}", a, wrap=True)
    ws1.row_dimensions[r].height = 34
    r += 1
r += 1
merge(ws1, f"A{r}:D{r}", "SheetLab · 엑셀 드롭다운 목록 + 선택값 연동 실전 3종 무료 예제 v1.0 · 2027-01-01 · 100% 가상 예시 데이터",
      size=9, color=MUTED, h="right", border=None)

ws1.sheet_view.showGridLines = False
ws1.page_setup.orientation = "portrait"
ws1.page_setup.fitToWidth = 1
ws1.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# sheet order 1..5
wb._sheets = [wb["1_사용방법"], wb["2_기본_드롭다운_연동"], wb["3_종속_드롭다운"], wb["4_입력폼_실전"], wb["5_기준데이터"]]

OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print("wrote", OUT, OUT.stat().st_size, "bytes")

wb2 = __import__("openpyxl").load_workbook(OUT)
for ws in wb2.worksheets:
    n_f = sum(1 for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
    n_cf = sum(len(cf.rules) for cf in ws.conditional_formatting)
    print(f"  {ws.title}: dims={ws.dimensions} dvs={len(ws.data_validations.dataValidation)} cf={n_cf} formulas={n_f}")
print("  defined names:", len(wb2.defined_names))

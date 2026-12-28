#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build conditional-formatting-practice.xlsx (SheetLab guide #4).

Sheets
  1_사용방법        — how to use, the full rule sheet (answer key), 4-step how-to, $ reference cheat sheet
  2_행전체_색칠     — 12 fake tasks; status in D colours the whole row A:G (4 rules, dropdown)
  3_중복값          — 12 fake applications + 2 blank rows; duplicate codes (2 rules, COUNTIF)
  4_예산_초과_경고  — 10 fake budget categories; over/near budget row colours, data bar, total row, result line

All names, amounts and dates are fictional. No personal information.
Run from the repository root:  python3 scripts/build_conditional_formatting.py
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "downloads" / "conditional-formatting-practice.xlsx"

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
CF_BLUE_FILL, CF_BLUE_FONT = "DBEAFE", "1D4ED8"
CF_GRAY_FILL, CF_GRAY_FONT = "E2E8F0", "475569"
CF_AMBER_FILL, CF_AMBER_FONT = "FEF3C7", "92400E"
CF_BAR_COLOR = "10B981"

THIN = Side(style="thin", color=LINE)
THIN_SOFT = Side(style="thin", color=LINE_SOFT)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_INPUT = Border(left=Side(style="thin", color=INPUT_LINE), right=Side(style="thin", color=INPUT_LINE),
                      top=Side(style="thin", color=INPUT_LINE), bottom=Side(style="thin", color=INPUT_LINE))

FONT_NAME = "맑은 고딕"
WON = '#,##0"원"'
PCT = "0.0%"
DATE_FMT = "yyyy-mm-dd"

wb = Workbook()
wb.calculation.fullCalcOnLoad = True


def cell(ws, ref, value=None, *, size=10, bold=False, color=INK2, fill=None, border=BORDER,
         fmt=None, h="left", v="center", wrap=False, italic=False, as_text=False):
    c = ws[ref]
    if value is not None:
        c.value = value
        # explanatory text that begins with '=' (e.g. a rule formula shown in the guide sheet)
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


DISCLAIMER = ("※ SheetLab 4편 「엑셀 조건부 서식 실전 3종 — 행 전체 색칠·중복값·예산 초과 경고」의 무료 예제 워크북입니다. "
              "이름(하늘·바다·구름 등)·금액·날짜는 모두 가상의 예시이며 실제 인물·계정과 무관합니다. "
              "조건부 서식 규칙은 각 시트에 이미 걸려 있습니다. 파란 칸을 바꾸거나 상태를 '완료'·'지연'으로 바꿔 보며 규칙이 바로 반응하는지 확인하세요.")

# =====================================================================
# SHEET 1 : 1_사용방법
# =====================================================================
ws1 = wb.active
ws1.title = "1_사용방법"
ws1.sheet_properties.tabColor = EMERALD_700
for k, v in {"A": 16, "B": 30, "C": 46, "D": 42}.items():
    ws1.column_dimensions[k].width = v

ws1.row_dimensions[1].height = 30
merge(ws1, "A1:D1", "엑셀 조건부 서식 실전 3종 — 예제 워크북",
      size=18, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws1, "A2:D2", "행 전체 색칠 · 중복값 표시 · 예산 초과 경고 · 시트 4개 · 매크로 없음 · 모든 이름과 금액은 가상 예시",
      size=10.5, color=MUTED, fill=EMERALD_50, border=None)
merge(ws1, "A3:D3", DISCLAIMER, size=10, color=AMBER_700, fill=AMBER_50, wrap=True,
      border=Border(left=Side(style="medium", color=AMBER_700), right=THIN, top=THIN, bottom=THIN))
ws1.row_dimensions[3].height = 50

r = 5
section(ws1, f"A{r}:D{r}", "① 시트 안내 — 무엇을 배우고, 무엇을 바꿔 보나")
r += 1
for col, txt in zip("ABCD", ["시트", "무엇을 배우나", "적용 규칙", "바꿔 볼 것"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
sheets_guide = [
    ("2_행전체_색칠",
     "상태(D열)가 '완료'·'진행 중'·'지연'·'보류'이면 A:G 행 전체가 상태별 색으로 칠해집니다",
     "4개 · 범위 A6:G17",
     "D6:D17 드롭다운에서 상태를 '완료' → '지연'으로 바꿔 보기"),
    ("3_중복값",
     "신청코드(B열)가 두 번 이상 나오면 행 전체가 노랗게, 두 번째부터는 코드 칸이 빨갛게 칠해집니다",
     "2개 · 범위 A6:F19, B6:B19",
     "B6의 A-1031을 A-1042로 바꿔 중복 만들기"),
    ("4_예산_초과_경고",
     "지출(C열)이 예산(B열)을 넘으면 빨강, 90% 이상이면 노랑, 사용률(E열)엔 데이터 막대",
     "4개 · 범위 A6:F15, E6:E15, A16:F16",
     "C11(취미·문화) 45,000 → 78,000으로 바꿔 초과 만들기"),
]
for row in sheets_guide:
    r += 1
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{r}", val, wrap=True, bold=(col == "A"),
             color=(EMERALD_800 if col == "A" else INK2), size=9.5)
    ws1.row_dimensions[r].height = 40
r += 2

section(ws1, f"A{r}:D{r}", "② 조건부 서식 규칙 목록 (정답지 — 각 시트의 '규칙 관리'에서 그대로 확인됩니다)")
r += 1
for col, txt in zip("ABCD", ["시트 · 우선순위", "규칙 이름", "수식 (규칙에 넣는 글자)", "적용 범위 · 서식"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
rules_table = [
    ("2_행전체_색칠 · 1", "지연 → 행 전체 빨강", '=$D6="지연"', "A6:G17 · 채우기 #FEE2E2, 글자 #991B1B"),
    ("2_행전체_색칠 · 2", "완료 → 행 전체 초록", '=$D6="완료"', "A6:G17 · 채우기 #D1FAE5, 글자 #065F46"),
    ("2_행전체_색칠 · 3", "진행 중 → 행 전체 파랑", '=$D6="진행 중"', "A6:G17 · 채우기 #DBEAFE, 글자 #1D4ED8"),
    ("2_행전체_색칠 · 4", "보류 → 행 전체 회색", '=$D6="보류"', "A6:G17 · 채우기 #E2E8F0, 글자 #475569"),
    ("3_중복값 · 1", "두 번째 중복부터 → 코드 칸 빨강",
     '=AND($B6<>"",COUNTIF($B$6:$B6,$B6)>1)', "B6:B19 · 채우기 #FEE2E2, 글자 #991B1B 굵게"),
    ("3_중복값 · 2", "중복 코드 → 행 전체 노랑",
     '=AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)', "A6:F19 · 채우기 #FEF3C7, 글자 #92400E"),
    ("4_예산_초과_경고 · 1", "지출 > 예산 → 행 전체 빨강",
     "=AND($B6>0,$C6>$B6)", "A6:F15 · 채우기 #FEE2E2, 글자 #991B1B 굵게"),
    ("4_예산_초과_경고 · 2", "사용률 90% 이상 → 행 전체 노랑",
     '=AND($B6>0,$E6>=0.9,$C6<=$B6)', "A6:F15 · 채우기 #FEF3C7, 글자 #92400E"),
    ("4_예산_초과_경고 · 3", "사용률 데이터 막대 (수식 없음)",
     "데이터 막대 · 최소 0 · 최대 1(100%)", "E6:E15 · 막대 색 #10B981"),
    ("4_예산_초과_경고 · 4", "합계 90% 이상 → 합계 행 노랑",
     "=AND($B$16>0,$E$16>=0.9)", "A16:F16 · 채우기 #FEF3C7, 글자 #92400E"),
]
for i, row in enumerate(rules_table, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), as_text=True,
             color=(EMERALD_800 if col == "A" else INK2), size=9.5)
    ws1.row_dimensions[rr].height = 28
r += len(rules_table) + 2

section(ws1, f"A{r}:D{r}", "③ 내 시트에 직접 규칙 만들기 — 4단계")
r += 1
for col, txt in zip("ABCD", ["단계", "할 일", "어디서 · 무엇을", "확인할 것"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
steps = [
    ("1", "적용 범위 선택",
     "행 전체를 칠할 표 데이터 범위를 고릅니다 (예: A6:G17). 범위의 첫 행이 수식의 첫 행(6행)과 같아야 합니다.",
     "범위를 5행부터 잡으면 한 줄씩 밀려 칠해집니다"),
    ("2", "새 규칙 열기",
     "홈 > 조건부 서식 > 새 규칙 > '수식을 사용하여 서식을 지정할 셀 결정'",
     "규칙 종류를 '수식을 사용하여…'로 고릅니다"),
    ("3", "수식 입력",
     '=$D6="완료" — 열은 $로 고정, 행은 숫자만(상대참조). 맨 앞 등호( = )와 영문 큰따옴표를 꼭 넣습니다.',
     "미리 보기로 칠해지는 범위 확인"),
    ("4", "서식 지정 후 확인",
     "서식 > 채우기에서 색 선택 > 확인. 홈 > 조건부 서식 > 규칙 관리에서 순서·적용 범위를 나중에 고칠 수 있습니다.",
     "규칙 관리의 '적용 대상'이 A6:G17인지"),
]
for i, row in enumerate(steps, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col in "AB"), as_text=True,
             color=(EMERALD_800 if col == "B" else INK2), size=9.5)
    ws1.row_dimensions[rr].height = 36
r += len(steps) + 2

section(ws1, f"A{r}:D{r}", "④ 상대참조·절대참조 한눈에 — $ 위치가 '범위 안에서 바뀌는 대상'을 정합니다")
r += 1
for col, txt in zip("ABCD", ["규칙 수식", "범위 안에서 바뀌는 것", "결과", "쓰는 곳"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
refs = [
    ('=D6="완료"', "행 · 열 모두 이동", "셀마다 자기 자리 기준", "그 셀만 색칠 (예: D열 상태 칸만)"),
    ('=$D6="완료"', "행만 이동, D열 고정", "모든 열이 같은 행의 D열을 봄", "행 전체 색칠 (이 글의 기본형)"),
    ('=D$6="완료"', "열만 이동, 6행 고정", "모든 행이 같은 열의 6행을 봄", "열 전체 색칠 (머리글 기준)"),
    ('=$D$6="완료"', "아무것도 안 바뀜", "모든 셀이 D6 하나만 봄", "특정 셀 하나와 비교 (기준값 셀)"),
]
for i, row in enumerate(refs, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), size=9.5, as_text=True,
             color=(EMERALD_800 if col == "A" else INK2))
    ws1.row_dimensions[rr].height = 24
r += len(refs) + 2

section(ws1, f"A{r}:D{r}", "⑤ Google Sheets에서도 쓰려면")
r += 1
gs_notes = [
    "메뉴: 서식 > 조건부 서식 > 조건부 서식 규칙 추가 > '수식이 포함된 셀'에 =$D6=\"완료\" 입력 > 범위에 A6:G17.",
    "COUNTIF·AND·OR·IF 함수는 그대로 동작합니다. 규칙은 위에서 아래로 평가되고, '이 조건이 충족되면 중지' 체크박스로 우선순위를 정합니다.",
    "데이터 막대는 '막대' 탭에서 만들고, 0~100% 고정은 최소 0 · 최대 1(또는 100%)로 설정합니다.",
    "Excel 파일을 그대로 올려도 규칙 대부분이 유지되지만, 열 너비·색·드롭다운 표시는 다시 확인하세요.",
]
for t in gs_notes:
    merge(ws1, f"A{r}:D{r}", "• " + t, wrap=True, size=9.5)
    ws1.row_dimensions[r].height = 22
    r += 1
r += 1

section(ws1, f"A{r}:D{r}", "⑥ 바꿔 보기 — 이 셀들이 입력 칸입니다")
r += 1
for col, txt in zip("ABCD", ["시트", "입력 칸", "이렇게 바꿔 보기", "기대 결과"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
tests = [
    ("2_행전체_색칠", "D6:D17 (상태) · F6:F17 (우선순위)", "D6을 '완료' → '지연'으로",
     "1번 행 전체가 초록 → 빨강으로 바뀝니다"),
    ("3_중복값", "B6:E17 (청록색 입력 칸)", "B6의 A-1031을 A-1042로",
     "6번 행이 노랗게, B7이 빨갛게 (A-1042의 첫 자리가 7행 → 6행으로 이동)"),
    ("4_예산_초과_경고", "B6:C15 (예산·지출)", "C11(취미·문화) 45,000 → 78,000으로",
     "취미·문화 행이 노랑 → 빨강 (130%), 전체 사용률은 정상 범위 유지"),
]
for i, row in enumerate(tests, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), size=9.5,
             color=(EMERALD_800 if col == "A" else INK2))
    ws1.row_dimensions[rr].height = 34
r += len(tests) + 2

section(ws1, f"A{r}:D{r}", "⑦ 자주 묻는 질문 (FAQ)")
r += 1
faqs = [
    ("Q1. 상태를 '완료'로 바꿨어도 색이 안 바뀌는데요?",
     "A. 규칙 관리에서 적용 범위가 A6:G17인지, 수식의 열 글자가 D인지 확인하세요. 드롭다운 값과 수식 속 글자가 한 글자라도 다르면(예: '진행 중' vs '진행중') 규칙이 켜지지 않습니다."),
    ("Q2. 파란 입력 칸인데 왜 다른 색으로 보이나요?",
     "A. 조건부 서식은 셀에 직접 칠한 배경색·글자색보다 위에 덧씌워집니다. 기준이 되는 입력 칸은 파란색이지만, 규칙이 켜지면 규칙 색이 보입니다."),
    ("Q3. 규칙을 한 번에 지우려면?",
     "A. 홈 > 조건부 서식 > 규칙 지우기 > '선택한 셀의 규칙 지우기' 또는 '전체 시트의 규칙 지우기'. 셀 서식까지 지우는 '서식 지우기'와는 다릅니다."),
    ("Q4. 매크로가 필요한가요?",
     "A. 아니요. 규칙은 모두 조건부 서식과 일반 수식(IF·COUNTIF·SUM·TEXT)으로만 동작합니다. .xlsx 하나, 매크로 없음."),
    ("Q5. Excel 언어가 영어인데 수식이 그대로 되나요?",
     "A. 함수 이름(COUNTIF·AND)과 인수 구분 기호(쉼표)는 영어 그대로 쓰이고, 비교하는 글자만 셀 값과 같은 언어로 맞추면 됩니다(예: 'Done' 상태면 =$D6=\"Done\")."),
]
for q, a in faqs:
    merge(ws1, f"A{r}:D{r}", q, bold=True, color=EMERALD_900, fill=EMERALD_50)
    r += 1
    merge(ws1, f"A{r}:D{r}", a, wrap=True)
    ws1.row_dimensions[r].height = 30
    r += 1
r += 1
merge(ws1, f"A{r}:D{r}", "SheetLab · 엑셀 조건부 서식 실전 3종 무료 예제 v1.0 · 2026-12-28 · 100% 가상 예시 데이터",
      size=9, color=MUTED, h="right", border=None)

ws1.sheet_view.showGridLines = False
ws1.page_setup.orientation = "portrait"
ws1.page_setup.fitToWidth = 1
ws1.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# =====================================================================
# SHEET 2 : 2_행전체_색칠
# =====================================================================
ws2 = wb.create_sheet("2_행전체_색칠")
ws2.sheet_properties.tabColor = EMERALD_500
for k, v in {"A": 6, "B": 28, "C": 9, "D": 11, "E": 12, "F": 9, "G": 26}.items():
    ws2.column_dimensions[k].width = v

ws2.row_dimensions[1].height = 30
merge(ws2, "A1:G1", "① 조건에 맞는 행 전체 색칠 — 작업 목록",
      size=17, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws2, "A2:G2", "상태(D열)를 바꾸면 A:G 행 전체가 상태별 색으로 자동으로 칠해집니다 · 예시 12건은 가상 데이터",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws2.row_dimensions[3].height = 30
merge(ws2, "A3:G3", '핵심 수식  =$D6="완료"   ·   적용 범위 A6:G17   ·   열은 $로 고정, 행은 상대참조라 6행의 규칙이 7·8…행까지 그대로 내려갑니다.',
      size=9.5, color=EMERALD_800, fill=EMERALD_50, wrap=True)

hdr = ["번호", "할 일", "담당", "상태", "마감일", "우선순위", "메모"]
for i, h in enumerate(hdr):
    cell(ws2, f"{chr(65 + i)}5", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws2.row_dimensions[5].height = 24

STATUSES = ["완료", "진행 중", "지연", "보류"]
tasks = [
    ("연말정산 서류 정리", "나", "완료", date(2026, 12, 22), "높음", "간소화 자료 출력"),
    ("12월 카드값 정산", "나", "완료", date(2026, 12, 24), "보통", "카드 3사 합산"),
    ("연금저축 추가 납입", "나", "진행 중", date(2026, 12, 31), "높음", "연 900만원 한도 확인"),
    ("방 전등 교체", "가족", "진행 중", date(2026, 12, 29), "보통", "LED 8W"),
    ("1월 예산표 만들기", "나", "진행 중", date(2026, 12, 30), "높음", "4편 예제 복사"),
    ("정기 건강검진 예약", "나", "지연", date(2026, 12, 19), "높음", "전화 예약"),
    ("부모님 생신 선물 주문", "가족", "지연", date(2026, 12, 23), "높음", "배송 확인"),
    ("중고 거래 글 올리기", "가족", "완료", date(2026, 12, 21), "낮음", "사진 3장"),
    ("구독 서비스 정리", "나", "완료", date(2026, 12, 20), "보통", "안 쓰는 것 해지"),
    ("겨울 외투 수선", "가족", "보류", date(2027, 1, 5), "낮음", "세탁소 문의"),
    ("자전거 점검", "나", "보류", date(2027, 1, 10), "낮음", "체인·브레이크"),
    ("연말 모임 정산", "가족", "완료", date(2026, 12, 26), "보통", "4명 정산"),
]
for i, (title, who, status, due, prio, memo) in enumerate(tasks):
    rr = 6 + i
    ws2.row_dimensions[rr].height = 24
    cell(ws2, f"A{rr}", i + 1, h="center", color=MUTED)
    cell(ws2, f"B{rr}", title, bold=True)
    cell(ws2, f"C{rr}", who, h="center")
    cell(ws2, f"D{rr}", status, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws2, f"E{rr}", due, h="center", fmt=DATE_FMT)
    cell(ws2, f"F{rr}", prio, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws2, f"G{rr}", memo, color=MUTED)

dv_status = DataValidation(type="list", formula1='"완료,진행 중,지연,보류"', allow_blank=True,
                           showErrorMessage=True, errorTitle="목록에서 고르세요",
                           error="완료 · 진행 중 · 지연 · 보류 중 하나만 입력할 수 있습니다.")
ws2.add_data_validation(dv_status)
dv_status.add("D6:D17")
dv_prio = DataValidation(type="list", formula1='"높음,보통,낮음"', allow_blank=True,
                         showErrorMessage=True, errorTitle="목록에서 고르세요",
                         error="높음 · 보통 · 낮음 중 하나만 입력할 수 있습니다.")
ws2.add_data_validation(dv_prio)
dv_prio.add("F6:F17")

# --- conditional formatting: whole-row colour by status (range A6:G17)
CF2 = "A6:G17"
ws2.conditional_formatting.add(CF2, cf_rule('$D6="지연"', CF_RED_FILL, CF_RED_FONT))
ws2.conditional_formatting.add(CF2, cf_rule('$D6="완료"', CF_GREEN_FILL, CF_GREEN_FONT))
ws2.conditional_formatting.add(CF2, cf_rule('$D6="진행 중"', CF_BLUE_FILL, CF_BLUE_FONT))
ws2.conditional_formatting.add(CF2, cf_rule('$D6="보류"', CF_GRAY_FILL, CF_GRAY_FONT))

ws2.row_dimensions[19].height = 24
merge(ws2, "A19:G19", '파란 칸 D6:D17 · F6:F17 = 드롭다운으로 고르는 입력 칸. 규칙이 켜지면 조건부 서식 색이 파란 배경 위에 덧씌워집니다.',
      size=9, color=MUTED, border=None)

ws2.freeze_panes = "A6"
ws2.auto_filter.ref = "A5:G17"
ws2.sheet_view.showGridLines = False
ws2.page_setup.orientation = "landscape"
ws2.page_setup.fitToWidth = 1
ws2.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# =====================================================================
# SHEET 3 : 3_중복값
# =====================================================================
ws3 = wb.create_sheet("3_중복값")
ws3.sheet_properties.tabColor = EMERALD_500
for k, v in {"A": 6, "B": 13, "C": 11, "D": 12, "E": 12, "F": 26}.items():
    ws3.column_dimensions[k].width = v

ws3.row_dimensions[1].height = 30
merge(ws3, "A1:F1", "② 중복값 자동 표시 — 신청코드 대장 (가상)",
      size=17, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws3, "A2:F2", "신청코드(B열)가 두 번 이상 나오면 행 전체가 노랗게, 두 번째부터는 코드 칸이 빨갛게 칠해집니다 · 빈 행은 칠해지지 않습니다",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws3.row_dimensions[3].height = 30
merge(ws3, "A3:F3", '핵심 수식  =AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)  → 행 전체   ·   =AND($B6<>"",COUNTIF($B$6:$B6,$B6)>1)  → 두 번째부터 코드 칸',
      size=9.5, color=EMERALD_800, fill=EMERALD_50, wrap=True)

for i, h in enumerate(["번호", "신청코드", "신청자", "신청일", "금액", "비고"]):
    cell(ws3, f"{chr(65 + i)}5", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws3.row_dimensions[5].height = 24

apps = [
    ("A-1031", "하늘", date(2026, 12, 1), 25000, "정상"),
    ("A-1042", "바다", date(2026, 12, 2), 30000, "재입금 확인"),
    ("A-1036", "구름", date(2026, 12, 3), 18000, "정상"),
    ("A-1055", "나무", date(2026, 12, 4), 22000, "정상"),
    ("A-1049", "강", date(2026, 12, 5), 25000, "정상"),
    ("A-1042", "별", date(2026, 12, 6), 30000, "같은 코드 다른 이름"),
    ("A-1058", "들", date(2026, 12, 7), 20000, "정상"),
    ("A-1063", "봄", date(2026, 12, 8), 28000, "정상"),
    ("A-1055", "나무", date(2026, 12, 9), 22000, "중복 입력?"),
    ("A-1070", "여름", date(2026, 12, 10), 25000, "정상"),
    ("A-1074", "겨울", date(2026, 12, 11), 25000, "정상"),
    ("A-1042", "바다", date(2026, 12, 12), 30000, "다시 입력됨"),
]
for i, (code, who, day, amount, memo) in enumerate(apps):
    rr = 6 + i
    ws3.row_dimensions[rr].height = 24
    cell(ws3, f"A{rr}", i + 1, h="center", color=MUTED)
    cell(ws3, f"B{rr}", code, h="center", bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws3, f"C{rr}", who, h="center", fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws3, f"D{rr}", day, h="center", fmt=DATE_FMT, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws3, f"E{rr}", amount, h="right", fmt=WON, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws3, f"F{rr}", memo, color=MUTED, fill=INPUT_FILL, border=BORDER_INPUT)

# rows 18-19 stay completely empty on purpose (blank-safety demonstration)
for rr in (18, 19):
    ws3.row_dimensions[rr].height = 24
    for col in "ABCDEF":
        cell(ws3, f"{col}{rr}", None, fill=None, border=Border(left=THIN_SOFT, right=THIN_SOFT, top=THIN_SOFT, bottom=THIN_SOFT))

# --- conditional formatting (priority 1 = repeat code cell, priority 2 = duplicate row)
ws3.conditional_formatting.add("B6:B19", cf_rule('AND($B6<>"",COUNTIF($B$6:$B6,$B6)>1)', CF_RED_FILL, CF_RED_FONT, bold=True))
ws3.conditional_formatting.add("A6:F19", cf_rule('AND($B6<>"",COUNTIF($B$6:$B$19,$B6)>1)', CF_AMBER_FILL, CF_AMBER_FONT))

ws3.row_dimensions[21].height = 24
merge(ws3, "A21:F21", '파란 칸 B6:E19 = 입력 칸  ·  빈 두 행(18~19행)은 비어 있어서 규칙이 아무것도 칠하지 않습니다(빈 값 보호 $B6<>"").',
      size=9, color=MUTED, border=None)

ws3.freeze_panes = "A6"
ws3.auto_filter.ref = "A5:F17"
ws3.sheet_view.showGridLines = False
ws3.page_setup.orientation = "landscape"
ws3.page_setup.fitToWidth = 1
ws3.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# =====================================================================
# SHEET 4 : 4_예산_초과_경고
# =====================================================================
ws4 = wb.create_sheet("4_예산_초과_경고")
ws4.sheet_properties.tabColor = EMERALD_500
for k, v in {"A": 13, "B": 12, "C": 12, "D": 12, "E": 10, "F": 8, "G": 28}.items():
    ws4.column_dimensions[k].width = v

ws4.row_dimensions[1].height = 30
merge(ws4, "A1:G1", "③ 예산 초과 자동 경고 — 12월 생활비 예산 (가상)",
      size=17, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws4, "A2:G2", "지출(C열)이 예산(B열)을 넘으면 빨강, 90% 이상이면 노랑, 사용률(E열)엔 데이터 막대 · 예시 금액은 가상",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws4.row_dimensions[3].height = 36
merge(ws4, "A3:G3", '핵심 수식  =AND($B6>0,$C6>$B6)  (초과 → 빨강)   ·   =AND($B6>0,$E6>=0.9,$C6<=$B6)  (90% 이상 → 노랑)   ·   F열 상태  =IF(B6=0,"",IF(C6>B6,"초과",IF(E6>=0.9,"주의","정상")))',
      size=9.5, color=EMERALD_800, fill=EMERALD_50, wrap=True)

for i, h in enumerate(["항목", "예산", "지출", "남은 예산", "사용률", "상태", "메모"]):
    cell(ws4, f"{chr(65 + i)}5", h, bold=True, color=WHITE, fill=TEAL, h="center")
ws4.row_dimensions[5].height = 24

budget_rows = [
    ("식비", 350000, 372000, "외식 2회 포함"),
    ("교통·통신", 180000, 168000, "지하철 정기권"),
    ("주거·관리비", 250000, 250000, "정확히 100% — '초과' 아님"),
    ("카페·간식", 80000, 86500, "커피값 줄이기"),
    ("쇼핑", 100000, 92000, "생필품만"),
    ("취미·문화", 60000, 45000, "영화 1회"),
    ("건강·운동", 120000, 120000, "헬스장 월회비"),
    ("경조사·선물", 50000, 20000, "경조사 없음"),
    ("구독료", 40000, 38500, "음악·클라우드"),
    ("기타", 50000, 10000, "예비비"),
]
for i, (name, budget, spent, memo) in enumerate(budget_rows):
    rr = 6 + i
    ws4.row_dimensions[rr].height = 24
    cell(ws4, f"A{rr}", name, bold=True)
    cell(ws4, f"B{rr}", budget, h="right", fmt=WON, bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws4, f"C{rr}", spent, h="right", fmt=WON, bold=True, fill=INPUT_FILL, border=BORDER_INPUT, color=INPUT_FONT)
    cell(ws4, f"D{rr}", f"=B{rr}-C{rr}", h="right", fmt=WON, fill=CALC_FILL)
    cell(ws4, f"E{rr}", f"=IF(B{rr}>0,C{rr}/B{rr},0)", h="right", fmt=PCT, fill=CALC_FILL)
    cell(ws4, f"F{rr}", f'=IF(B{rr}=0,"",IF(C{rr}>B{rr},"초과",IF(E{rr}>=0.9,"주의","정상")))', h="center", fill=CALC_FILL, bold=True)
    cell(ws4, f"G{rr}", memo, color=MUTED)

# totals row 16
ws4.row_dimensions[16].height = 26
cell(ws4, "A16", "합계", bold=True, fill=EMERALD_50, color=EMERALD_900)
cell(ws4, "B16", "=SUM(B6:B15)", h="right", fmt=WON, bold=True, fill=EMERALD_50, color=EMERALD_900)
cell(ws4, "C16", "=SUM(C6:C15)", h="right", fmt=WON, bold=True, fill=EMERALD_50, color=EMERALD_900)
cell(ws4, "D16", "=B16-C16", h="right", fmt=WON, bold=True, fill=EMERALD_50, color=EMERALD_900)
cell(ws4, "E16", "=IF(B16>0,C16/B16,0)", h="right", fmt=PCT, bold=True, fill=EMERALD_50, color=EMERALD_900)
cell(ws4, "F16", '=IF(B16=0,"",IF(C16>B16,"초과",IF(E16>=0.9,"주의","정상")))', h="center", bold=True, fill=EMERALD_50, color=EMERALD_900)
cell(ws4, "G16", "10개 항목 합계", bold=True, fill=EMERALD_50, color=EMERALD_900)

# result lines
ws4.row_dimensions[18].height = 34
cell(ws4, "A18", "결과 한 줄", bold=True, color=WHITE, fill=EMERALD_700)
merge(ws4, "B18:G18",
      '=IF(C16>B16,"예산 초과 "&TEXT(C16-B16,"#,##0")&"원 — 지출을 줄이세요","예산 내 — "&TEXT(B16-C16,"#,##0")&"원 남음 ("&TEXT(IF(B16=0,0,1-E16),"0.0%")&" 여유)")',
      size=12, bold=True, color=EMERALD_900, fill=EMERALD_100)
ws4.row_dimensions[19].height = 26
cell(ws4, "A19", "항목 요약", bold=True, color=EMERALD_800, fill=EMERALD_50)
merge(ws4, "B19:G19",
      '=COUNTIF(F6:F15,"초과")&"개 항목 초과 · "&COUNTIF(F6:F15,"주의")&"개 항목 주의 · "&COUNTIF(F6:F15,"정상")&"개 항목 정상"',
      size=10.5, bold=True, color=EMERALD_900)

# --- conditional formatting
CF4 = "A6:F15"
ws4.conditional_formatting.add(CF4, cf_rule("AND($B6>0,$C6>$B6)", CF_RED_FILL, CF_RED_FONT, bold=True))
ws4.conditional_formatting.add(CF4, cf_rule("AND($B6>0,$E6>=0.9,$C6<=$B6)", CF_AMBER_FILL, CF_AMBER_FONT))
ws4.conditional_formatting.add("E6:E15", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1.0,
                                                      color=CF_BAR_COLOR, showValue=True))
ws4.conditional_formatting.add("A16:F16", cf_rule("AND($B$16>0,$E$16>=0.9)", CF_AMBER_FILL, CF_AMBER_FONT))

ws4.row_dimensions[21].height = 24
merge(ws4, "A21:G21", "파란 칸 B6:C15 = 예산·지출 입력 칸  ·  회색 칸 D:F = 수식  ·  16행 합계와 18~19행 요약은 자동 계산됩니다.",
      size=9, color=MUTED, border=None)

ws4.freeze_panes = "A6"
ws4.auto_filter.ref = "A5:G15"
ws4.sheet_view.showGridLines = False
ws4.page_setup.orientation = "landscape"
ws4.page_setup.fitToWidth = 1
ws4.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# ---------------------------------------------------------------------
OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print("wrote", OUT, OUT.stat().st_size, "bytes")

# quick inventory
wb2 = __import__("openpyxl").load_workbook(OUT)
for ws in wb2.worksheets:
    n = sum(len(cf.rules) for cf in ws.conditional_formatting)
    print(f"  {ws.title}: dims={ws.dimensions} cf_rules={n} dvs={len(ws.data_validations.dataValidation)}")

# -*- coding: utf-8 -*-
"""Build yearend-tax-2026-calculator-lite.xlsx (2026 귀속 연말정산 환급 계산기 · 무료 간이판)."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "downloads" / "yearend-tax-2026-calculator-lite.xlsx"

# ---------- palette (SheetLab emerald) ----------
EMERALD_900 = "064E3B"
EMERALD_800 = "065F46"
EMERALD_700 = "047857"
EMERALD_500 = "10B981"
EMERALD_100 = "D1FAE5"
EMERALD_50 = "ECFDF5"
AMBER_700 = "B45309"
AMBER_100 = "FEF3C7"
AMBER_50 = "FFFBEB"
INK = "0F172A"
INK2 = "1E293B"
MUTED = "475569"
LINE = "CBD5E1"
LINE_SOFT = "E2E8F0"
SOFT = "F8FAFC"
INPUT_FILL = "E0F2FE"   # light blue
INPUT_LINE = "3B82F6"
INPUT_FONT = "1D4ED8"
CALC_FILL = "F1F5F9"
WHITE = "FFFFFF"
TEAL = "0F766E"

THIN = Side(style="thin", color=LINE)
THIN_SOFT = Side(style="thin", color=LINE_SOFT)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_SOFT = Border(left=THIN_SOFT, right=THIN_SOFT, top=THIN_SOFT, bottom=THIN_SOFT)
BORDER_INPUT = Border(left=Side(style="thin", color=INPUT_LINE), right=Side(style="thin", color=INPUT_LINE),
                      top=Side(style="thin", color=INPUT_LINE), bottom=Side(style="thin", color=INPUT_LINE))

FONT_NAME = "맑은 고딕"
WON = '#,##0"원"'
PCT = '0.0%'

wb = Workbook()
wb.calculation.fullCalcOnLoad = True


def cell(ws, ref, value=None, *, size=10, bold=False, color=INK2, fill=None, border=BORDER,
         fmt=None, h="left", v="center", wrap=False, italic=False):
    c = ws[ref]
    if value is not None:
        c.value = value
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
    if border or fill:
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


DISCLAIMER = ("⚠ 참고용 예상치입니다. 2026년 귀속 연말정산 기준(국세청 홈택스 간소화 자료·세무 안내 기준, 2026년 12월 확인)을 바탕으로 한 참고용 예상치이며, "
              "실제 신고는 국세청 홈택스 간소화 자료·회사(세무) 안내 기준에 따라 결정됩니다. 세법은 예고 없이 바뀔 수 있으며 이 파일은 세무 자문이 아닙니다. "
              "최종 결과는 국세청 홈택스 「편리한 연말정산」에서 확인하세요.")

# =====================================================================
# SHEET 1 : 1_사용방법
# =====================================================================
ws1 = wb.active
ws1.title = "1_사용방법"
ws1.sheet_properties.tabColor = EMERALD_700
for k, v in {"A": 14, "B": 34, "C": 44, "D": 34}.items():
    ws1.column_dimensions[k].width = v

ws1.row_dimensions[1].height = 30
merge(ws1, "A1:D1", "2026년 귀속 연말정산 환급 계산기 — 무료 간이판",
      size=18, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws1, "A2:D2", "2027년 1~2월 연말정산용 · 시트 2개 · 매크로 없는 .xlsx · 포함된 숫자는 모두 가상의 직장인 예시입니다",
      size=10.5, color=MUTED, fill=EMERALD_50, border=None)
merge(ws1, "A3:D3", DISCLAIMER, size=10, color=AMBER_700, fill=AMBER_50, wrap=True,
      border=Border(left=Side(style="medium", color=AMBER_700), right=THIN, top=THIN, bottom=THIN))
ws1.row_dimensions[3].height = 52

r = 5
section(ws1, f"A{r}:D{r}", "① 3단계 사용법 (5분이면 끝)")
r += 1
for col, txt in zip("ABCD", ["단계", "할 일", "파란 칸에 입력할 것 / 확인할 것", "메모"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
steps = [
    ("1", "파란 칸에 내 숫자를 입력합니다",
     "총급여, 기납부 소득세, 기본공제 인원, 국민연금·건강보험, 카드 사용액, 연금저축·IRP, 월세, 보장성 보험료, 의료비, 교육비, 기부금",
     "회색·연두색 칸은 수식이므로 그대로 두세요."),
    ("2", "STEP 2·3의 자동 계산을 확인합니다",
     "근로소득공제 → 인적공제 → 신용카드 등 소득공제 → 과세표준 → 산출세액 → 근로소득세액공제 → 세액공제 → 결정세액",
     "각 줄 오른쪽에 계산 방법이 적혀 있습니다."),
    ("3", "STEP 4에서 결과를 확인합니다",
     "예상 환급(양수) 또는 예상 추가 납부(음수), 실효세율",
     "결과 한 줄에 금액이 문장으로 표시됩니다."),
]
for i, (a, b, c_, d) in enumerate(steps, start=1):
    rr = r + i
    cell(ws1, f"A{rr}", a, bold=True, h="center", fill=EMERALD_50, size=12)
    cell(ws1, f"B{rr}", b, bold=True, color=EMERALD_800, wrap=True)
    cell(ws1, f"C{rr}", c_, wrap=True)
    cell(ws1, f"D{rr}", d, wrap=True, color=MUTED)
    ws1.row_dimensions[rr].height = 42 if i == 1 else 32
r += len(steps) + 2

section(ws1, f"A{r}:D{r}", "② 무료 간이판에 들어 있는 것 / 유료 풀버전에서 더 하는 것")
r += 1
for col, txt in zip("ABCD", ["구분", "항목", "내용", "비고"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
scope = [
    ("포함", "기본 소득공제", "근로소득공제 · 인적공제(본인 포함 인원 × 150만원) · 연금보험료공제 · 특별소득공제(건강·고용보험) · 주택청약 · 신용카드 등 소득공제", "무료 간이판"),
    ("포함", "기본 세액공제", "근로소득세액공제 · 자녀세액공제 · 혼인세액공제 · 연금계좌 · 월세 · 보장성보험료 · 의료비(본인 등) · 교육비(본인·자녀) · 기부금 · 고향사랑기부금 · 표준세액공제", "무료 간이판"),
    ("포함", "예상 환급 / 추가 납부", "결정세액 + 지방소득세(10%) − 기납부세액(소득세 + 지방소득세 추정)", "무료 간이판"),
    ("없음", "맞벌이 공제 몰아주기 3시나리오", "부부 중 누가 자녀·월세·카드 공제를 받을지 3가지로 나눠 비교", "유료 풀버전 (크몽 '시트랩웍스')"),
    ("없음", "12/31 전 연금저축·IRP 추가 납입 시뮬레이션", "+50 / +100 / +200만원을 더 넣었을 때 늘어나는 세액공제·환급액 비교", "유료 풀버전"),
    ("없음", "27항목 셀프 체크리스트 · 증빙서류 24종 · A4 체크리스트 PDF 4쪽", "빠뜨린 공제·서류가 없는지 확인", "유료 풀버전"),
    ("없음", "추가 인적공제 · 의료비 · 교육비 세부 항목", "경로우대·장애인·한부모, 의료비 일반 부양가족·난임, 대학생 자녀 교육비", "유료 풀버전"),
]
for i, row in enumerate(scope, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col in "AB"),
             color=(EMERALD_800 if col == "A" and val == "포함" else (AMBER_700 if col == "A" else INK2)))
    ws1.row_dimensions[rr].height = 36
r += len(scope) + 2

section(ws1, f"A{r}:D{r}", "③ 이 무료 간이판이 반영하지 않는 항목 (정확도를 위해 꼭 읽어 주세요)")
r += 1
limits = [
    "주택자금 공제(주택임차차입금 원리금 상환액, 장기주택저당차입금 이자상환액) — 금융사 증명서로 별도 확인하세요.",
    "경로우대(70세 이상 1인 100만원)·장애인(1인 200만원)·한부모(100만원) 추가공제, 부녀자 공제(50만원).",
    "의료비 일반 부양가족(연 700만원 한도)·난임시술비(30%)·미숙아(20%), 안경·콘택트렌즈(1인 50만원 한도), 산후조리원(출산 1회 200만원 한도).",
    "대학생 자녀 교육비(1명당 900만원 한도). 취학 전·초·중·고 자녀 교육비는 '교육비 — 취학 전·초·중·고 자녀' 칸에 합산해 입력하세요.",
    "출산·입양 세액공제(첫째 30만·둘째 50만·셋째 이상 70만원), 중소기업 취업자 감면, 기부금 공제한도(근로소득금액의 30%/종교 10%), 근로소득 외 사업·금융·양도소득.",
]
for t in limits:
    merge(ws1, f"A{r}:D{r}", "• " + t, wrap=True, size=10)
    ws1.row_dimensions[r].height = 24
    r += 1
r += 1

section(ws1, f"A{r}:D{r}", "④ 2026년 귀속 핵심 수치 (이 시트에 반영)")
r += 1
for col, txt in zip("ABCD", ["항목", "기준·한도", "세율·공제액", "구분"]):
    cell(ws1, f"{col}{r}", txt, bold=True, color=WHITE, fill=TEAL, h="center")
keyfacts = [
    ("연금저축·IRP", "연금저축 600만원 + 퇴직연금(IRP·DC) 합산 900만원 한도", "총급여 5,500만원 이하 15% / 초과 12%", "세액공제"),
    ("월세액", "무주택 세대주 · 총급여 8,000만원 이하 · 연 1,000만원 한도", "총급여 5,500만원 이하 17% / 초과 15%", "세액공제"),
    ("신용카드 등", "기본한도 300만(총급여 7천만원 이하)/250만원(초과) + 자녀 1명 50만·2명 이상 100만원 상향 · 추가한도 300만/200만원", "신용카드 15% · 체크·현금 30% · 전통시장·대중교통 40% · 문화체육 30%", "소득공제"),
    ("자녀세액공제", "2026년 귀속 기준 만 9세 이상 20세 이하 기본공제 자녀", "1명 25만 · 2명 55만 · 3명 이상 55만 + 1명당 40만원", "세액공제"),
    ("혼인세액공제", "2024~2026년 혼인신고, 생애 1회", "50만원 (혼인신고한 해에 공제)", "세액공제"),
    ("보장성 보험료", "연 100만원 한도", "12%", "세액공제"),
    ("의료비", "총급여 3% 초과분 (본인·6세 이하·65세 이상·장애인은 한도 없음)", "15%", "세액공제"),
    ("교육비", "본인 전액 · 취학 전·초·중·고 자녀 1명당 300만원 한도", "15%", "세액공제"),
    ("기부금", "1천만원 이하 15% / 초과분 30%", "15% / 30%", "세액공제"),
    ("고향사랑기부금", "10만원까지 100/110 · 10~20만원 40% · 20만원 초과 15% (연 2,000만원 한도)", "10만원까지 전액 공제 효과", "세액공제"),
    ("주택청약종합저축", "무주택 세대주 · 총급여 7천만원 이하 · 연 300만원 납입액 한도", "납입액의 40%", "소득공제"),
    ("표준세액공제", "보장성보험료·의료비·교육비·기부금·월세 세액공제 합계가 13만원 미만이면 그 차액", "13만원", "세액공제"),
]
for i, row in enumerate(keyfacts, start=1):
    rr = r + i
    for col, val in zip("ABCD", row):
        cell(ws1, f"{col}{rr}", val, wrap=True, bold=(col == "A"), size=9.5)
    ws1.row_dimensions[rr].height = 30
r += len(keyfacts) + 1
merge(ws1, f"A{r}:D{r}",
      "※ 2026년 12월 22일 공포된 세법 개정(월세 한도 1,400만원, 부양가족 소득요건 300만원, 대중교통 40% 소득공제 폐지 등)은 2027년 귀속(2028년 초 정산)부터 적용됩니다. 이 파일은 2026년 귀속 기준입니다.",
      size=9.5, color=AMBER_700, fill=AMBER_50, wrap=True)
ws1.row_dimensions[r].height = 30
r += 2

section(ws1, f"A{r}:D{r}", "⑤ 자주 묻는 질문 (FAQ)")
r += 1
faqs = [
    ("Q1. 엑셀이 없어도 쓸 수 있나요?",
     "A. 구글 스프레드시트에 업로드해도 계산 수식은 대부분 유지됩니다. 다만 드롭다운·서식 일부가 바뀔 수 있어 Microsoft Excel(또는 무료 LibreOffice Calc)에서 여는 것을 권장합니다."),
    ("Q2. 매크로가 필요한가요?",
     "A. 아니요. .xlsx 파일 하나로, 모든 계산은 SUM·IF·MIN·MAX 수식만으로 동작합니다. 매크로 없음."),
    ("Q3. 들어 있는 예시 숫자를 지워야 하나요?",
     "A. 파란 칸만 본인 숫자로 바꾸면 됩니다. 회색·연두색 칸은 수식이므로 그대로 두세요. 예시는 모두 가상의 직장인(총급여 5,000만원, 1인 가구) 데이터입니다."),
    ("Q4. 결과 금액이 실제 환급액과 다른데요?",
     "A. 이 시트는 참고용 예상치입니다. 실제 결정세액은 회사가 국세청 간소화 자료로 계산하며, 국세청 홈택스 「편리한 연말정산」에서 최종 확인하세요."),
    ("Q5. 맞벌이 배우자 공제나 연금 추가 납입 비교도 되나요?",
     "A. 이 무료 간이판은 단일 근로자의 기본 소득·세액공제까지 계산합니다. 맞벌이 공제 몰아주기 3시나리오 비교와 12/31 전 연금저축·IRP 추가 납입(+50/+100/+200만원) 시뮬레이션, A4 체크리스트 PDF는 시트랩웍스 유료 풀버전에 들어 있습니다. 크몽에서 '시트랩웍스'를 검색해 주세요."),
    ("Q6. 2027년에 바뀌는 세법이 들어 있나요?",
     "A. 아닙니다. 2026년 귀속(2027년 1~2월 정산) 기준입니다. 2026년 12월 22일 공포된 개정은 2027년 귀속(2028년 초 정산)부터 적용됩니다."),
]
for q, a in faqs:
    merge(ws1, f"A{r}:D{r}", q, bold=True, color=EMERALD_900, fill=EMERALD_50)
    r += 1
    merge(ws1, f"A{r}:D{r}", a, wrap=True)
    ws1.row_dimensions[r].height = 30
    r += 1
r += 1
merge(ws1, f"A{r}:D{r}", "SheetLab · 2026년 귀속 기준 (2026-12-28 확인) · 무료 간이판 v1.0 · 100% 가상 예시 데이터",
      size=9, color=MUTED, h="right", border=None)

ws1.sheet_view.showGridLines = False
ws1.page_setup.orientation = "portrait"
ws1.page_setup.fitToWidth = 1
ws1.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# =====================================================================
# SHEET 2 : 2_환급_간이계산기
# =====================================================================
ws = wb.create_sheet("2_환급_간이계산기")
ws.sheet_properties.tabColor = EMERALD_500
for k, v in {"A": 38, "B": 17, "C": 11, "D": 18, "E": 18, "F": 18, "G": 18}.items():
    ws.column_dimensions[k].width = v

ws.row_dimensions[1].height = 30
merge(ws, "A1:G1", "2026년 귀속 연말정산 환급 계산기 — 무료 간이판",
      size=18, bold=True, color=EMERALD_900, fill=EMERALD_50, border=None)
merge(ws, "A2:G2", "파란 칸만 내 숫자로 바꾸면 예상 환급액이 자동 계산됩니다 · 예시는 가상의 직장인(총급여 5,000만원, 1인 가구)",
      size=10, color=MUTED, fill=EMERALD_50, border=None)
ws.row_dimensions[3].height = 44
merge(ws, "A3:G3", DISCLAIMER, size=9.5, color=AMBER_700, fill=AMBER_50, wrap=True,
      border=Border(left=Side(style="medium", color=AMBER_700), right=THIN, top=THIN, bottom=THIN))

# ---- STEP 1 ----
R = 5
section(ws, f"A{R}:G{R}", "STEP 1. 내 숫자 입력 — 파란 칸만 바꾸세요 (예시: 가상의 직장인)")
R += 1
cell(ws, f"A{R}", "항목", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, f"B{R}", "입력값", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, f"C{R}", "단위", bold=True, color=WHITE, fill=TEAL, h="center")
merge(ws, f"D{R}:G{R}", "입력 안내", size=10, bold=True, color=WHITE, fill=TEAL, h="center")

inputs = [
    (7, "총급여 (비과세 제외)", 50000000, "원", WON, "근로소득 원천징수영수증의 '총급여' — 연봉에서 비과세 수당(식대 등)을 뺀 금액", "num"),
    (8, "기납부 소득세 합계 (1~12월)", 1700000, "원", WON, "급여명세서의 소득세 합계(지방소득세는 자동 추정)", "num"),
    (9, "기본공제 대상 인원 (본인 포함)", 1, "명", "0", "본인 + 배우자 + 부양가족 (1명당 150만원)", "num"),
    (10, "국민연금 본인 부담 (연간)", 2250000, "원", WON, "연금보험료공제 — 본인 납부액 전액", "num"),
    (11, "건강·장기요양·고용보험 본인 부담 (연간)", 2400000, "원", WON, "특별소득공제 — 근로자 본인 부담 전액", "num"),
    (12, "신용카드 사용액 (일반)", 10000000, "원", WON, "대중교통·전통시장·문화체육 사용액을 뺀 나머지 — 공제율 15%", "num"),
    (13, "체크카드·현금영수증 사용액 (일반)", 5000000, "원", WON, "대중교통·전통시장을 뺀 나머지 — 공제율 30%", "num"),
    (14, "전통시장 사용액", 600000, "원", WON, "공제율 40% (추가공제)", "num"),
    (15, "대중교통 사용액", 1200000, "원", WON, "버스·지하철·철도 등 — 공제율 40% (추가공제)", "num"),
    (16, "문화체육 사용액", 300000, "원", WON, "도서·공연·영화·박물관·미술관·수영장·체력단련장 — 7천만원 이하 30%", "num"),
    (17, "부양자녀 수 (카드 한도 상향용)", 0, "명", "0", "0 / 1 / 2 로 입력(2명 이상은 2) — 기본한도 +50만(1명)·+100만원(2명 이상)", "num"),
    (18, "연금저축계좌 납입액", 3000000, "원", WON, "연 600만원 한도", "num"),
    (19, "IRP·DC 등 퇴직연금 추가 납입액", 0, "원", WON, "연금저축과 합산 연 900만원 한도", "num"),
    (20, "월세 세액공제 요건 충족", "예", "예/아니오", None, "무주택 세대주 · 총급여 8천만원 이하 · 85㎡ 이하 또는 기준시가 4억원 이하 · 임대차계약 주소 = 주민등록 주소", "list"),
    (21, "연간 월세액", 6000000, "원", WON, "연 1,000만원 한도 · 17%(총급여 5,500만원 이하) / 15%", "num"),
    (22, "보장성 보험료 납입액", 600000, "원", WON, "연 100만원 한도, 12%", "num"),
    (23, "의료비 — 본인·6세 이하·65세 이상·장애인", 300000, "원", WON, "총급여 3% 초과분의 15% · 한도 없음 (실비보험금 보전액 제외)", "num"),
    (24, "교육비 — 본인", 0, "원", WON, "대학·대학원·직업능력개발훈련, 한도 없음, 15%", "num"),
    (25, "교육비 — 취학 전·초·중·고 자녀", 0, "원", WON, "1명당 연 300만원 한도, 15%", "num"),
    (26, "취학 전·초·중·고 자녀 수 (교육비)", 0, "명", "0", "1명당 300만원 한도 적용", "num"),
    (27, "자녀세액공제 대상 자녀 수", 0, "명", "0", "2026년 귀속 기준 만 9세 이상 20세 이하 기본공제 자녀", "num"),
    (28, "혼인세액공제 해당 여부", "아니오", "예/아니오", None, "2024~2026년 혼인신고, 생애 1회 50만원 (혼인신고한 해에 공제)", "list"),
    (29, "일반기부금 (종교단체 포함)", 0, "원", WON, "1천만원 이하 15%, 초과분 30%", "num"),
    (30, "고향사랑기부금", 100000, "원", WON, "10만원까지 100/110, 10~20만원 40%, 20만원 초과 15% (연 2,000만원 한도)", "num"),
    (31, "주택청약종합저축 연간 납입액", 2400000, "원", WON, "납입액의 40%, 연 300만원 한도 (무주택 세대주·총급여 7천만원 이하)", "num"),
    (32, "주택청약 공제 요건 충족", "예", "예/아니오", None, "무주택 세대주(또는 배우자)이며 총급여 7천만원 이하인가요?", "list"),
]
for (rr, label, val, unit, fmt, help_txt, kind) in inputs:
    cell(ws, f"A{rr}", label, bold=True, wrap=True)
    cell(ws, f"B{rr}", val, h="right" if kind == "num" else "center", bold=True,
         fill=INPUT_FILL, border=BORDER_INPUT, fmt=fmt, color=INPUT_FONT)
    cell(ws, f"C{rr}", unit, h="center", color=MUTED)
    merge(ws, f"D{rr}:G{rr}", help_txt, size=9.5, color=MUTED, wrap=True)

for rng in ["B20", "B28", "B32"]:
    dv = DataValidation(type="list", formula1='"예,아니오"', allow_blank=False,
                        showErrorMessage=True, errorTitle="목록에서 고르세요",
                        error="예 또는 아니오 중 하나만 입력할 수 있습니다.")
    ws.add_data_validation(dv)
    dv.add(rng)

# ---- STEP 2 ----
section(ws, "A34:G34", "STEP 2. 소득공제 자동 계산")
cell(ws, "A35", "항목", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, "B35", "금액", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, "C35", "구분", bold=True, color=WHITE, fill=TEAL, h="center")
merge(ws, "D35:G35", "계산 방법", size=10, bold=True, color=WHITE, fill=TEAL, h="center")

step2 = [
    (36, "근로소득공제",
     '=MIN(B7,20000000,IF(B7<=5000000,B7*0.7,IF(B7<=15000000,3500000+(B7-5000000)*0.4,IF(B7<=45000000,7500000+(B7-15000000)*0.15,IF(B7<=100000000,12000000+(B7-45000000)*0.05,14750000+(B7-100000000)*0.02)))))',
     "소득공제", "총급여 구간별 자동 (소득세법 §47, 한도 2,000만원)"),
    (37, "인적공제", "=B9*1500000", "소득공제", "기본공제 대상 인원 × 150만원"),
    (38, "연금보험료공제", "=B10", "소득공제", "국민연금 본인 부담 전액"),
    (39, "특별소득공제 (건강·고용보험)", "=B11", "소득공제", "근로자 본인 부담 전액"),
    (40, "주택청약 소득공제", '=IF(AND(B32="예",B7<=70000000),MIN(B31,3000000)*0.4,0)',
     "소득공제", "납입액의 40%, 연 300만원 한도 (총급여 7천만원 이하·무주택 세대주)"),
]
for (rr, label, f, unit, desc) in step2:
    cell(ws, f"A{rr}", label, bold=True, wrap=True)
    cell(ws, f"B{rr}", f, h="right", bold=True, fill=CALC_FILL, fmt=WON)
    cell(ws, f"C{rr}", unit, h="center", color=MUTED, size=9)
    merge(ws, f"D{rr}:G{rr}", desc, size=9.5, color=MUTED, wrap=True)

merge(ws, "A41:G41", "신용카드 등 소득공제 상세 — 2026년 개정 한도 반영 (자녀 수 상향 + 전통시장·대중교통 40% + 문화체육 30%)",
      size=10, bold=True, color=EMERALD_900, fill=EMERALD_100, border=BORDER)

step2b = [
    (42, "최저사용금액 (총급여×25%)", "=B7*0.25", "기준", "이 금액을 넘게 쓴 금액부터 소득공제 대상"),
    (43, "공제대상 사용액 합계", "=SUM(B12:B16)", "합계", "신용카드 + 체크·현금 + 전통시장 + 대중교통 + 문화체육"),
    (44, "공제가능금액 (한도 적용 전)",
     '=MAX(0,B12*0.15+B13*0.3+IF(B7<=70000000,B16*0.3,B16*0.15)+B14*0.4+B15*0.4-IF(B42<=0,0,IF(B12>=B42,B42*0.15,IF(B12+B13+IF(B7<=70000000,B16,0)>=B42,B12*0.15+(B42-B12)*0.3,IF(B12+B13+IF(B7<=70000000,B16,0)+B14+B15>=B42,B12*0.15+(B13+IF(B7<=70000000,B16,0))*0.3+(B42-B12-B13-IF(B7<=70000000,B16,0))*0.4,B12*0.15+B13*0.3+IF(B7<=70000000,B16*0.3,B16*0.15)+B14*0.4+B15*0.4)))))',
     "계산", "결제수단별 공제율(15/30/40/30%) 적용 후 최저사용금액(총급여 25%)에 해당하는 금액을 차감"),
    (45, "기본공제 한도",
     '=IF(B7<=70000000,3000000,2500000)+IF(MIN(B17,2)>=2,IF(B7<=70000000,1000000,500000),IF(MIN(B17,2)=1,IF(B7<=70000000,500000,250000),0))',
     "한도", "7천만원 이하 300만/초과 250만 + 자녀 1명 50만(25만)·2명 이상 100만(50만)"),
    (46, "기본공제액", "=MIN(B44,B45)", "계산", "공제가능금액과 기본공제 한도 중 작은 금액"),
    (47, "추가공제 대상액", "=B14*0.4+B15*0.4+IF(B7<=70000000,B16*0.3,0)", "계산", "전통시장·대중교통 40% + 문화체육 30%(총급여 7천만원 이하)"),
    (48, "추가공제 한도", "=IF(B7<=70000000,3000000,2000000)", "한도", "7천만원 이하 300만원 / 초과 200만원"),
    (49, "추가공제액", "=MIN(MAX(0,B44-B46),B47,B48)", "계산", "기본한도 초과분과 추가공제 대상액 중 작은 금액(추가한도 내)"),
    (50, "신용카드 등 소득공제 합계", "=B46+B49", "합계", "기본공제액 + 추가공제액"),
    (51, "소득공제 종합한도 초과액", "=MAX(0,B40+B50-25000000)", "계산", "주택청약 + 카드 공제가 2,500만원을 넘으면 초과분을 과세표준에 합산"),
    (52, "과세표준", "=MAX(0,B7-B36-B37-B38-B39-B40-B50+B51)", "결과", "총급여 − 근로소득공제 − 인적공제 − 연금보험료 − 특별소득공제 − 주택청약 − 카드 + 종합한도 초과액"),
]
for (rr, label, f, unit, desc) in step2b:
    is_res = rr in (50, 52)
    cell(ws, f"A{rr}", label, bold=True, wrap=True, fill=(EMERALD_50 if is_res else None))
    cell(ws, f"B{rr}", f, h="right", bold=True, fill=(EMERALD_100 if rr == 52 else CALC_FILL), fmt=WON,
         color=(EMERALD_900 if rr == 52 else INK2))
    cell(ws, f"C{rr}", unit, h="center", color=MUTED, size=9)
    merge(ws, f"D{rr}:G{rr}", desc, size=9.5, color=MUTED, wrap=True)

# ---- STEP 3 ----
section(ws, "A54:G54", "STEP 3. 산출세액 & 세액공제 자동 계산")
cell(ws, "A55", "항목", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, "B55", "금액", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, "C55", "구분", bold=True, color=WHITE, fill=TEAL, h="center")
merge(ws, "D55:G55", "계산 방법", size=10, bold=True, color=WHITE, fill=TEAL, h="center")

TAX_FORMULA = ('=IF(B52<=14000000,B52*0.06,IF(B52<=50000000,840000+(B52-14000000)*0.15,'
               'IF(B52<=88000000,6240000+(B52-50000000)*0.24,IF(B52<=150000000,15360000+(B52-88000000)*0.35,'
               'IF(B52<=300000000,37060000+(B52-150000000)*0.38,IF(B52<=500000000,94060000+(B52-300000000)*0.4,'
               'IF(B52<=1000000000,174060000+(B52-500000000)*0.42,384060000+(B52-1000000000)*0.45)))))))')

step3 = [
    (56, "산출세액", TAX_FORMULA, "결과", "과세표준 × 기본세율(6~45%, 누진공제 반영) — 아래 '기본세율표' 참고"),
    (57, "근로소득세액공제",
     '=MIN(IF(B56<=1300000,B56*0.55,715000+(B56-1300000)*0.3),IF(B7<=33000000,740000,IF(B7<=70000000,MAX(660000,740000-(B7-33000000)*0.008),IF(B7<=120000000,MAX(500000,660000-(B7-70000000)*0.5),MAX(200000,500000-(B7-120000000)*0.5)))))',
     "세액공제", "산출세액의 55%/30% · 총급여별 한도 74만~20만원"),
    (58, "자녀세액공제", "=IF(B27<=0,0,IF(B27=1,250000,IF(B27=2,550000,550000+(B27-2)*400000)))",
     "세액공제", "1명 25만 · 2명 55만 · 3명 이상 55만 + 1명당 40만원"),
    (59, "혼인세액공제", '=IF(B28="예",500000,0)', "세액공제", "2024~2026년 혼인신고 1회 50만원"),
    (60, "연금계좌 공제대상 납입액", "=MIN(B18,6000000)+MIN(B19,MAX(0,9000000-MIN(B18,6000000)))",
     "계산", "연금저축 600만원 + 퇴직연금(IRP·DC) 합산 900만원 한도"),
    (61, "연금계좌 세액공제", "=B60*IF(B7<=55000000,0.15,0.12)", "세액공제", "총급여 5,500만원 이하 15% · 초과 12%"),
    (62, "월세 세액공제", '=IF(AND(B20="예",B7<=80000000),MIN(B21,10000000)*IF(B7<=55000000,0.17,0.15),0)',
     "세액공제", "월세액의 17%(총급여 5,500만원 이하)/15% · 연 1,000만원 한도 · 총급여 8,000만원 이하"),
    (63, "보장성보험료 세액공제", "=MIN(B22,1000000)*0.12", "세액공제", "연 100만원 한도 · 12%"),
    (64, "의료비 세액공제", "=MAX(0,B23-B7*0.03)*0.15", "세액공제", "총급여 3% 초과분의 15% — 3% 문턱을 넘은 금액만 공제"),
    (65, "교육비 세액공제", "=(B24+MIN(B25,B26*3000000))*0.15", "세액공제", "본인 전액 + 취학전·초중고 1명당 300만원 한도 · 15%"),
    (66, "기부금 세액공제", "=IF(B29<=10000000,B29*0.15,1500000+(B29-10000000)*0.3)",
     "세액공제", "1천만원 이하 15% · 1천만원 초과분 30%"),
    (67, "고향사랑기부금 세액공제",
     "=IF(B30<=100000,B30*100/110,IF(B30<=200000,100000*100/110+(B30-100000)*0.4,100000*100/110+100000*0.4+(B30-200000)*0.15))",
     "세액공제", "10만원까지 100/110 · 10~20만원 40% · 20만원 초과 15%"),
    (68, "표준세액공제", "=IF(SUM(B62:B66)>=130000,0,130000-SUM(B62:B66))",
     "세액공제", "보장성보험료·의료비·교육비·기부금·월세 세액공제 합계가 13만원 미만이면 그 차액"),
    (69, "세액공제 합계", "=B57+B58+B59+B61+B62+B63+B64+B65+B66+B67+B68", "합계", "위 세액공제 전체 합계 (B60 공제대상 납입액은 제외)"),
    (70, "결정세액 (소득세)", "=MAX(0,B56-B69)", "결과", "산출세액 − 세액공제 합계 (0원 밑으로는 내려가지 않음)"),
    (71, "지방소득세 (결정세액의 10%)", "=ROUND(B70*0.1,0)", "세액", "소득세 결정세액의 10%"),
    (72, "총 납부세액 (지방세 포함)", "=B70+B71", "결과", "결정세액 + 지방소득세"),
]
for (rr, label, f, unit, desc) in step3:
    is_res = rr in (70, 72)
    cell(ws, f"A{rr}", label, bold=True, wrap=True, fill=(EMERALD_50 if is_res else None))
    cell(ws, f"B{rr}", f, h="right", bold=True, fill=(EMERALD_100 if is_res else CALC_FILL), fmt=WON,
         color=(EMERALD_900 if is_res else INK2))
    cell(ws, f"C{rr}", unit, h="center", color=MUTED, size=9)
    merge(ws, f"D{rr}:G{rr}", desc, size=9.5, color=MUTED, wrap=True)

# ---- STEP 4 ----
section(ws, "A74:G74", "STEP 4. 예상 환급 / 추가 납부")
cell(ws, "A75", "항목", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, "B75", "금액", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, "C75", "구분", bold=True, color=WHITE, fill=TEAL, h="center")
merge(ws, "D75:G75", "계산 방법", size=10, bold=True, color=WHITE, fill=TEAL, h="center")

step4 = [
    (76, "기납부 소득세 (1~12월)", "=B8", "합계", "STEP 1에서 입력한 값"),
    (77, "기납부 지방소득세 (추정)", "=ROUND(B8*0.1,0)", "세액", "매월 원천징수된 소득세의 10%로 추정"),
    (78, "총 기납부세액", "=B76+B77", "합계", "기납부 소득세 + 지방소득세"),
    (79, "예상 차액 (양수 = 환급)", "=B78-B72", "결과", "총 기납부세액 − 총 납부세액"),
]
for (rr, label, f, unit, desc) in step4:
    cell(ws, f"A{rr}", label, bold=True, wrap=True)
    cell(ws, f"B{rr}", f, h="right", bold=True, fill=CALC_FILL, fmt=WON)
    cell(ws, f"C{rr}", unit, h="center", color=MUTED, size=9)
    merge(ws, f"D{rr}:G{rr}", desc, size=9.5, color=MUTED, wrap=True)

cell(ws, "A80", "결과 한 줄", bold=True, fill=EMERALD_700, color=WHITE)
merge(ws, "B80:G80", '=IF(B79>=0,"예상 환급 "&TEXT(B79,"#,##0")&"원","예상 추가 납부 "&TEXT(-B79,"#,##0")&"원")',
      size=15, bold=True, color=EMERALD_900, fill=EMERALD_100, h="left")
ws.row_dimensions[80].height = 28
cell(ws, "A81", "실효세율 (결정세액 ÷ 총급여)", bold=True, wrap=True)
cell(ws, "B81", "=IFERROR(B70/B7,0)", h="right", bold=True, fill=CALC_FILL, fmt=PCT)
cell(ws, "C81", "비율", h="center", color=MUTED, size=9)
merge(ws, "D81:G81", "소득세 기준 실효세율 (지방소득세 제외)", size=9.5, color=MUTED, wrap=True)

# ---- paid upgrade box ----
section(ws, "A83:G83", "풀버전(유료)에서 더 계산하는 것 — 크몽에서 '시트랩웍스' 검색")
upgrade = [
    "• 12/31 전 연금저축·IRP 추가 납입 시뮬레이션 — +50 / +100 / +200만원을 더 넣으면 세액공제·예상 환급이 얼마나 늘어나는지 한 표에서 비교합니다.",
    "• 맞벌이 공제 몰아주기 3시나리오 비교 — 자녀·월세·카드 등 공제를 부부 중 누구 이름으로 받을지 3가지로 나눠 유리한 쪽을 고릅니다.",
    "• 27항목 셀프 체크리스트 + 증빙서류 24종 관리 + 인쇄용 A4 체크리스트 PDF 4쪽으로 빠뜨린 공제·서류를 막습니다.",
    "• 경로우대·장애인·한부모 추가공제, 의료비 일반 부양가족·난임시술비, 대학생 자녀 교육비까지 반영합니다.",
]
for i, t in enumerate(upgrade):
    rr = 84 + i
    merge(ws, f"A{rr}:G{rr}", t, size=9.5, color=INK2, fill=EMERALD_50, wrap=True)
    ws.row_dimensions[rr].height = 22
merge(ws, "A88:G88", "※ 이 무료 간이판은 단일 근로자의 기본 소득·세액공제까지 계산합니다. 위 기능은 유료 풀버전에만 있습니다.",
      size=9, color=MUTED, wrap=True)

# ---- basic rate table ----
section(ws, "A90:G90", "참고. 2026년 귀속 기본세율표 (소득세법 §55)")
cell(ws, "A91", "과세표준 구간", bold=True, color=WHITE, fill=TEAL, h="center")
cell(ws, "B91", "세율", bold=True, color=WHITE, fill=TEAL, h="center")
merge(ws, "C91:G91", "산출세액", size=10, bold=True, color=WHITE, fill=TEAL, h="center")
brackets = [
    ("1,400만원 이하", 0.06, "과세표준 × 6%"),
    ("1,400만원 초과 ~ 5,000만원 이하", 0.15, "84만원 + (1,400만원 초과분 × 15%)"),
    ("5,000만원 초과 ~ 8,800만원 이하", 0.24, "624만원 + (5,000만원 초과분 × 24%)"),
    ("8,800만원 초과 ~ 1억 5,000만원 이하", 0.35, "1,536만원 + (8,800만원 초과분 × 35%)"),
    ("1억 5,000만원 초과 ~ 3억원 이하", 0.38, "3,706만원 + (1억 5,000만원 초과분 × 38%)"),
    ("3억원 초과 ~ 5억원 이하", 0.40, "9,406만원 + (3억원 초과분 × 40%)"),
    ("5억원 초과 ~ 10억원 이하", 0.42, "1억 7,406만원 + (5억원 초과분 × 42%)"),
    ("10억원 초과", 0.45, "3억 8,406만원 + (10억원 초과분 × 45%)"),
]
for i, (rng_txt, rate, calc) in enumerate(brackets):
    rr = 92 + i
    cell(ws, f"A{rr}", rng_txt, bold=True)
    cell(ws, f"B{rr}", rate, h="center", fmt="0%")
    merge(ws, f"C{rr}:G{rr}", calc, size=9.5, color=MUTED)

section(ws, "A101:G101", "참고. 이 무료 간이판이 반영하지 않는 항목")
notes = [
    "주택자금 공제(주택임차차입금 원리금, 장기주택저당차입금 이자), 중소기업 취업자 감면, 출산·입양 세액공제, 경로우대·장애인·한부모·부녀자 추가공제",
    "의료비 일반 부양가족(연 700만원 한도)·난임시술비(30%)·미숙아(20%), 안경·콘택트렌즈(1인 50만원 한도), 산후조리원(출산 1회 200만원 한도), 대학생 자녀 교육비",
    "기부금 공제한도(근로소득금액의 30%, 종교단체 10%), ISA 만기 전환 추가한도, 근로소득 외 사업·금융·양도소득",
]
for i, t in enumerate(notes):
    rr = 102 + i
    merge(ws, f"A{rr}:G{rr}", "• " + t, size=9.5, color=MUTED, wrap=True)
    ws.row_dimensions[rr].height = 20

merge(ws, "A106:G106", DISCLAIMER, size=9.5, color=AMBER_700, fill=AMBER_50, wrap=True)
ws.row_dimensions[106].height = 40

ws.freeze_panes = "A5"
ws.sheet_view.showGridLines = False
ws.page_setup.orientation = "portrait"
ws.page_setup.fitToWidth = 1
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

wb.properties.title = "2026년 귀속 연말정산 환급 계산기 — 무료 간이판"
wb.properties.subject = "2026년 귀속 연말정산 (2027년 1~2월 정산)"
wb.properties.creator = "SheetLab"
wb.properties.description = "참고용 예상치입니다. 실제 신고는 국세청 홈택스 간소화 자료·세무 안내 기준에 따릅니다."

OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print("saved", OUT, OUT.stat().st_size, "bytes")

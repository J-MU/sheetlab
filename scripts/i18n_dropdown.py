#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Localization tables for the guide #5 practice workbook (drop-downs, data validation).

Every Korean string, defined name, sheet name and sample amount in
assets/downloads/dropdown-dependent-practice.xlsx is mapped here.
English edition shows money in US dollars (KRW ÷ 100), Japanese in yen (KRW as is).

Indirect() lookups require the category headers to equal the defined names, so the
category words (사무용품 → OfficeSupplies / 事務用品) are localized **identically** in
the cell text, the defined name and the defined-name list.
"""

SHEETS = {
    "1_사용방법": ("1_How_to_use", "1_使い方"),
    "2_기본_드롭다운_연동": ("2_Basic_Dropdown", "2_基本ドロップダウン"),
    "3_종속_드롭다운": ("3_Dependent_Dropdown", "3_連動ドロップダウン"),
    "4_입력폼_실전": ("4_Input_Form", "4_入力フォーム"),
    "5_기준데이터": ("5_Reference_Data", "5_基準データ"),
}

# defined names: Korean → (English, Japanese).  INDIRECT() targets included.
NAMES = {
    "지출항목": ("ExpenseItem", "支出項目"),
    "지출코드": ("ExpenseCode", "支出コード"),
    "지출계정": ("ExpenseAccount", "支出勘定"),
    "지출세율": ("ExpenseRate", "消費税率"),
    "지출증빙": ("ExpenseEvidence", "支出証憑"),
    "지출표": ("ExpenseTable", "支出表"),
    "상태목록": ("StatusList", "ステータス一覧"),
    "대분류목록": ("CategoryList", "大分類一覧"),
    "사무용품": ("Stationery", "事務用品"),
    "전산장비": ("IT", "情報機器"),
    "복리후생": ("Benefits", "福利厚生"),
    "시설관리": ("Facilities", "施設管理"),
}

EXPENSE_ITEMS = [("식비", "Food", "食費"), ("교통비", "Transport", "交通費"),
                 ("통신비", "Phone", "通信費"), ("주거·관리비", "Housing", "住居・管理費"),
                 ("도서·교육", "Books & training", "書籍・研修"), ("의료·건강", "Medical", "医療・健康"),
                 ("경조사", "Gifts & events", "慶弔"), ("기타", "Other", "その他")]
ACCOUNTS = [("복리후생비", "Welfare expenses", "福利厚生費"), ("여비교통비", "Travel & transport", "旅費交通費"),
            ("지급임차료", "Rent paid", "支払家賃"), ("교육훈련비", "Training", "教育訓練費"),
            ("접대비", "Entertainment", "接待交際費"), ("잡비", "Miscellaneous", "雑費")]
EVIDENCE = [("카드전표", "Card slip", "カード伝票"), ("세금계산서", "Tax invoice", "請求書"),
            ("계좌이체", "Bank transfer", "振込"), ("영수증", "Receipt", "領収書"),
            ("간이영수증", "Simple receipt", "簡易領収書")]
APPROVER = [("팀장", "Team lead", "チーム長"), ("실장", "Head of dept.", "部長"), ("대표", "CEO", "代表")]
STATUSES = [("접수", "Received", "受付"), ("검토 중", "In review", "検討中"),
            ("승인", "Approved", "承認"), ("반려", "Rejected", "差戻し"), ("완료", "Completed", "完了")]
CATEGORIES = [
    ("사무용품", "Stationery", "事務用品",
     [("필기구", "Pens & pencils", "筆記具"), ("용지·봉투", "Paper & envelopes", "用紙・封筒"),
      ("데스크용품", "Desk accessories", "デスク用品"), ("파일·바인더", "Files & binders", "ファイル・バインダー")]),
    ("전산장비", "IT", "情報機器",
     [("모니터·주변기기", "Monitors & peripherals", "モニター・周辺機器"),
      ("케이블·어댑터", "Cables & adapters", "ケーブル・アダプター"),
      ("저장장치", "Storage", "ストレージ"), ("소프트웨어", "Software", "ソフトウェア")]),
    ("복리후생", "Benefits", "福利厚生",
     [("커피·다과", "Coffee & snacks", "コーヒー・お菓子"), ("사내행사", "Company events", "社内イベント"),
      ("교통지원", "Commuter support", "交通費補助"), ("건강검진", "Health check", "健康診断")]),
    ("시설관리", "Facilities", "施設管理",
     [("조명·전등", "Lighting", "照明"), ("냉난방", "Heating & cooling", "空調"),
      ("청소용품", "Cleaning supplies", "清掃用品"), ("보수·수리", "Repairs", "補修・修理")]),
]
ITEMS = [("젤펜 0.5 (12자루)", "Gel pen 0.5 (12-pack)", "ジェルペン 0.5(12 本入)"),
         ("USB-C 허브 케이블", "USB-C hub cable", "USB-C ハブケーブル"),
         ("원두 1kg", "Coffee beans 1 kg", "コーヒー豆 1kg"),
         ("LED 8W 6개입", "LED 8 W (6-pack)", "LED 8W 6 個入"),
         ("A4 복사용지 5권", "A4 copy paper (5 reams)", "A4 コピー用紙 5 冊"),
         ("USB 128GB", "USB 128 GB", "USB 128GB"),
         ("간식 꾸러미", "Snack box", "お菓子セット"),
         ("필터 교체 키트", "Filter replacement kit", "フィルター交換キット"),
         ("서류 정리함", "Document tray", "書類トレー"),
         ("무선 키보드", "Wireless keyboard", "ワイヤレスキーボード")]

# verification labels used inside formulas
V_DUP = ("Duplicate request ID", "申請番号の重複")
V_MISSING = ("Missing required field", "必須項目の未入力")
V_MISMATCH_FORM = ("Category mismatch", "大分類・小分類の不一致")
V_OK_FORM = ("OK", "正常")
V_MATCH = ("Match", "一致")
V_MISMATCH = ("Category mismatch", "大分類と不一致")
V_CHECKCAT = ("Check category", "大分類を確認")


def _t(pairs):
    return {ko: (en, ja) for ko, en, ja in pairs}


TEXT = {
    # ================= sheet 1 =================
    "엑셀 드롭다운 목록 + 선택값 연동 실전 3종 — 예제 워크북": (
        "Drop-down lists and linked values in practice (3 patterns) — practice workbook",
        "ドロップダウン リストと連動の実践 3 パターン — 練習用ワークブック"),
    "기본 드롭다운·코드 자동 연동 · 종속(연동) 드롭다운 · 실무 입력 폼 · 시트 5개 · 데이터 유효성 검사 11개 · 이름 정의 12개 · 매크로 없음": (
        "Basic drop-down with automatic codes · dependent drop-down · input form · 5 sheets · 11 data-validation rules · 12 defined names · no macros",
        "基本ドロップダウンとコード自動入力・連動ドロップダウン・入力フォーム・シート 5 枚・データの入力規則 11 個・名前の定義 12 個・マクロなし"),
    "※ SheetLab 5편 「엑셀 드롭다운 목록 + 선택값 연동 실전 3종 (데이터 유효성 검사)」의 무료 예제 워크북입니다. "
    "이름·금액·날짜는 모두 가상의 예시이며 실제 인물·계정과 무관합니다. "
    "파란 칸이 입력 칸이고, 셀을 누르면 오른쪽 화살표(드롭다운)가 나타납니다. 매크로는 없습니다.": (
        "Free practice workbook for SheetLab guide #5, \"Drop-down lists and linked values (data validation)\". "
        "All names, amounts and dates are fictional and unrelated to any real person or account. "
        "Blue cells are inputs; click a cell and the drop-down arrow appears on its right. No macros.",
        "SheetLab 第 5 回「ドロップダウン リストと連動の実践(データの入力規則)」の無料練習用ワークブックです。"
        "名前・金額・日付はすべて架空の例で、実在の人物・アカウントとは関係ありません。"
        "青いセルが入力セルで、セルを選ぶと右側に矢印(ドロップダウン)が出ます。マクロはありません。"),
    "① 시트 안내 — 무엇을 배우고, 무엇을 바꿔 보나": (
        "① Sheet guide — what you learn, what to change", "① シート案内 — 何を学び、何を変えてみるか"),
    "시트": ("Sheet", "シート"),
    "무엇을 배우나": ("What it teaches", "学べること"),
    "검증 규칙": ("Validation rules", "入力規則"),
    "바꿔 볼 것": ("Try changing", "変えてみる"),
    "C열 항목 드롭다운에서 고르면 D~G열 코드·계정과목·증빙·부가세율이 XLOOKUP으로 자동 입력됩니다": (
        "Pick an item in the column C drop-down and columns D–G (code, account, evidence, VAT rate) fill themselves with XLOOKUP",
        "C 列の項目ドロップダウンで選ぶと、D〜G 列(コード・勘定科目・証憑・消費税率)が XLOOKUP で自動入力されます"),
    "데이터 유효성 검사 1개 · C6:C17 목록": ("1 validation rule · C6:C17 list", "入力規則 1 個・C6:C17 リスト"),
    "C6의 '식비'를 '교통비'로 바꿔 코드·부가세율(10%→0%)·합계가 따라 바뀌는지 보기": (
        "Change C6 from Food to Transport and watch the code, the VAT rate (10 % → 0 %) and the total follow",
        "C6 の「食費」を「交通費」に変えて、コード・消費税率(10%→0%)・合計が変わるのを確認"),
    "C열 대분류를 고르면 D열 소분류 드롭다운이 =INDIRECT($C6)로 그 대분류의 소분류만 보여 줍니다": (
        "Choose a category in column C and the column D drop-down shows only that category's subcategories via =INDIRECT($C6)",
        "C 列の大分類を選ぶと、D 列のドロップダウンが =INDIRECT($C6) でその大分類の小分類だけを表示します"),
    "데이터 유효성 검사 2개 · C6:C17, D6:D17": ("2 validation rules · C6:C17, D6:D17", "入力規則 2 個・C6:C17, D6:D17"),
    "C6을 '사무용품' → '전산장비'로 바꾸고 D6 드롭다운을 열어 목록이 바뀌었는지 보기": (
        "Change C6 from Office supplies to IT equipment and open the D6 drop-down to see the list change",
        "C6 を「事務用品」→「情報機器」に変えて D6 のドロップダウンを開き、リストが変わるのを確認"),
    "신청번호 중복, 날짜 범위, 종속 드롭다운, 품목 2글자 이상, 수량 1~99 정수, 금액 > 0, 상태 목록을 한 화면에서 막습니다": (
        "Blocks duplicate request IDs, out-of-range dates, wrong category pairs, item names under 2 characters, quantities outside 1–99, amounts ≤ 0 and statuses outside the list — all on one sheet",
        "申請番号の重複・日付の範囲外・大分類と合わない小分類・2 文字未満の品目・1〜99 以外の数量・0 以下の金額・リスト外のステータスを 1 画面で防ぎます"),
    "데이터 유효성 검사 8개 · A6:H17": ("8 validation rules · A6:H17", "入力規則 8 個・A6:H17"),
    "A16에 REQ-002를 입력해 중복 오류 메시지 보기 · C7을 바꿔 I7 '대분류·소분류 불일치' 보기": (
        "Type REQ-002 in A16 to see the duplicate error · change C7 to see \"Category mismatch\" in I7",
        "A16 に REQ-002 を入力して重複エラーを見る・C7 を変えて I7 の「大分類・小分類の不一致」を見る"),
    "모든 드롭다운 목록의 원본(표 A 지출 코드표 · 표 B 상태 · 표 C 대분류별 소분류)과 이름 정의가 여기 있습니다": (
        "Every drop-down source (table A expense codes, table B statuses, table C category → subcategory) and all defined names live here",
        "すべてのドロップダウンの元データ(表 A 支出コード表・表 B ステータス・表 C 大分類別の小分類)と名前の定義はここにあります"),
    "— (원본 데이터 · 이름 정의 12개)": ("— (source data · 12 defined names)", "— (元データ・名前の定義 12 個)"),
    "표 A의 A7 '식비'를 '식대'로 바꾸면 2번 시트 드롭다운과 수식이 바로 따라 바뀝니다": (
        "Rename A7 in table A from Food to Meals and the drop-down and formulas on sheet 2 follow at once",
        "表 A の A7「食費」を「食事代」に変えると、シート 2 のドロップダウンと数式がすぐ追従します"),
    "② 데이터 유효성 검사 정답표 (데이터 > 데이터 유효성 검사에서 그대로 확인됩니다)": (
        "② Data-validation answer key (check it in Data > Data Validation)",
        "② データの入力規則の解答一覧(データ > データの入力規則でそのまま確認できます)"),
    "시트 · 적용 범위": ("Sheet · range", "シート・適用範囲"),
    "유형 · 조건": ("Type · condition", "種類・条件"),
    "원본 목록 / 수식": ("Source list / formula", "元の値 / 数式"),
    "오류 메시지 (스타일 중지)": ("Error message (Stop style)", "エラーメッセージ(停止スタイル)"),
    "2_기본_드롭다운_연동 · C6:C17": ("2_Basic_Dropdown · C6:C17", "2_基本ドロップダウン・C6:C17"),
    "목록 (드롭다운)": ("List (drop-down)", "リスト(ドロップダウン)"),
    "=지출항목  →  '5_기준데이터'!$A$7:$A$14": ("=ExpenseItem  →  '5_Reference_Data'!$A$7:$A$14",
                                               "=支出項目  →  '5_基準データ'!$A$7:$A$14"),
    "목록에서 고르세요 — 항목은 목록에 있는 값만": ("Pick from the list — only listed items",
                                                   "リストから選んでください — リストにある値のみ"),
    "3_종속_드롭다운 · C6:C17": ("3_Dependent_Dropdown · C6:C17", "3_連動ドロップダウン・C6:C17"),
    "=대분류목록  →  '5_기준데이터'!$B$26:$E$26": ("=CategoryList  →  '5_Reference_Data'!$B$26:$E$26",
                                                  "=大分類一覧  →  '5_基準データ'!$B$26:$E$26"),
    "목록에서 고르세요 — 대분류 4개 중 하나만": ("Pick from the list — one of the four categories",
                                                "リストから選んでください — 大分類 4 つのうち 1 つ"),
    "3_종속_드롭다운 · D6:D17": ("3_Dependent_Dropdown · D6:D17", "3_連動ドロップダウン・D6:D17"),
    "목록 · INDIRECT": ("List · INDIRECT", "リスト・INDIRECT"),
    "=INDIRECT($C6)  →  고른 대분류의 이름 정의": ("=INDIRECT($C6)  →  the defined name of the chosen category",
                                                  "=INDIRECT($C6)  →  選んだ大分類の名前の定義"),
    "먼저 대분류를 고르세요 — C열을 먼저 고르세요": ("Choose a category first — start with column C",
                                                   "先に大分類を選んでください — C 列から"),
    "4_입력폼_실전 · A6:A17": ("4_Input_Form · A6:A17", "4_入力フォーム・A6:A17"),
    "사용자 지정 (중복 금지)": ("Custom (no duplicates)", "ユーザー設定(重複禁止)"),
    "=COUNTIF($A$6:$A$17,A6)=1": ("=COUNTIF($A$6:$A$17,A6)=1", "=COUNTIF($A$6:$A$17,A6)=1"),
    "이미 있는 신청번호입니다 — 한 번만 등록": ("This request ID already exists — enter once only",
                                              "すでにある申請番号です — 1 回だけ登録"),
    "4_입력폼_실전 · B6:B17": ("4_Input_Form · B6:B17", "4_入力フォーム・B6:B17"),
    "날짜 · 사이 (2026-01-01 ~ 2027-12-31)": ("Date · between (2026-01-01 – 2027-12-31)",
                                             "日付・期間(2026-01-01 〜 2027-12-31)"),
    "DATE(2026,1,1) ~ DATE(2027,12,31)": ("DATE(2026,1,1) – DATE(2027,12,31)", "DATE(2026,1,1) 〜 DATE(2027,12,31)"),
    "날짜를 확인하세요 — 범위 밖 날짜 차단": ("Check the date — dates outside the range are blocked",
                                           "日付を確認してください — 範囲外の日付はブロック"),
    "4_입력폼_실전 · C6:C17": ("4_Input_Form · C6:C17", "4_入力フォーム・C6:C17"),
    "=대분류목록": ("=CategoryList", "=大分類一覧"),
    "대분류를 고르세요 — 4개 중에서": ("Choose a category — one of four", "大分類を選んでください — 4 つのうちから"),
    "4_입력폼_실전 · D6:D17": ("4_Input_Form · D6:D17", "4_入力フォーム・D6:D17"),
    "=INDIRECT($C6)": ("=INDIRECT($C6)", "=INDIRECT($C6)"),
    "먼저 대분류를 고르세요 — C열을 먼저": ("Choose a category first — column C comes first", "先に大分類を選んでください — C 列が先"),
    "4_입력폼_실전 · E6:E17": ("4_Input_Form · E6:E17", "4_入力フォーム・E6:E17"),
    "사용자 지정 (빈 칸·짧은 글 금지)": ("Custom (no blanks, no 1-character text)", "ユーザー設定(空白・短すぎる文字を禁止)"),
    "=AND(E6<>\"\",LEN(TRIM(E6))>=2)": ("=AND(E6<>\"\",LEN(TRIM(E6))>=2)", "=AND(E6<>\"\",LEN(TRIM(E6))>=2)"),
    "품목을 입력하세요 — 2글자 이상": ("Enter an item — 2 characters or more", "品目を入力してください — 2 文字以上"),
    "4_입력폼_실전 · F6:F17": ("4_Input_Form · F6:F17", "4_入力フォーム・F6:F17"),
    "정수 · 사이 (1 ~ 99)": ("Whole number · between (1 – 99)", "整数・期間(1 〜 99)"),
    "1 ~ 99": ("1 – 99", "1 〜 99"),
    "수량은 1~99 — 정수만": ("Quantity 1–99 — whole numbers only", "数量は 1〜99 — 整数のみ"),
    "4_입력폼_실전 · G6:G17": ("4_Input_Form · G6:G17", "4_入力フォーム・G6:G17"),
    "10진수 · 다음보다 큼 (0)": ("Decimal · greater than (0)", "小数・次の値より大きい(0)"),
    "> 0": ("> 0", "> 0"),
    "금액을 확인하세요 — 0보다 큰 숫자": ("Check the amount — a number greater than 0", "金額を確認してください — 0 より大きい数値"),
    "4_입력폼_실전 · H6:H17": ("4_Input_Form · H6:H17", "4_入力フォーム・H6:H17"),
    "=상태목록  →  '5_기준데이터'!$A$18:$A$22": ("=StatusList  →  '5_Reference_Data'!$A$18:$A$22",
                                                 "=ステータス一覧  →  '5_基準データ'!$A$18:$A$22"),
    "상태를 고르세요 — 5개 중 하나만": ("Choose a status — one of five", "ステータスを選んでください — 5 つのうち 1 つ"),
    "③ 이름 정의 12개 (수식 > 이름 관리자에서 확인 · 수정)": (
        "③ The 12 defined names (check and edit them in Formulas > Name Manager)",
        "③ 名前の定義 12 個(数式 > 名前の管理で確認・修正)"),
    "이름": ("Name", "名前"),
    "가리키는 범위": ("Refers to", "参照範囲"),
    "쓰는 곳": ("Used for", "使う場所"),
    "왜 이름으로 만드나": ("Why a name", "なぜ名前にするか"),
    "'5_기준데이터'!$A$7:$A$14": ("'5_Reference_Data'!$A$7:$A$14", "'5_基準データ'!$A$7:$A$14"),
    "2번 시트 C열 드롭다운 원본 · XLOOKUP 찾을 범위": ("Sheet 2 column C drop-down source · XLOOKUP lookup range",
                                                      "シート 2 の C 列ドロップダウンの元数据・XLOOKUP の検索範囲"),
    "목록이 늘어도 이름만 고치면 됨": ("Grow the list and you only fix the name", "リストが増えても名前を直すだけ"),
    "지출코드 · 지출계정 · 지출증빙 · 지출세율": ("ExpenseCode · ExpenseAccount · ExpenseEvidence · ExpenseRate",
                                                "支出コード・支出勘定・支出証憑・消費税率"),
    "$B$7:$B$14 · $C$7:$C$14 · $E$7:$E$14 · $D$7:$D$14": ("$B$7:$B$14 · $C$7:$C$14 · $E$7:$E$14 · $D$7:$D$14",
                                                          "$B$7:$B$14 · $C$7:$C$14 · $E$7:$E$14 · $D$7:$D$14"),
    "XLOOKUP이 돌려줄 값 범위": ("The ranges XLOOKUP returns from", "XLOOKUP が返す値の範囲"),
    "열 순서가 바뀌어도 수식이 안 깨짐": ("Reorder the columns and the formulas survive", "列の順序が変わっても数式は壊れない"),
    "지출표": ("ExpenseTable", "支出表"),
    "'5_기준데이터'!$A$7:$F$14": ("'5_Reference_Data'!$A$7:$F$14", "'5_基準データ'!$A$7:$F$14"),
    "VLOOKUP 호환 수식의 표 범위": ("Table range for the VLOOKUP fallback", "VLOOKUP 互換数式の表の範囲"),
    "VLOOKUP은 표 전체가 필요": ("VLOOKUP needs the whole table", "VLOOKUP は表全体が必要"),
    "상태목록": ("StatusList", "ステータス一覧"),
    "'5_기준데이터'!$A$18:$A$22": ("'5_Reference_Data'!$A$18:$A$22", "'5_基準データ'!$A$18:$A$22"),
    "4번 시트 H열 상태 드롭다운": ("Sheet 4 column H status drop-down", "シート 4 の H 列ステータスドロップダウン"),
    "상태 문구를 한 곳에서 관리": ("Keep the status words in one place", "ステータスの文言を 1 か所で管理"),
    "대분류목록": ("CategoryList", "大分類一覧"),
    "'5_기준데이터'!$B$26:$E$26": ("'5_Reference_Data'!$B$26:$E$26", "'5_基準データ'!$B$26:$E$26"),
    "3·4번 시트 C열 대분류 드롭다운": ("Sheets 3 and 4, column C category drop-down", "シート 3・4 の C 列大分類ドロップダウン"),
    "26행 머리글 = 대분류 4개": ("Row 26 headers = the four categories", "26 行目の見出し = 大分類 4 つ"),
    "사무용품 · 전산장비 · 복리후생 · 시설관리": ("Stationery · IT · Benefits · Facilities",
                                                "事務用品・情報機器・福利厚生・施設管理"),
    "각 열의 27~30행 ($B$27:$B$30 등)": ("Rows 27–30 of each column ($B$27:$B$30 etc.)", "各列の 27〜30 行目($B$27:$B$30 など)"),
    "D열 =INDIRECT($C6)가 찾는 목록": ("The lists column D's =INDIRECT($C6) looks up", "D 列の =INDIRECT($C6) が探すリスト"),
    "대분류 이름과 이름 정의가 같아야 함": ("The category word must equal the defined name", "大分類の文字と名前の定義が一致している必要あり"),
    "④ 기본 드롭다운 만들기 — 4단계": ("④ Build a basic drop-down — 4 steps", "④ 基本のドロップダウンを作る — 4 ステップ"),
    "단계": ("Step", "ステップ"),
    "할 일": ("What to do", "やること"),
    "어디서 · 무엇을": ("Where · what", "どこで・何を"),
    "확인할 것": ("Check", "確認すること"),
    "1": ("1", "1"),
    "목록 원본 준비": ("Prepare the list", "リストの元データを用意"),
    "5_기준데이터 A7:A14처럼 목록이 될 값만 한 줄로 늘어놓습니다. 빈 칸이 끼면 목록 끝이 잘립니다.": (
        "Lay the values out in one line, as in 5_Reference_Data A7:A14. A blank in the middle cuts the list short.",
        "5_基準データ A7:A14 のように、リストにする値だけを 1 列に並べます。途中に空白があるとリストの末尾が切れます。"),
    "목록에 빈 칸이 없는지": ("No blanks in the list", "リストに空白がないか"),
    "드롭다운 걸 범위 선택": ("Select the range for the drop-down", "ドロップダウンを設定する範囲を選ぶ"),
    "2_기본_드롭다운_연동의 C6:C17을 고릅니다(빈 예비 행까지 넉넉히).": (
        "Select C6:C17 on 2_Basic_Dropdown (include the spare rows).",
        "2_基本ドロップダウンの C6:C17 を選びます(予備行まで含めて広めに)。"),
    "범위의 첫 셀이 C6인지": ("That the first cell is C6", "範囲の先頭セルが C6 か"),
    "데이터 > 데이터 유효성 검사 > 설정": ("Data > Data Validation > Settings", "データ > データの入力規則 > 設定"),
    "허용: '목록' · 원본: =지출항목 (또는 ='5_기준데이터'!$A$7:$A$14) · '드롭다운 표시' 체크.": (
        "Allow: List · Source: =ExpenseItem (or ='5_Reference_Data'!$A$7:$A$14) · keep \"In-cell dropdown\" ticked.",
        "入力値の種類: リスト・元の値: =支出項目(または ='5_基準データ'!$A$7:$A$14)・「ドロップダウン リストから選択」にチェック。"),
    "원본 칸에 = 와 이름": ("An equals sign and a name in the source box", "元の値の欄に = と名前"),
    "오류 메시지 입력 후 확인": ("Write the error message, then OK", "エラーメッセージを入れて OK"),
    "'잘못된 데이터 입력 시'에서 스타일 '중지' · 제목 '목록에서 고르세요' · 메시지 입력. 입력 메시지 탭에서 안내 문구도 넣습니다.": (
        "On the Error Alert tab: style Stop, title \"Pick from the list\", and the message. The Input Message tab adds a tooltip.",
        "「エラー メッセージ」タブでスタイル「停止」・タイトル「リストから選んでください」・メッセージを入力。「入力メッセージ」タブでヒントも入れます。"),
    "목록 밖 값을 입력해 오류 확인": ("Type an unlisted value to see the error", "リスト外の値を入力してエラーを確認"),
    "⑤ 종속 드롭다운 만들기 — 이름 정의 4단계 (INDIRECT)": (
        "⑤ Build a dependent drop-down — 4 steps with defined names (INDIRECT)",
        "⑤ 連動ドロップダウンを作る — 名前の定義で 4 ステップ(INDIRECT)"),
    "대분류 목록 만들기": ("Lay out the categories", "大分類のリストを作る"),
    "5_기준데이터 B26:E26에 사무용품·전산장비·복리후생·시설관리 머리글을 두고, 그 아래 각 열에 소분류를 적습니다.": (
        "Put the four category headers in 5_Reference_Data B26:E26 and list the subcategories down each column.",
        "5_基準データ B26:E26 に 4 つの大分類の見出しを置き、その下の各列に小分類を並べます。"),
    "머리글과 대분류 글자가 한 글자까지 같아야 함": ("The header and the category word must match exactly",
                                                   "見出しと大分類の文字が 1 文字まで同じであること"),
    "대분류 이름을 이름 정의로": ("Turn each category header into a defined name", "大分類の名前を名前の定義にする"),
    "각 열의 머리글(사무용품 등)을 선택 > 수식 > 이름 정의 > 이름이 '사무용품', 범위가 $B$27:$B$30인지 확인.": (
        "Select a column header (Stationery etc.) > Formulas > Define Name > name Stationery, refers to $B$27:$B$30.",
        "各列の見出し(事務用品など)を選び > 数式 > 名前の定義 > 名前が「事務用品」、範囲が $B$27:$B$30 か確認。"),
    "이름 = 대분류 글자 그대로": ("The name is the category word, exactly", "名前は大分類の文字そのまま"),
    "대분류 드롭다운": ("Category drop-down", "大分類のドロップダウン"),
    "C6:C17에 데이터 유효성 검사 > 목록 > 원본 =대분류목록.": (
        "On C6:C17, Data Validation > List > Source =CategoryList.",
        "C6:C17 にデータの入力規則 > リスト > 元の値 =大分類一覧。"),
    "C열에 4개가 나오는지": ("That column C shows four options", "C 列に 4 つ出るか"),
    "소분류 드롭다운": ("Subcategory drop-down", "小分類のドロップダウン"),
    "D6:D17에 데이터 유효성 검사 > 목록 > 원본 =INDIRECT($C6). $C6은 범위 첫 행(D6) 기준 상대참조라 아래 행은 $C7·$C8로 따라 내려갑니다.": (
        "On D6:D17, Data Validation > List > Source =INDIRECT($C6). $C6 is relative to the first row of the range (D6), so it walks down as $C7, $C8…",
        "D6:D17 にデータの入力規則 > リスト > 元の値 =INDIRECT($C6)。$C6 は範囲の先頭行(D6)基準の相対参照なので、下の行は $C7・$C8 と下がります。"),
    "C6을 바꾸면 D6 목록이 바뀌는지": ("That changing C6 changes the D6 list", "C6 を変えると D6 のリストが変わるか"),
    "⑥ XLOOKUP / VLOOKUP 호환 수식 (2_기본_드롭다운_연동의 D~G열)": (
        "⑥ XLOOKUP / VLOOKUP fallbacks (columns D–G of 2_Basic_Dropdown)",
        "⑥ XLOOKUP / VLOOKUP 互換の数式(2_基本ドロップダウンの D〜G 列)"),
    "함수": ("Function", "関数"),
    "수식 예시 (D6 코드)": ("Example formula (D6, code)", "数式の例(D6 コード)"),
    "되는 버전": ("Works in", "使えるバージョン"),
    "메모": ("Note", "メモ"),
    "XLOOKUP (워크북에 들어 있는 수식)": ("XLOOKUP (the formula in the workbook)", "XLOOKUP(このブックの数式)"),
    "=IF($C6=\"\",\"\",XLOOKUP($C6,지출항목,지출코드,\"\",0))": (
        "=IF($C6=\"\",\"\",XLOOKUP($C6,ExpenseItem,ExpenseCode,\"\",0))",
        "=IF($C6=\"\",\"\",XLOOKUP($C6,支出項目,支出コード,\"\",0))"),
    "Excel 365 · Excel 2021 · Google Sheets · LibreOffice 24+": (
        "Excel 365 · Excel 2021 · Google Sheets · LibreOffice 24+",
        "Excel 365・Excel 2021・Google スプレッドシート・LibreOffice 24+"),
    "찾을 범위가 어느 열이든 되고, 없으면 \"\"를 돌려줌": (
        "The lookup range can be any column; returns \"\" when not found",
        "検索範囲はどの列でも可。見つからなければ \"\" を返す"),
    "VLOOKUP (Excel 2019 이하 호환)": ("VLOOKUP (Excel 2019 and older)", "VLOOKUP(Excel 2019 以前)"),
    "=IF($C6=\"\",\"\",VLOOKUP($C6,지출표,2,FALSE))": ("=IF($C6=\"\",\"\",VLOOKUP($C6,ExpenseTable,2,FALSE))",
                                                      "=IF($C6=\"\",\"\",VLOOKUP($C6,支出表,2,FALSE))"),
    "Excel 2007 이상 · Google Sheets · LibreOffice": ("Excel 2007 and later · Google Sheets · LibreOffice",
                                                      "Excel 2007 以降・Google スプレッドシート・LibreOffice"),
    "표의 첫 열에서 찾고 2번째 열을 돌려줌 · 정확히 일치(FALSE) 필수": (
        "Looks in the first column and returns the second · the FALSE (exact) argument is required",
        "表の先頭列で探して 2 列目を返す・完全一致(FALSE)が必須"),
    "INDEX + MATCH (왼쪽 열 조회 호환)": ("INDEX + MATCH (left lookups)", "INDEX + MATCH(左側の列の参照)"),
    "=IF($C6=\"\",\"\",INDEX(지출코드,MATCH($C6,지출항목,0)))": (
        "=IF($C6=\"\",\"\",INDEX(ExpenseCode,MATCH($C6,ExpenseItem,0)))",
        "=IF($C6=\"\",\"\",INDEX(支出コード,MATCH($C6,支出項目,0)))"),
    "모든 버전 · Google Sheets · LibreOffice": ("Every version · Google Sheets · LibreOffice",
                                               "すべてのバージョン・Google スプレッドシート・LibreOffice"),
    "VLOOKUP으로 못 하는 왼쪽 열 조회도 가능": ("Works even when the value sits left of the key", "VLOOKUP ではできない左側の列の参照も可能"),
    "⑦ Google Sheets에서도 쓰려면": ("⑦ Doing the same in Google Sheets", "⑦ Google スプレッドシートでも使うには"),
    "• 메뉴: 데이터 > 데이터 확인 > 범위에 표를 추가 > 기준: '드롭다운' > 기준을 '범위에서'로 두고 목록 범위를 잡습니다. (또는 셀 메뉴 > 드롭다운)": (
        "• Menu: Data > Data validation > Add rule > Criteria: Dropdown > take the list \"From a range\". (Or right-click a cell > Dropdown.)",
        "• メニュー: データ > データの入力規則 > ルールを追加 > 条件: ドロップダウン > 「範囲から」でリスト範囲を指定。(またはセルのメニュー > ドロップダウン)"),
    "• 이름 정의는 데이터 > 이름이 지정된 범위에서 만듭니다. 대분류별 이름(사무용품 등)을 만든 뒤 소분류 범위에 =INDIRECT($C6)를 쓰면 종속 드롭다운이 그대로 동작합니다.": (
        "• Defined names live in Data > Named ranges. Create one per category (Stationery etc.) and use =INDIRECT($C6) in the subcategory rule — the dependent drop-down works the same way.",
        "• 名前の定義はデータ > 名前付き範囲で作ります。大分類ごとの名前(事務用品など)を作り、小分類の範囲に =INDIRECT($C6) を使えば連動ドロップダウンがそのまま動きます。"),
    "• '잘못된 데이터 거부'를 켜고 도움말 텍스트에 오류 안내를 적으면 Excel의 오류 메시지와 같은 역할을 합니다. 빈 칸 금지에 해당하는 옵션은 없으므로 검증 열 수식으로 확인하세요.": (
        "• Tick \"Reject input\" and put the guidance in the help text; it plays the part of Excel's error alert. There is no \"ignore blank\" switch, so the check-column formulas catch blanks.",
        "• 「入力を拒否」をオンにしてヘルプテキストに案内を書けば、Excel のエラーメッセージと同じ役割になります。空白禁止のオプションはないので、チェック列の数式で確認します。"),
    "• xlsx를 통째로 올리면 데이터 확인·이름이 대부분 유지되지만, 원본이 '지출항목' 같은 이름 대신 빈칸으로 보이면 기준을 '범위에서'로 다시 지정하세요.": (
        "• Uploading the .xlsx keeps most validations and names, but if a source shows blank instead of ExpenseItem, set the criterion back to \"From a range\".",
        "• .xlsx をそのままアップロードすれば入力規則と名前はほぼ残りますが、元の値が「支出項目」などの名前ではなく空に見える場合は、条件を「範囲から」に設定し直してください。"),
    "⑧ 바꿔 보기 — 이 셀들이 입력 칸입니다": ("⑧ Things to try — these are the input cells", "⑧ 変えてみる — ここが入力セルです"),
    "입력 칸": ("Input cells", "入力セル"),
    "이렇게 바꿔 보기": ("Change it to", "こう変えてみる"),
    "기대 결과": ("Expected result", "期待される結果"),
    "2_기본_드롭다운_연동": ("2_Basic_Dropdown", "2_基本ドロップダウン"),
    "C6:C17 (항목) · H6:H17 (공급가액)": ("C6:C17 (item) · H6:H17 (net amount)", "C6:C17(項目)・H6:H17(税抜金額)"),
    "C6을 '식비' → '교통비'로": ("C6 from Food to Transport", "C6 を「食費」→「交通費」に"),
    "D6 코드 E-1001 → E-1002, 계정과목 여비교통비, 부가세율 10% → 0%, 부가세 1,200 → 0원, 합계 13,200 → 12,000원": (
        "D6 code E-1001 → E-1002, account Travel & transport, VAT 10 % → 0 %, VAT 12 → 0, total 132 → 120",
        "D6 コード E-1001 → E-1002、勘定科目 旅費交通費、消費税率 10% → 0%、消費税 1,200 → 0 円、合計 13,200 → 12,000 円"),
    "16~17행 예비 줄": ("Spare rows 16–17", "16〜17 行目の予備行"),
    "C16에 '경조사', H16에 50000 입력": ("Type Gifts & events in C16 and 50000 in H16", "C16 に「慶弔」、H16 に 50000 を入力"),
    "D16 E-1007 · E16 접대비 · F16 세금계산서 · G16 10% · I16 5,000원 · J16 55,000원이 자동으로 채워집니다": (
        "D16 E-1007 · E16 Entertainment · F16 Tax invoice · G16 10 % · I16 50 · J16 550 fill themselves in",
        "D16 E-1007・E16 接待交際費・F16 請求書・G16 10%・I16 5,000 円・J16 55,000 円が自動で入ります"),
    "3_종속_드롭다운": ("3_Dependent_Dropdown", "3_連動ドロップダウン"),
    "C6 (대분류)": ("C6 (category)", "C6(大分類)"),
    "D6의 드롭다운을 연 상태에서 C6을 '사무용품' → '전산장비'로": (
        "With the D6 drop-down open, change C6 from Office supplies to IT equipment",
        "D6 のドロップダウンを開いたまま C6 を「事務用品」→「情報機器」に"),
    "D6 목록이 필기구·용지·봉투… 4개에서 모니터·주변기기·케이블·어댑터… 4개로 바뀝니다. D6 값(필기구)이 목록에 없으면 I6이 '대분류와 불일치'로 바뀝니다": (
        "The D6 list switches from the four stationery subcategories to monitors, cables, storage and software. If D6 still holds a stationery value, I6 turns into \"Category mismatch\".",
        "D6 のリストが筆記具・用紙・封筒… の 4 つから、モニター・ケーブル・ストレージ・ソフトウェアの 4 つに変わります。D6 の値(筆記具)がリストにないと I6 が「大分類と不一致」になります"),
    "4_입력폼_실전": ("4_Input_Form", "4_入力フォーム"),
    "A16:H17 (빈 입력 줄)": ("A16:H17 (blank input rows)", "A16:H17(空の入力行)"),
    "A16에 REQ-002를 입력": ("Type REQ-002 in A16", "A16 に REQ-002 を入力"),
    "저장 번호 중복! 오류 제목 '이미 있는 신청번호입니다'가 뜨고 입력이 막힙니다. 붙여넣기로 중복이 들어오면 I열이 '신청번호 중복'으로 표시됩니다": (
        "Duplicate ID — the title \"This request ID already exists\" appears and the entry is blocked. If a duplicate arrives by paste, column I shows \"Duplicate request ID\".",
        "番号の重複 — タイトル「すでにある申請番号です」が出て入力がブロックされます。貼り付けで重複が入った場合は I 列が「申請番号の重複」になります"),
    "E6 (품목)": ("E6 (item)", "E6(品目)"),
    "E6을 'a' 한 글자로 바꾸기": ("Change E6 to the single letter \"a\"", "E6 を 1 文字の「a」に変える"),
    "오류 제목 '품목을 입력하세요'가 뜨고 막힙니다(공백을 뺀 2글자 이상)": (
        "The title \"Enter an item\" appears and the entry is blocked (2 characters after trimming)",
        "タイトル「品目を入力してください」が出てブロックされます(空白を除いて 2 文字以上)"),
    "F6 (수량)": ("F6 (quantity)", "F6(数量)"),
    "F6에 0 또는 1.5 입력": ("Type 0 or 1.5 in F6", "F6 に 0 または 1.5 を入力"),
    "오류 제목 '수량은 1~99'가 뜨고 막힙니다(1~99 정수만)": (
        "The title \"Quantity 1–99\" appears and the entry is blocked (whole numbers 1–99 only)",
        "タイトル「数量は 1〜99」が出てブロックされます(1〜99 の整数のみ)"),
    "⑨ 자주 묻는 질문 (FAQ)": ("⑨ Frequently asked questions", "⑨ よくある質問(FAQ)"),
    "Q1. 드롭다운 화살표가 안 보이는데요?": ("Q1. The drop-down arrow is missing.", "Q1. ドロップダウンの矢印が出ません。"),
    "A. 데이터 > 데이터 유효성 검사 > 설정에서 허용이 '목록'인지, '드롭다운 표시'가 체크되어 있는지 확인하세요. 범위가 일부만 잡혀 있거나 시트가 보호되어 있어도 화살표가 안 보입니다.": (
        "A. In Data > Data Validation > Settings check that Allow is List and \"In-cell dropdown\" is ticked. A partially selected range or a protected sheet also hides the arrow.",
        "A. データ > データの入力規則 > 設定で、入力値の種類が「リスト」か、「ドロップダウン リストから選択」にチェックがあるか確認してください。範囲の一部だけを選んでいたり、シートが保護されている場合も矢印は出ません。"),
    "Q2. 목록 밖의 값을 입력했는데 그냥 들어가요.": ("Q2. I typed a value that is not in the list and it was accepted.",
                                                    "Q2. リストにない値を入力したのに入ってしまいます。"),
    "A. 유효성 검사 창의 '잘못된 데이터 입력 시' 탭에서 스타일이 '중지'인지, '잘못된 데이터 입력 시' 오류 상자를 표시가 체크되어 있는지 보세요. 다른 시트에서 복사해 붙여넣은 값에는 유효성 검사가 적용되지 않으므로 검증 열(4번 시트 I열)로 한 번 더 확인합니다.": (
        "A. On the Error Alert tab check that the style is Stop and \"Show error alert\" is ticked. Values pasted from another sheet bypass validation, which is why sheet 4 keeps a check column (column I).",
        "A. 入力規則の「エラー メッセージ」タブでスタイルが「停止」か、「エラー メッセージを表示する」にチェックがあるか確認してください。他のシートから貼り付けた値には入力規則が効かないため、シート 4 の I 列(チェック列)で再確認します。"),
    "Q3. 종속 드롭다운에서 D열을 눌렀는데 목록이 안 열려요.": ("Q3. I click a cell in column D but the dependent list will not open.",
                                                             "Q3. 連動ドロップダウンで D 列を選んでもリストが開きません。"),
    "A. 먼저 C열 대분류를 고르세요. =INDIRECT($C6)는 C6 값과 이름이 똑같은 이름 정의를 찾습니다. 이름 정의 이름(사무용품 등)과 대분류 글자가 한 글자라도 다르면(띄어쓰기 포함) 찾지 못합니다.": (
        "A. Choose the category in column C first. =INDIRECT($C6) looks for a defined name identical to the C6 value; if the name and the category word differ at all (spaces included) it finds nothing.",
        "A. まず C 列の大分類を選んでください。=INDIRECT($C6) は C6 の値とまったく同じ名前の定義を探します。名前(事務用品など)と大分類の文字が 1 文字でも違う(空白を含む)と見つかりません。"),
    "Q4. 이름 정의를 엑셀에서 어떻게 만드나요?": ("Q4. How do I create a defined name in Excel?", "Q4. Excel で名前の定義はどう作りますか。"),
    "A. 목록이 될 셀 범위(예: B26:E26 또는 B27:B30)를 선택하고 수식 > 이름 정의 > 이름 칸에 '사무용품'처럼 대분류 글자 그대로 입력합니다. 수식 > 이름 관리자에서 나중에 범위를 고칠 수 있습니다.": (
        "A. Select the cells that hold the list (B26:E26 or B27:B30), then Formulas > Define Name and type the category word (OfficeSupplies) into the Name box. Formulas > Name Manager lets you fix the range later.",
        "A. リストになるセル範囲(例: B26:E26 または B27:B30)を選び、数式 > 名前の定義 > 名前の欄に大分類の文字そのまま(事務用品)を入力します。範囲は後から数式 > 名前の管理で直せます。"),
    "Q5. Excel 2019 이하에서 XLOOKUP 수식이 #NAME?으로 나와요.": ("Q5. XLOOKUP shows #NAME? in Excel 2019 or older.",
                                                                  "Q5. Excel 2019 以前で XLOOKUP が #NAME? になります。"),
    "A. XLOOKUP은 Excel 365·2021부터 있습니다. D~G열 수식을 ⑥의 VLOOKUP 호환 수식(=IF($C6=\"\",\"\",VLOOKUP($C6,지출표,2,FALSE)))으로 바꾸면 Excel 2007 이상에서도 동작합니다(2=코드, 3=계정과목, 4=부가세율, 5=증빙).": (
        "A. XLOOKUP arrived with Excel 365/2021. Swap the D–G formulas for the VLOOKUP versions in ⑥ (=IF($C6=\"\",\"\",VLOOKUP($C6,ExpenseTable,2,FALSE))) and they run in Excel 2007 and later (2 = code, 3 = account, 4 = VAT rate, 5 = evidence).",
        "A. XLOOKUP は Excel 365・2021 以降です。D〜G 列の数式を ⑥ の VLOOKUP 互換数式(=IF($C6=\"\",\"\",VLOOKUP($C6,支出表,2,FALSE)))に変えれば Excel 2007 以降でも動きます(2=コード、3=勘定科目、4=消費税率、5=証憑)。"),
    "Q6. 매크로가 필요한가요?": ("Q6. Do I need a macro?", "Q6. マクロは必要ですか。"),
    "A. 아니요. 모든 기능이 데이터 유효성 검사·이름 정의·일반 수식·조건부 서식만으로 동작합니다. .xlsx 하나, 매크로 없음.": (
        "A. No. Everything runs on data validation, defined names, ordinary formulas and conditional formatting. One .xlsx, no macros.",
        "A. いいえ。すべてデータの入力規則・名前の定義・通常の数式・条件付き書式だけで動きます。.xlsx 1 つ、マクロなし。"),
    "SheetLab · 엑셀 드롭다운 목록 + 선택값 연동 실전 3종 무료 예제 v1.0 · 2027-01-01 · 100% 가상 예시 데이터": (
        "SheetLab · Drop-down lists and linked values — free practice workbook v1.0 · 2027-01-01 · 100 % fictional sample data",
        "SheetLab · ドロップダウン リストと連動の実践 無料練習用ブック v1.0 · 2027-01-01 · 100% 架空のサンプルデータ"),

    # ================= sheet 2 =================
    "① 기본 드롭다운 + 코드 자동 연동 — 지출 결의 대장 (가상)": (
        "① Basic drop-down with automatic codes — expense ledger (fictional)",
        "① 基本のドロップダウンとコード自動入力 — 支出決裁台帳(架空)"),
    "C열 항목을 드롭다운에서 고르면 D~G열 코드·계정과목·증빙·부가세율이 XLOOKUP으로 자동 입력되고, H열 공급가액만 넣으면 부가세·합계가 계산됩니다": (
        "Pick an item in the column C drop-down and D–G (code, account, evidence, VAT rate) fill themselves with XLOOKUP; type the net amount in H and VAT and total are calculated",
        "C 列の項目をドロップダウンで選ぶと D〜G 列(コード・勘定科目・証憑・消費税率)が XLOOKUP で自動入力され、H 列に税抜金額を入れるだけで消費税と合計が計算されます"),
    "핵심 수식  D6 =IF($C6=\"\",\"\",XLOOKUP($C6,지출항목,지출코드,\"\",0))   ·   I6 =IF(OR($H6=\"\",$G6=\"\"),\"\",ROUND($H6*$G6,0))   ·   드롭다운 C6:C17 원본 = 이름 정의 지출항목": (
        "Key formulas  D6 =IF($C6=\"\",\"\",XLOOKUP($C6,ExpenseItem,ExpenseCode,\"\",0))   ·   I6 =IF(OR($H6=\"\",$G6=\"\"),\"\",ROUND($H6*$G6,0))   ·   drop-down C6:C17 source = the defined name ExpenseItem",
        "要点の数式  D6 =IF($C6=\"\",\"\",XLOOKUP($C6,支出項目,支出コード,\"\",0))   ·   I6 =IF(OR($H6=\"\",$G6=\"\"),\"\",ROUND($H6*$G6,0))   ·   ドロップダウン C6:C17 の元の値 = 名前の定義 支出項目"),
    "번호": ("#", "No."),
    "사용일": ("Date", "使用日"),
    "항목": ("Item", "項目"),
    "코드": ("Code", "コード"),
    "계정과목": ("Account", "勘定科目"),
    "증빙": ("Evidence", "証憑"),
    "부가세율": ("VAT rate", "消費税率"),
    "공급가액": ("Net", "税抜金額"),
    "부가세": ("VAT", "消費税"),
    "합계": ("Total", "合計"),
    "합계 (10건 + 예비 2행 자동 포함)": ("Total (10 rows + the 2 spare rows)", "合計(10 件 + 予備 2 行を含む)"),
    "파란 칸 C6:C17(항목 · 드롭다운) · H6:H17(공급가액) = 입력 칸   ·   회색 칸 D:G·I:J = 수식   ·   16~17행은 비어 있어도 수식이 미리 들어 있어 C열에 항목을 고르면 바로 계산됩니다.": (
        "Blue cells C6:C17 (item drop-down) and H6:H17 (net amount) are inputs  ·  grey cells D:G and I:J are formulas  ·  rows 16–17 carry formulas too, so picking an item in C calculates at once.",
        "青いセル C6:C17(項目ドロップダウン)・H6:H17(税抜金額)が入力セル  ·  灰色のセル D:G・I:J は数式  ·  16〜17 行目は空でも数式が入っているので、C 列で項目を選べばすぐ計算されます。"),

    # ================= sheet 3 =================
    "② 종속(연동) 드롭다운 — 대분류를 고르면 소분류 목록이 그에 맞게 바뀝니다 (가상)": (
        "② Dependent drop-down — pick a category and the subcategory list follows (fictional)",
        "② 連動ドロップダウン — 大分類を選ぶと小分類のリストが切り替わります(架空)"),
    "C열 대분류를 고르면 D열 드롭다운이 =INDIRECT($C6)로 그 대분류의 소분류만 보여 줍니다 · I열은 대분류와 소분류가 어긋났는지 자동으로 확인합니다": (
        "Choose a category in C and the D drop-down shows only that category's subcategories via =INDIRECT($C6) · column I checks whether the pair matches",
        "C 列の大分類を選ぶと D 列のドロップダウンが =INDIRECT($C6) でその大分類の小分類だけを表示・I 列は大分類と小分類が合っているかを自動で確認"),
    "핵심 수식  D열 데이터 유효성 검사 =INDIRECT($C6)   ·   I6 =IF(OR($C6=\"\",$D6=\"\"),\"\",IFERROR(IF(COUNTIF(INDIRECT($C6),$D6)=0,\"대분류와 불일치\",\"일치\"),\"대분류 확인\"))   ·   이름 정의: 대분류목록 · 사무용품 · 전산장비 · 복리후생 · 시설관리": (
        "Key formulas  column D validation =INDIRECT($C6)   ·   I6 =IF(OR($C6=\"\",$D6=\"\"),\"\",IFERROR(IF(COUNTIF(INDIRECT($C6),$D6)=0,\"Category mismatch\",\"Match\"),\"Check category\"))   ·   defined names: CategoryList · Stationery · IT · Benefits · Facilities",
        "要点の数式  D 列の入力規則 =INDIRECT($C6)   ·   I6 =IF(OR($C6=\"\",$D6=\"\"),\"\",IFERROR(IF(COUNTIF(INDIRECT($C6),$D6)=0,\"大分類と不一致\",\"一致\"),\"大分類を確認\"))   ·   名前の定義: 大分類一覧・事務用品・情報機器・福利厚生・施設管理"),
    "신청일": ("Request date", "申請日"),
    "대분류": ("Category", "大分類"),
    "소분류": ("Subcategory", "小分類"),
    "품명": ("Item", "品名"),
    "수량": ("Qty", "数量"),
    "단가": ("Unit price", "単価"),
    "금액": ("Amount", "金額"),
    "확인": ("Check", "チェック"),
    "합계 금액 (10건 + 예비 2행 자동 포함)": ("Total amount (10 rows + the 2 spare rows)", "合計金額(10 件 + 予備 2 行を含む)"),
    "파란 칸 C6:G17 = 입력 칸   ·   C열 대분류(드롭다운 =대분류목록) → D열 소분류(드롭다운 =INDIRECT($C6))   ·   I열 확인은 4편 조건부 서식으로 일치=초록 / 불일치=빨강입니다.": (
        "Blue cells C6:G17 are inputs  ·  column C category (drop-down =CategoryList) → column D subcategory (drop-down =INDIRECT($C6))  ·  the column I check is coloured by guide #4's conditional formatting: match = green, mismatch = red.",
        "青いセル C6:G17 が入力セル  ·  C 列の大分類(ドロップダウン =大分類一覧)→ D 列の小分類(ドロップダウン =INDIRECT($C6))  ·  I 列のチェックは第 4 回の条件付き書式で一致=緑/不一致=赤。"),

    # ================= sheet 4 =================
    "③ 실무 입력 폼 — 비품 구매 신청 (중복·오타·빈 칸을 데이터 유효성 검사로 막습니다) · 가상": (
        "③ A working input form — supply purchase requests (data validation blocks duplicates, typos and blanks) · fictional",
        "③ 実務の入力フォーム — 備品購入申請(重複・入力ミス・空白をデータの入力規則で防ぎます)・架空"),
    "신청번호는 중복 금지 · 신청일은 2026~2027년만 · 대분류→소분류는 종속 드롭다운 · 품목은 2글자 이상 · 수량은 1~99 정수 · 금액은 0보다 큼 · 상태는 목록에서만": (
        "Request IDs must be unique · dates only 2026–2027 · category → subcategory is a dependent drop-down · item names of 2 characters or more · quantities 1–99 as whole numbers · amounts above 0 · statuses from the list only",
        "申請番号は重複禁止・申請日は 2026〜2027 年のみ・大分類→小分類は連動ドロップダウン・品目は 2 文字以上・数量は 1〜99 の整数・金額は 0 より大きい・ステータスはリストからのみ"),
    "검증 열 I6 =IF($A6=\"\",\"\",IF(COUNTIF($A$6:$A$17,$A6)>1,\"신청번호 중복\",IF(OR($B6=\"\",$C6=\"\",$D6=\"\",$E6=\"\",$F6=\"\",$G6=\"\",$H6=\"\"),\"필수 입력 누락\",IF(IFERROR(COUNTIF(INDIRECT($C6),$D6),0)=0,\"대분류·소분류 불일치\",\"정상\"))))": (
        "Check column I6 =IF($A6=\"\",\"\",IF(COUNTIF($A$6:$A$17,$A6)>1,\"Duplicate request ID\",IF(OR($B6=\"\",$C6=\"\",$D6=\"\",$E6=\"\",$F6=\"\",$G6=\"\",$H6=\"\"),\"Missing required field\",IF(IFERROR(COUNTIF(INDIRECT($C6),$D6),0)=0,\"Category mismatch\",\"OK\"))))",
        "チェック列 I6 =IF($A6=\"\",\"\",IF(COUNTIF($A$6:$A$17,$A6)>1,\"申請番号の重複\",IF(OR($B6=\"\",$C6=\"\",$D6=\"\",$E6=\"\",$F6=\"\",$G6=\"\",$H6=\"\"),\"必須項目の未入力\",IF(IFERROR(COUNTIF(INDIRECT($C6),$D6),0)=0,\"大分類・小分類の不一致\",\"正常\"))))"),
    "신청번호": ("Request ID", "申請番号"),
    "신청일": ("Request date", "申請日"),
    "대분류": ("Category", "大分類"),
    "소분류": ("Subcategory", "小分類"),
    "품목": ("Item", "品目"),
    "수량": ("Qty", "数量"),
    "예상금액": ("Est. amount", "予定金額"),
    "상태": ("Status", "ステータス"),
    "검증": ("Check", "チェック"),
    "요약": ("Summary", "まとめ"),
    "예상금액 합계": ("Total estimate", "予定金額の合計"),
    "접수·검토 중": ("Received + in review", "受付・検討中"),
    "건": ("rows", "件"),
    "파란 칸 A6:H17 = 입력 칸(모두 데이터 유효성 검사가 걸려 있음)   ·   회색 칸 I6:I17 = 검증 수식   ·   16~17행은 빈 입력 줄입니다. 붙여넣기에는 유효성 검사가 걸리지 않으므로 I열 검증과 조건부 서식이 한 번 더 잡아 줍니다.": (
        "Blue cells A6:H17 are inputs (all guarded by data validation)  ·  grey cells I6:I17 hold the check formula  ·  rows 16–17 are blank input rows. Paste bypasses validation, so the check column and conditional formatting catch it again.",
        "青いセル A6:H17 が入力セル(すべてデータの入力規則あり)  ·  灰色のセル I6:I17 はチェックの数式  ·  16〜17 行目は空の入力行です。貼り付けには入力規則が効かないため、I 列のチェックと条件付き書式でもう一度拾います。"),

    # ================= sheet 5 =================
    "기준 데이터 — 드롭다운 목록 원본 (여기를 고치면 드롭다운과 수식이 바로 따라옵니다)": (
        "Reference data — the drop-down sources (edit here and the drop-downs and formulas follow)",
        "基準データ — ドロップダウンの元データ(ここを直すとドロップダウンと数式がすぐ追従します)"),
    "표 A 지출 항목 코드표 8개  ·  표 B 신청 상태 5개  ·  표 C 대분류별 소분류 4×4  ·  이름 정의 12개  ·  100% 가상 데이터": (
        "Table A: 8 expense codes  ·  Table B: 5 statuses  ·  Table C: 4×4 category → subcategory  ·  12 defined names  ·  100 % fictional data",
        "表 A 支出コード 8 個  ·  表 B ステータス 5 個  ·  表 C 大分類別の小分類 4×4  ·  名前の定義 12 個  ·  100% 架空データ"),
    "표 A. 지출 항목 코드표 — 2_기본_드롭다운_연동의 드롭다운 원본 · 이름 정의 지출항목 · 지출코드 · 지출계정 · 지출증빙 · 지출세율 · 지출표": (
        "Table A. Expense code table — source for the 2_Basic_Dropdown drop-down · defined names ExpenseItem · ExpenseCode · ExpenseAccount · ExpenseEvidence · ExpenseRate · ExpenseTable",
        "表 A. 支出項目コード表 — 2_基本ドロップダウンのドロップダウンの元データ・名前の定義 支出項目・支出コード・支出勘定・支出証憑・消費税率・支出表"),
    "부가세율": ("VAT rate", "消費税率"),
    "기본 증빙": ("Default evidence", "既定の証憑"),
    "담당 승인": ("Approver", "承認者"),
    "표 B. 신청 상태 목록 — 4_입력폼_실전의 상태 드롭다운 (이름 정의 상태목록)": (
        "Table B. Request statuses — the status drop-down on 4_Input_Form (defined name StatusList)",
        "表 B. 申請ステータス一覧 — 4_入力フォームのステータスドロップダウン(名前の定義 ステータス一覧)"),
    "의미": ("Meaning", "意味"),
    "다음 단계": ("Next step", "次のステップ"),
    "담당자에게 새로 들어온 신청": ("A request that just reached the owner", "担当者に届いた新しい申請"),
    "검토 시작": ("Start reviewing", "確認を開始"),
    "예산·재고를 확인하는 중": ("Budget and stock being checked", "予算・在庫を確認中"),
    "승인 또는 반려": ("Approve or reject", "承認または差戻し"),
    "구매 진행이 확정됨": ("Purchase confirmed", "購入が確定"),
    "발주 · 입고": ("Order · receive", "発注・入荷"),
    "예산 초과·중복 등으로 반려": ("Rejected (over budget, duplicate…)", "予算超過・重複などで差戻し"),
    "신청자에게 안내": ("Tell the requester", "申請者に連絡"),
    "구매·지급까지 끝남": ("Purchased and paid", "購入・支払いまで完了"),
    "지출 결의 마감": ("Close the expense", "支出決裁を締める"),
    "표 C. 종속 드롭다운 — 26행 머리글이 대분류 목록, 각 열이 이름 정의(사무용품·전산장비·복리후생·시설관리)가 됩니다 (이름 정의 대분류목록 = B26:E26)": (
        "Table C. Dependent drop-down — the row 26 headers form the category list and each column becomes a defined name (Stationery · IT · Benefits · Facilities); defined name CategoryList = B26:E26",
        "表 C. 連動ドロップダウン — 26 行目の見出しが大分類のリストになり、各列が名前の定義(事務用品・情報機器・福利厚生・施設管理)になります(名前の定義 大分類一覧 = B26:E26)"),
    "대분류 →": ("Category →", "大分類 →"),
    "소분류 개수": ("Subcategory count", "小分類の数"),
    "이름 정의 규칙: 대분류 이름(사무용품·전산장비·복리후생·시설관리)을 그대로 이름 정의로 만들면 D열의 =INDIRECT($C6)가 고른 대분류의 목록을 찾아옵니다. 표 A의 항목(B7:B14)을 고치면 2_기본_드롭다운_연동의 드롭다운과 XLOOKUP 결과가 즉시 바뀝니다.": (
        "Naming rule: make each category word a defined name (Stationery · IT · Benefits · Facilities) and column D's =INDIRECT($C6) finds the list of the selected category. Rename an item in table A (B7:B14) and the drop-down and XLOOKUP results on 2_Basic_Dropdown change at once.",
        "名前の定義のルール: 大分類の文字(事務用品・情報機器・福利厚生・施設管理)をそのまま名前の定義にすると、D 列の =INDIRECT($C6) が選んだ大分類のリストを見つけます。表 A の項目(B7:B14)を直すと、2_基本ドロップダウンのドロップダウンと XLOOKUP の結果がすぐ変わります。"),
    "표 A의 A7 '식비'를 '식대'로 바꾸면 2번 시트 드롭다운과 수식이 바로 따라 바뀝니다": (
        "Rename A7 in table A from Food to Meals and sheet 2's drop-down and formulas follow at once",
        "表 A の A7「食費」を「食事代」に変えると、シート 2 のドロップダウンと数式がすぐ追従します"),
}

# items / categories / accounts / evidence / approvers / statuses as data cells
for _ko, _en, _ja in EXPENSE_ITEMS + ACCOUNTS + EVIDENCE + APPROVER + STATUSES + ITEMS:
    TEXT[_ko] = (_en, _ja)
for _ko, _en, _ja, _subs in CATEGORIES:
    TEXT[_ko] = (_en, _ja)
    for _k, _e, _j in _subs:
        TEXT[_k] = (_e, _j)
for _ko, (_en, _ja) in NAMES.items():
    TEXT.setdefault(_ko, (_en, _ja))

dv_received = " · ".join(["Received", "In review", "Approved", "Rejected", "Completed"])
TEXT.update({
    # sheet names that also appear as cell text
    "5_기준데이터": ("5_Reference_Data", "5_基準データ"),
    # ---- data-validation texts (sheet 2) ----
    "목록에서 고르세요": ("Pick from the list", "リストから選んでください"),
    "항목은 목록에 있는 값만 입력할 수 있습니다.": ("Only items that are in the list can be entered.",
                                             "項目はリストにある値のみ入力できます。"),
    "지출 항목": ("Expense item", "支出項目"),
    "목록에서 고르세요. 목록은 5_기준데이터 A7:A14를 고치면 바로 바뀝니다.": (
        "Pick from the list. The list changes the moment you edit 5_Reference_Data A7:A14.",
        "リストから選んでください。リストは 5_基準データ A7:A14 を直せばすぐ変わります。"),
    # ---- sheet 3 ----
    "사무용품 · 전산장비 · 복리후생 · 시설관리 중 하나만 입력할 수 있습니다.": (
        "Only Stationery, IT, Benefits or Facilities can be entered.",
        "事務用品・情報機器・福利厚生・施設管理 のいずれか 1 つだけ入力できます。"),
    "대분류를 고르면 D열 소분류 목록이 그에 맞게 바뀝니다.": (
        "Pick a category and the subcategory list in column D follows it.",
        "大分類を選ぶと D 列の小分類リストがそれに合わせて変わります。"),
    "먼저 대분류를 고르세요": ("Choose a category first", "先に大分類を選んでください"),
    "소분류는 C열 대분류를 고른 뒤 그 목록에서 선택하세요.": (
        "Pick the category in column C first, then choose from that list.",
        "先に C 列の大分類を選び、そのリストから選んでください。"),
    "선택한 대분류(사무용품 등)의 소분류만 목록에 나옵니다.": (
        "Only the subcategories of the selected category (Stationery etc.) appear.",
        "選んだ大分類(事務用品など)の小分類だけがリストに出ます。"),
    # ---- sheet 4 ----
    "이미 있는 신청번호입니다": ("This request ID already exists", "すでにある申請番号です"),
    "신청번호는 한 번만 등록할 수 있습니다. 새 번호(REQ-011 등)를 입력하세요.": (
        "A request ID can be registered only once. Enter a new one such as REQ-011.",
        "申請番号は 1 回だけ登録できます。REQ-011 のような新しい番号を入力してください。"),
    "REQ-011 형식으로 한 번만 입력하세요(중복 금지).": (
        "Enter a REQ-011 style ID once (no duplicates).",
        "REQ-011 の形式で 1 回だけ入力してください(重複禁止)。"),
    "날짜를 확인하세요": ("Check the date", "日付を確認してください"),
    "2026-01-01 ~ 2027-12-31 사이의 날짜만 입력할 수 있습니다.": (
        "Only dates between 2026-01-01 and 2027-12-31 are accepted.",
        "2026-01-01 〜 2027-12-31 の間の日付だけ入力できます。"),
    "예: 2026-12-30 (날짜 형식).": ("For example 2026-12-30 (a real date).", "例: 2026-12-30(日付の形式)。"),
    "대분류를 고르세요": ("Choose a category", "大分類を選んでください"),
    "사무용품 · 전산장비 · 복리후생 · 시설관리 중에서 고르세요.": (
        "Choose Stationery, IT, Benefits or Facilities.",
        "事務用品・情報機器・福利厚生・施設管理 から選んでください。"),
    "먼저 대분류를 고르세요.": ("Pick the category first.", "先に大分類を選んでください。"),
    "C열 대분류에 맞는 소분류만 나옵니다.": ("Only subcategories of the category in column C appear.",
                                        "C 列の大分類に合う小分類だけが出ます。"),
    "품목을 입력하세요": ("Enter an item", "品目を入力してください"),
    "품목은 빈칸 없이 2글자 이상 입력하세요.": ("Enter at least 2 characters, blanks removed.",
                                          "空白を除いて 2 文字以上で入力してください。"),
    "예: 젤펜 0.5 (12자루)": ("For example Gel pen 0.5 (12-pack)", "例: ジェルペン 0.5(12 本入)"),
    "수량은 1~99": ("Quantity 1–99", "数量は 1〜99"),
    "수량은 1에서 99 사이의 정수로 입력하세요.": ("Enter a whole number between 1 and 99.",
                                          "1 から 99 までの整数で入力してください。"),
    "1~99 정수": ("Whole number 1–99", "1〜99 の整数"),
    "금액을 확인하세요": ("Check the amount", "金額を確認してください"),
    "예상금액은 0보다 큰 숫자로 입력하세요(원 단위).": (
        "Enter an estimated amount greater than 0 (whole currency units).",
        "予定金額は 0 より大きい数値で入力してください(円単位)。"),
    "원 단위 숫자 (예: 14400)": ("A number in dollars (for example 144)",
                            "通貨単位の数値(例: 14400)"),
    "상태를 고르세요": ("Choose a status", "ステータスを選んでください"),
    "접수 · 검토 중 · 승인 · 반려 · 완료 중 하나만 입력할 수 있습니다.": (
        "Only Received, In review, Approved, Rejected or Completed can be entered.",
        "受付・検討中・承認・差戻し・完了 のいずれか 1 つだけ入力できます。"),
    "접수 · 검토 중 · 승인 · 반려 · 완료": (dv_received,
                                "受付・検討中・承認・差戻し・完了"),
})

SUMMARY_FORMULAS = {
    "en": {
        "B19": '="Requests "&COUNTA($A$6:$A$17)&" · OK "&COUNTIF($I$6:$I$17,"OK")&" · needs attention "'
               '&(COUNTIF($I$6:$I$17,"Duplicate request ID")+COUNTIF($I$6:$I$17,"Missing required field")'
               '+COUNTIF($I$6:$I$17,"Category mismatch"))',
    },
    "ja": {
        "B19": '="申請 "&COUNTA($A$6:$A$17)&"件 · チェック正常 "&COUNTIF($I$6:$I$17,"正常")&"件 · 要確認 "'
               '&(COUNTIF($I$6:$I$17,"申請番号の重複")+COUNTIF($I$6:$I$17,"必須項目の未入力")'
               '+COUNTIF($I$6:$I$17,"大分類・小分類の不一致"))&"件"',
    },
}

# numbers that change per language: (sheet, column, row range, divisor)
MONEY_COLUMNS = {
    "2_기본_드롭다운_연동": ["H"],          # net amounts rows 6..15
    "3_종속_드롭다운": ["E", "G"],          # amount and unit price rows 6..15
    "4_입력폼_실전": ["G"],                 # estimated amount rows 6..15
}
DIVISOR = {"en": 100, "ja": 1}
MONEY_FMT = {"en": "$#,##0", "ja": '#,##0"円"'}
DATE_ROWS = ["2_기본_드롭다운_연동", "3_종속_드롭다운", "4_입력폼_실전"]

PROPS = {
    "en": dict(title="Drop-down lists and linked values in practice (3 patterns) — practice workbook",
               subject="SheetLab guide #5 practice workbook (English)",
               keywords="Excel, data validation, drop-down list, dependent drop-down, INDIRECT, XLOOKUP, defined names",
               description="SheetLab guide #5 free practice workbook, English edition. 100 % fictional data, no macros.",
               category="Excel template"),
    "ja": dict(title="ドロップダウン リストと連動の実践 3 パターン — 練習用ワークブック",
               subject="SheetLab 第 5 回 練習用ワークブック(日本語版)",
               keywords="Excel, データの入力規則, ドロップダウン, 連動, INDIRECT, XLOOKUP, 名前の定義",
               description="SheetLab 第 5 回の無料練習用ワークブック日本語版。100% 架空データ、マクロなし。",
               category="Excel template"),
}


EXTRA_TEXT = {"en": {}, "ja": {}}


def build(lang):
    idx = 0 if lang == "en" else 1
    text = {ko: pair[idx] for ko, pair in TEXT.items()}
    text.update(EXTRA_TEXT[lang])
    names = {ko: pair[idx] for ko, pair in NAMES.items()}
    forms = {}
    # formula literals translated through the same name + text tables
    for key, val in {
        "신청번호 중복": V_DUP, "필수 입력 누락": V_MISSING, "대분류·소분류 불일치": V_MISMATCH_FORM,
        "정상": V_OK_FORM, "일치": V_MATCH, "대분류와 불일치": V_MISMATCH, "대분류 확인": V_CHECKCAT,
        "접수": ("Received", "受付"), "검토 중": ("In review", "検討中"),
    }.items():
        forms[key] = val[idx]
    div = DIVISOR[lang]
    numeric = {}
    if div != 1:
        for sheet, cols in MONEY_COLUMNS.items():
            cells = {}
            for col in cols:
                for rr in range(6, 16):
                    cells[f"{col}{rr}"] = None  # filled by the localizer from the original value
            numeric[sheet] = cells
    return {
        "sheets": {ko: pair[idx] for ko, pair in SHEETS.items()},
        "names": names,
        "text": text,
        "formulas": forms,
        "summary_formulas": {"4_입력폼_실전": SUMMARY_FORMULAS[lang]},
        "won_fmt": MONEY_FMT[lang],
        "numeric": numeric,
        "divide": {sheet: {col: div for col in cols} for sheet, cols in MONEY_COLUMNS.items()},
        "props": PROPS[lang],
        "divisor": div,
    }


LANG = {"en": build("en"), "ja": build("ja")}

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Localization tables for the guide #4 practice workbook (conditional formatting).

Every Korean string in assets/downloads/conditional-formatting-practice.xlsx is
mapped to its English and Japanese counterpart here.  Used by
scripts/localize_workbooks.py and by the localized verifiers / renderers.

English edition shows the sample budget in US dollars (KRW ÷ 500) and the Japanese
edition in yen (KRW ÷ 10) so the percentages in the article stay exactly the same
(2,560 / 2,404 = 93.9 % and 128,000 / 120,200 = 93.9 %).
"""

SHEETS = {
    "1_사용방법": ("1_How_to_use", "1_使い方"),
    "2_행전체_색칠": ("2_Row_Highlight", "2_行全体の色分け"),
    "3_중복값": ("3_Duplicates", "3_重複値"),
    "4_예산_초과_경고": ("4_Budget_Alert", "4_予算オーバー警告"),
}

STATUS_KO = ["지연", "완료", "진행 중", "보류"]
STATUS = {"지연": ("Delayed", "遅延"), "완료": ("Done", "完了"),
          "진행 중": ("In progress", "進行中"), "보류": ("On hold", "保留")}
PRIORITY = {"높음": ("High", "高"), "보통": ("Medium", "中"), "낮음": ("Low", "低")}
BUDGET_STATUS = {"초과": ("Over", "超過"), "주의": ("Near", "注意"), "정상": ("OK", "正常")}
WHO = {"나": ("Me", "自分"), "가족": ("Family", "家族")}

# ---------------------------------------------------------------- cells
TEXT = {
    # ---------- sheet 1 ----------
    "엑셀 조건부 서식 실전 3종 — 예제 워크북": (
        "Conditional Formatting in Practice (3 patterns) — practice workbook",
        "条件付き書式の実践 3 パターン — 練習用ワークブック"),
    "행 전체 색칠 · 중복값 표시 · 예산 초과 경고 · 시트 4개 · 매크로 없음 · 모든 이름과 금액은 가상 예시": (
        "Whole-row highlight · duplicate values · over-budget alert · 4 sheets · no macros · every name and amount is fictional",
        "行全体の色分け・重複値の表示・予算オーバー警告・シート 4 枚・マクロなし・名前と金額はすべて架空の例"),
    "※ SheetLab 4편 「엑셀 조건부 서식 실전 3종 — 행 전체 색칠·중복값·예산 초과 경고」의 무료 예제 워크북입니다. "
    "이름(하늘·바다·구름 등)·금액·날짜는 모두 가상의 예시이며 실제 인물·계정과 무관합니다. "
    "조건부 서식 규칙은 각 시트에 이미 걸려 있습니다. 파란 칸을 바꾸거나 상태를 '완료'·'지연'으로 바꿔 보며 규칙이 바로 반응하는지 확인하세요.": (
        "Free practice workbook for SheetLab guide #4, \"Conditional Formatting in Practice: whole-row highlight, "
        "duplicates and over-budget alerts\". All names, amounts and dates are fictional and unrelated to any real "
        "person or account. The conditional-formatting rules are already applied on every sheet: change a blue input "
        "cell or switch a status between Done and Delayed and watch the rules react.",
        "SheetLab 第 4 回「条件付き書式の実践 3 パターン — 行全体の色分け・重複値・予算オーバー警告」の無料練習用ワークブックです。"
        "名前・金額・日付はすべて架空の例で、実在の人物・アカウントとは関係ありません。"
        "条件付き書式のルールは各シートにすでに設定されています。青いセルやステータスを「完了」「遅延」に変えて、ルールがすぐ反応することを確認してください。"),
    "① 시트 안내 — 무엇을 배우고, 무엇을 바꿔 보나": (
        "① Sheet guide — what you learn, what to change",
        "① シート案内 — 何を学び、何を変えてみるか"),
    "시트": ("Sheet", "シート"),
    "무엇을 배우나": ("What it teaches", "学べること"),
    "적용 규칙": ("Rules applied", "適用ルール"),
    "바꿔 볼 것": ("Try changing", "変えてみる"),
    "상태(D열)가 '완료'·'진행 중'·'지연'·'보류'이면 A:G 행 전체가 상태별 색으로 칠해집니다": (
        "When the status in column D is Done, In progress, Delayed or On hold, the whole row A:G takes that status colour",
        "D 列のステータスが「完了」「進行中」「遅延」「保留」なら、A:G の行全体がステータスごとの色になります"),
    "4개 · 범위 A6:G17": ("4 rules · range A6:G17", "4 個・範囲 A6:G17"),
    "D6:D17 드롭다운에서 상태를 '완료' → '지연'으로 바꿔 보기": (
        "Change D6:D17 from Done to Delayed in the drop-down",
        "D6:D17 のドロップダウンで「完了」→「遅延」に変えてみる"),
    "신청코드(B열)가 두 번 이상 나오면 행 전체가 노랗게, 두 번째부터는 코드 칸이 빨갛게 칠해집니다": (
        "When an application code (column B) appears more than once, the whole row turns amber and from the second copy on the code cell turns red",
        "申請コード(B 列)が 2 回以上出てくると行全体が黄色、2 回目以降はコードのセルが赤になります"),
    "2개 · 범위 A6:F19, B6:B19": ("2 rules · ranges A6:F19, B6:B19", "2 個・範囲 A6:F19, B6:B19"),
    "B6의 A-1031을 A-1042로 바꿔 중복 만들기": (
        "Change B6 from A-1031 to A-1042 to create a duplicate",
        "B6 の A-1031 を A-1042 に変えて重複を作る"),
    "지출(C열)이 예산(B열)을 넘으면 빨강, 90% 이상이면 노랑, 사용률(E열)엔 데이터 막대": (
        "Spending (C) above budget (B) turns red, 90 % or more turns amber, and the usage rate (E) carries a data bar",
        "支出(C 列)が予算(B 列)を超えると赤、90% 以上で黄色、使用率(E 列)にはデータ バー"),
    "4개 · 범위 A6:F15, E6:E15, A16:F16": (
        "4 rules · ranges A6:F15, E6:E15, A16:F16",
        "4 個・範囲 A6:F15, E6:E15, A16:F16"),
    "C11(취미·문화) 45,000 → 78,000으로 바꿔 초과 만들기": (
        "Change C11 (Hobbies & culture) from 90 to 156 to go over budget",
        "C11(趣味・文化)を 4,500 → 7,800 に変えて超過を作る"),
    "② 조건부 서식 규칙 목록 (정답지 — 각 시트의 '규칙 관리'에서 그대로 확인됩니다)": (
        "② The conditional-formatting rules (answer key — check them in each sheet's Manage Rules)",
        "② 条件付き書式のルール一覧(解答 — 各シートの「ルールの管理」でそのまま確認できます)"),
    "시트 · 우선순위": ("Sheet · priority", "シート・優先順位"),
    "규칙 이름": ("Rule name", "ルール名"),
    "수식 (규칙에 넣는 글자)": ("Formula (what you type in the rule)", "数式(ルールに入れる文字)"),
    "적용 범위 · 서식": ("Applies to · format", "適用範囲・書式"),
    "2_행전체_색칠 · 1": ("2_Row_Highlight · 1", "2_行全体の色分け・1"),
    "지연 → 행 전체 빨강": ("Delayed → whole row red", "遅延 → 行全体が赤"),
    "2_행전체_색칠 · 2": ("2_Row_Highlight · 2", "2_行全体の色分け・2"),
    "완료 → 행 전체 초록": ("Done → whole row green", "完了 → 行全体が緑"),
    "2_행전체_색칠 · 3": ("2_Row_Highlight · 3", "2_行全体の色分け・3"),
    "진행 중 → 행 전체 파랑": ("In progress → whole row blue", "進行中 → 行全体が青"),
    "2_행전체_색칠 · 4": ("2_Row_Highlight · 4", "2_行全体の色分け・4"),
    "보류 → 행 전체 회색": ("On hold → whole row grey", "保留 → 行全体がグレー"),
    "3_중복값 · 1": ("3_Duplicates · 1", "3_重複値・1"),
    "두 번째 중복부터 → 코드 칸 빨강": ("Second copy on → code cell red", "2 回目以降 → コードのセルが赤"),
    "3_중복값 · 2": ("3_Duplicates · 2", "3_重複値・2"),
    "중복 코드 → 행 전체 노랑": ("Duplicated code → whole row amber", "重複コード → 行全体が黄色"),
    "지출 > 예산 → 행 전체 빨강": ("Spending > budget → whole row red", "支出 > 予算 → 行全体が赤"),
    "사용률 90% 이상 → 행 전체 노랑": ("Usage 90 % or more → whole row amber", "使用率 90% 以上 → 行全体が黄色"),
    "사용률 데이터 막대 (수식 없음)": ("Usage data bar (no formula)", "使用率のデータ バー(数式なし)"),
    "4_예산_초과_경고 · 1": ("4_Budget_Alert · 1", "4_予算オーバー警告・1"),
    "4_예산_초과_경고 · 2": ("4_Budget_Alert · 2", "4_予算オーバー警告・2"),
    "4_예산_초과_경고 · 3": ("4_Budget_Alert · 3", "4_予算オーバー警告・3"),
    "4_예산_초과_경고 · 4": ("4_Budget_Alert · 4", "4_予算オーバー警告・4"),
    "합계 90% 이상 → 합계 행 노랑": ("Total 90 % or more → total row amber", "合計 90% 以上 → 合計行が黄色"),
    "③ 내 시트에 직접 규칙 만들기 — 4단계": (
        "③ Build a rule in your own sheet — 4 steps", "③ 自分のシートにルールを作る — 4 ステップ"),
    "단계": ("Step", "ステップ"),
    "할 일": ("What to do", "やること"),
    "어디서 · 무엇을": ("Where · what", "どこで・何を"),
    "확인할 것": ("Check", "確認すること"),
    "1": ("1", "1"),
    "적용 범위 선택": ("Select the range", "適用範囲を選ぶ"),
    "행 전체를 칠할 표 데이터 범위를 고릅니다 (예: A6:G17). 범위의 첫 행이 수식의 첫 행(6행)과 같아야 합니다.": (
        "Select the data range you want to colour row by row (for example A6:G17). The first row of the range must be the row the formula is written for (row 6).",
        "行全体を塗る表のデータ範囲を選びます(例: A6:G17)。範囲の先頭行が数式の行(6 行目)と一致している必要があります。"),
    "범위를 5행부터 잡으면 한 줄씩 밀려 칠해집니다": (
        "Start the range at row 5 and every colour shifts one row down",
        "範囲を 5 行目から取ると 1 行ずつずれて塗られます"),
    "새 규칙 열기": ("Open a new rule", "新しいルールを開く"),
    "홈 > 조건부 서식 > 새 규칙 > '수식을 사용하여 서식을 지정할 셀 결정'": (
        "Home > Conditional Formatting > New Rule > \"Use a formula to determine which cells to format\"",
        "ホーム > 条件付き書式 > 新しいルール > 「数式を使用して、書式設定するセルを決定」"),
    "규칙 종류를 '수식을 사용하여…'로 고릅니다": (
        "Pick the \"Use a formula…\" rule type", "ルールの種類で「数式を使用して…」を選びます"),
    "수식 입력": ("Enter the formula", "数式を入力"),
    "=$D6=\"완료\" — 열은 $로 고정, 행은 숫자만(상대참조). 맨 앞 등호( = )와 영문 큰따옴표를 꼭 넣습니다.": (
        "=$D6=\"Done\" — lock the column with $ and leave the row number relative. Keep the leading equals sign and use plain double quotes.",
        "=$D6=\"完了\" — 列は $ で固定し、行番号は相対参照のままにします。先頭の等号と半角の二重引用符を忘れずに。"),
    "미리 보기로 칠해지는 범위 확인": ("Use the preview to see which cells get coloured", "プレビューで塗られる範囲を確認"),
    "서식 지정 후 확인": ("Set the format and confirm", "書式を設定して OK"),
    "서식 > 채우기에서 색 선택 > 확인. 홈 > 조건부 서식 > 규칙 관리에서 순서·적용 범위를 나중에 고칠 수 있습니다.": (
        "Format > Fill, pick a colour, OK. Home > Conditional Formatting > Manage Rules lets you change the order and the range later.",
        "書式 > 塗りつぶしで色を選び OK。ホーム > 条件付き書式 > ルールの管理で、順序と適用範囲は後から変更できます。"),
    "규칙 관리의 '적용 대상'이 A6:G17인지": (
        "That \"Applies to\" in Manage Rules reads A6:G17", "ルールの管理の「適用先」が A6:G17 になっているか"),
    "④ 상대참조·절대참조 한눈에 — $ 위치가 '범위 안에서 바뀌는 대상'을 정합니다": (
        "④ Relative vs absolute references at a glance — where the $ sits decides what moves inside the range",
        "④ 相対参照・絶対参照の早見表 — $ の位置が「範囲内で動くもの」を決めます"),
    "규칙 수식": ("Rule formula", "ルールの数式"),
    "범위 안에서 바뀌는 것": ("What moves inside the range", "範囲内で動くもの"),
    "결과": ("Result", "結果"),
    "쓰는 곳": ("Use it for", "使いどころ"),
    "=D6=\"완료\"": ("=D6=\"Done\"", "=D6=\"完了\""),
    "행 · 열 모두 이동": ("Both row and column move", "行も列も動く"),
    "셀마다 자기 자리 기준": ("Each cell compares itself", "各セルが自分の位置を基準にする"),
    "그 셀만 색칠 (예: D열 상태 칸만)": (
        "Colour that cell only (for example just the status cell in column D)",
        "そのセルだけを塗る(例: D 列のステータスのセルのみ)"),
    "=$D6=\"완료\"": ("=$D6=\"Done\"", "=$D6=\"完了\""),
    "행만 이동, D열 고정": ("Rows move, column D is locked", "行だけ動き、D 列は固定"),
    "모든 열이 같은 행의 D열을 봄": ("Every column looks at column D of the same row", "すべての列が同じ行の D 列を見る"),
    "행 전체 색칠 (이 글의 기본형)": ("Whole-row colour (the base pattern)", "行全体の色分け(この記事の基本形)"),
    "=D$6=\"완료\"": ("=D$6=\"Done\"", "=D$6=\"完了\""),
    "열만 이동, 6행 고정": ("Columns move, row 6 is locked", "列だけ動き、6 行目は固定"),
    "모든 행이 같은 열의 6행을 봄": ("Every row looks at row 6 of its own column", "すべての行が同じ列の 6 行目を見る"),
    "열 전체 색칠 (머리글 기준)": ("Whole-column colour (header based)", "列全体の色分け(見出し基準)"),
    "=$D$6=\"완료\"": ("=$D$6=\"Done\"", "=$D$6=\"完了\""),
    "아무것도 안 바뀜": ("Nothing moves", "何も動かない"),
    "모든 셀이 D6 하나만 봄": ("Every cell looks at D6 alone", "すべてのセルが D6 だけを見る"),
    "특정 셀 하나와 비교 (기준값 셀)": ("Compare against one fixed cell (a threshold cell)", "特定の 1 セルと比較(基準値セル)"),
    "⑤ Google Sheets에서도 쓰려면": ("⑤ Doing the same in Google Sheets", "⑤ Google スプレッドシートでも使うには"),
    "• 메뉴: 서식 > 조건부 서식 > 조건부 서식 규칙 추가 > '수식이 포함된 셀'에 =$D6=\"완료\" 입력 > 범위에 A6:G17.": (
        "• Menu: Format > Conditional formatting > Add another rule > \"Custom formula is\" =$D6=\"Done\" > range A6:G17.",
        "• メニュー: 表示形式 > 条件付き書式 > 条件付き書式ルールを追加 > 「カスタム数式」に =$D6=\"完了\" > 範囲に A6:G17。"),
    "• COUNTIF·AND·OR·IF 함수는 그대로 동작합니다. 규칙은 위에서 아래로 평가되고, '이 조건이 충족되면 중지' 체크박스로 우선순위를 정합니다.": (
        "• COUNTIF, AND, OR and IF work unchanged. Rules are evaluated top to bottom and the \"Stop if true\" checkbox sets priority.",
        "• COUNTIF・AND・OR・IF はそのまま動きます。ルールは上から順に評価され、「次を満たす場合は停止」で優先順位を決めます。"),
    "• 데이터 막대는 '막대' 탭에서 만들고, 0~100% 고정은 최소 0 · 최대 1(또는 100%)로 설정합니다.": (
        "• Data bars live on the \"Bar\" tab; fix the 0–100 % scale with minimum 0 and maximum 1 (or 100 %).",
        "• データ バーは「バー」タブで作り、0〜100% に固定するには最小 0・最大 1(または 100%)に設定します。"),
    "• Excel 파일을 그대로 올려도 규칙 대부분이 유지되지만, 열 너비·색·드롭다운 표시는 다시 확인하세요.": (
        "• Uploading the .xlsx keeps most rules, but re-check column widths, colours and drop-down arrows.",
        "• .xlsx をそのままアップロードしても多くのルールは残りますが、列幅・色・ドロップダウンの表示は確認してください。"),
    "⑥ 바꿔 보기 — 이 셀들이 입력 칸입니다": (
        "⑥ Things to try — these are the input cells", "⑥ 変えてみる — ここが入力セルです"),
    "입력 칸": ("Input cells", "入力セル"),
    "이렇게 바꿔 보기": ("Change it to", "こう変えてみる"),
    "기대 결과": ("Expected result", "期待される結果"),
    "2_행전체_색칠": ("2_Row_Highlight", "2_行全体の色分け"),
    "D6:D17 (상태) · F6:F17 (우선순위)": ("D6:D17 (status) · F6:F17 (priority)", "D6:D17(ステータス)・F6:F17(優先度)"),
    "D6을 '완료' → '지연'으로": ("D6 from Done to Delayed", "D6 を「完了」→「遅延」に"),
    "1번 행 전체가 초록 → 빨강으로 바뀝니다": (
        "Row 1 flips from green to red", "1 行目全体が緑から赤に変わります"),
    "3_중복값": ("3_Duplicates", "3_重複値"),
    "B6:E17 (청록색 입력 칸)": ("B6:E17 (the teal input cells)", "B6:E17(青緑の入力セル)"),
    "B6의 A-1031을 A-1042로": ("B6 from A-1031 to A-1042", "B6 の A-1031 を A-1042 に"),
    "6번 행이 노랗게, B7이 빨갛게 (A-1042의 첫 자리가 7행 → 6행으로 이동)": (
        "Row 6 turns amber and B7 turns red (the first A-1042 moved from row 7 to row 6)",
        "6 行目が黄色、B7 が赤に(A-1042 の最初の 1 件が 7 行目から 6 行目へ移動)"),
    "4_예산_초과_경고": ("4_Budget_Alert", "4_予算オーバー警告"),
    "B6:C15 (예산·지출)": ("B6:C15 (budget and spending)", "B6:C15(予算・支出)"),
    "취미·문화 행이 노랑 → 빨강 (130%), 전체 사용률은 정상 범위 유지": (
        "The Hobbies & culture row goes amber → red (130 %); the total stays in range",
        "趣味・文化の行が黄 → 赤(130%)、全体の使用率は範囲内のまま"),
    "⑦ 자주 묻는 질문 (FAQ)": ("⑦ Frequently asked questions", "⑦ よくある質問(FAQ)"),
    "Q1. 상태를 '완료'로 바꿨어도 색이 안 바뀌는데요?": (
        "Q1. I set a status to Done but the colour did not change.",
        "Q1. ステータスを「完了」にしたのに色が変わりません。"),
    "A. 규칙 관리에서 적용 범위가 A6:G17인지, 수식의 열 글자가 D인지 확인하세요. 드롭다운 값과 수식 속 글자가 한 글자라도 다르면(예: '진행 중' vs '진행중') 규칙이 켜지지 않습니다.": (
        "A. Check in Manage Rules that the range is A6:G17 and that the formula points at column D. If the drop-down value and the text inside the formula differ by even one character (\"In progress\" vs \"In  progress\") the rule never fires.",
        "A. ルールの管理で適用範囲が A6:G17 か、数式の列が D かを確認してください。ドロップダウンの値と数式内の文字が 1 文字でも違う(例:「進行中」と「進行 中」)とルールは動きません。"),
    "Q2. 파란 입력 칸인데 왜 다른 색으로 보이나요?": (
        "Q2. The cell is a blue input cell — why does it show another colour?",
        "Q2. 青い入力セルなのに別の色で見えるのはなぜですか。"),
    "A. 조건부 서식은 셀에 직접 칠한 배경색·글자색보다 위에 덧씌워집니다. 기준이 되는 입력 칸은 파란색이지만, 규칙이 켜지면 규칙 색이 보입니다.": (
        "A. Conditional formatting is painted over any fill or font colour set directly on the cell. The input cell is blue by default; when a rule fires you see the rule's colour instead.",
        "A. 条件付き書式はセルに直接設定した背景色・文字色の上に重ねて表示されます。入力セルは青ですが、ルールが成立するとルールの色が見えます。"),
    "Q3. 규칙을 한 번에 지우려면?": ("Q3. How do I remove the rules at once?", "Q3. ルールをまとめて消すには?"),
    "A. 홈 > 조건부 서식 > 규칙 지우기 > '선택한 셀의 규칙 지우기' 또는 '전체 시트의 규칙 지우기'. 셀 서식까지 지우는 '서식 지우기'와는 다릅니다.": (
        "A. Home > Conditional Formatting > Clear Rules > \"Clear Rules from Selected Cells\" or \"Clear Rules from Entire Sheet\". That is not the same as Clear Formats, which also drops fills and borders.",
        "A. ホーム > 条件付き書式 > ルールのクリア > 「選択したセルのルールをクリア」または「シート全体のルールをクリア」。セルの書式まで消す「書式のクリア」とは別です。"),
    "Q4. 매크로가 필요한가요?": ("Q4. Do I need a macro?", "Q4. マクロは必要ですか。"),
    "A. 아니요. 규칙은 모두 조건부 서식과 일반 수식(IF·COUNTIF·SUM·TEXT)으로만 동작합니다. .xlsx 하나, 매크로 없음.": (
        "A. No. Every rule is plain conditional formatting plus ordinary formulas (IF, COUNTIF, SUM, TEXT). One .xlsx, no macros.",
        "A. いいえ。ルールはすべて条件付き書式と通常の数式(IF・COUNTIF・SUM・TEXT)だけで動きます。.xlsx 1 つ、マクロなし。"),
    "Q5. Excel 언어가 영어인데 수식이 그대로 되나요?": (
        "Q5. My Excel is in English — do the formulas still work?",
        "Q5. Excel が英語版でも数式はそのまま動きますか。"),
    "A. 함수 이름(COUNTIF·AND)과 인수 구분 기호(쉼표)는 영어 그대로 쓰이고, 비교하는 글자만 셀 값과 같은 언어로 맞추면 됩니다(예: 'Done' 상태면 =$D6=\"Done\").": (
        "A. Function names (COUNTIF, AND) and the comma separator stay in English; only the text you compare has to match the cell value in your own language (this workbook already uses \"Done\").",
        "A. 関数名(COUNTIF・AND)と引数の区切り(カンマ)は英語のまま、比較する文字だけをセルの値と同じ言語に合わせます(このブックは「完了」で統一しています)。"),
    "SheetLab · 엑셀 조건부 서식 실전 3종 무료 예제 v1.0 · 2026-12-28 · 100% 가상 예시 데이터": (
        "SheetLab · Conditional formatting in practice — free practice workbook v1.0 · 2026-12-28 · 100 % fictional sample data",
        "SheetLab · 条件付き書式の実践 無料練習用ブック v1.0 · 2026-12-28 · 100% 架空のサンプルデータ"),

    # ---------- sheet 2 ----------
    "① 조건에 맞는 행 전체 색칠 — 작업 목록": (
        "① Colour the whole row that matches a condition — task list",
        "① 条件に合う行をまるごと色分け — タスク一覧"),
    "상태(D열)를 바꾸면 A:G 행 전체가 상태별 색으로 자동으로 칠해집니다 · 예시 12건은 가상 데이터": (
        "Change the status in column D and the whole row A:G takes that colour · 12 fictional tasks",
        "D 列のステータスを変えると A:G の行全体が自動で色分けされます・12 件は架空データ"),
    "핵심 수식  =$D6=\"완료\"   ·   적용 범위 A6:G17   ·   열은 $로 고정, 행은 상대참조라 6행의 규칙이 7·8…행까지 그대로 내려갑니다.": (
        "Key formula  =$D6=\"Done\"   ·   applies to A6:G17   ·   the column is locked with $, the row stays relative, so row 6's rule carries down to rows 7, 8…",
        "要点の数式  =$D6=\"完了\"   ·   適用範囲 A6:G17   ·   列は $ で固定し行は相対参照なので、6 行目のルールが 7・8…行へそのまま下がります。"),
    "번호": ("#", "No."),
    "할 일": ("Task", "タスク"),
    "담당": ("Owner", "担当"),
    "상태": ("Status", "ステータス"),
    "마감일": ("Due", "期限"),
    "우선순위": ("Priority", "優先度"),
    "메모": ("Note", "メモ"),
    "연말정산 서류 정리": ("Year-end tax paperwork", "年末調整の書類整理"),
    "나": ("Me", "自分"),
    "간소화 자료 출력": ("Print the tax statement", "控除証明の印刷"),
    "12월 카드값 정산": ("Check the December card bill", "12 月のカード請求の確認"),
    "카드 3사 합산": ("Add up three cards", "カード 3 社を合算"),
    "연금저축 추가 납입": ("Top up the pension account", "年金貯蓄の追加積立"),
    "연 900만원 한도 확인": ("Check the annual cap", "年間上限の確認"),
    "방 전등 교체": ("Replace the room light", "部屋の照明を交換"),
    "가족": ("Family", "家族"),
    "LED 8W": ("LED 8 W", "LED 8W"),
    "1월 예산표 만들기": ("Build the January budget", "1 月の予算表を作る"),
    "4편 예제 복사": ("Copy the guide #4 sheet", "第 4 回のシートを複製"),
    "정기 건강검진 예약": ("Book the annual health check", "定期健康診断の予約"),
    "전화 예약": ("Call for an appointment", "電話で予約"),
    "부모님 생신 선물 주문": ("Order a parent's birthday gift", "親の誕生日プレゼントを注文"),
    "배송 확인": ("Track the delivery", "配送を確認"),
    "중고 거래 글 올리기": ("Post a second-hand listing", "中古品を出品する"),
    "사진 3장": ("Three photos", "写真 3 枚"),
    "구독 서비스 정리": ("Prune subscriptions", "サブスクの整理"),
    "안 쓰는 것 해지": ("Cancel the unused ones", "使っていないものを解約"),
    "겨울 외투 수선": ("Repair the winter coat", "冬コートの修理"),
    "세탁소 문의": ("Ask the cleaner", "クリーニング店に相談"),
    "자전거 점검": ("Tune up the bicycle", "自転車の点検"),
    "체인·브레이크": ("Chain and brakes", "チェーン・ブレーキ"),
    "연말 모임 정산": ("Split the year-end dinner", "忘年会の精算"),
    "4명 정산": ("Split between four", "4 人で割り勘"),
    "파란 칸 D6:D17 · F6:F17 = 드롭다운으로 고르는 입력 칸. 규칙이 켜지면 조건부 서식 색이 파란 배경 위에 덧씌워집니다.": (
        "Blue cells D6:D17 and F6:F17 are drop-down inputs. When a rule fires its colour is painted over the blue fill.",
        "青いセル D6:D17・F6:F17 はドロップダウンで選ぶ入力セル。ルールが成立すると条件付き書式の色が青い背景の上に重なります。"),

    # ---------- sheet 3 ----------
    "② 중복값 자동 표시 — 신청코드 대장 (가상)": (
        "② Flag duplicates automatically — application code ledger (fictional)",
        "② 重複値を自動で表示 — 申請コード台帳(架空)"),
    "신청코드(B열)가 두 번 이상 나오면 행 전체가 노랗게, 두 번째부터는 코드 칸이 빨갛게 칠해집니다 · 빈 행은 칠해지지 않습니다": (
        "An application code (column B) appearing twice or more turns the whole row amber; from the second copy on the code cell turns red · blank rows stay white",
        "申請コード(B 列)が 2 回以上出ると行全体が黄色、2 回目以降はコードのセルが赤・空白行は塗られません"),
    "핵심 수식  =AND($B6<>\"\",COUNTIF($B$6:$B$19,$B6)>1)  → 행 전체   ·   =AND($B6<>\"\",COUNTIF($B$6:$B6,$B6)>1)  → 두 번째부터 코드 칸": (
        "Key formulas  =AND($B6<>\"\",COUNTIF($B$6:$B$19,$B6)>1)  → whole row   ·   =AND($B6<>\"\",COUNTIF($B$6:$B6,$B6)>1)  → second copy onwards, code cell only",
        "要点の数式  =AND($B6<>\"\",COUNTIF($B$6:$B$19,$B6)>1)  → 行全体   ·   =AND($B6<>\"\",COUNTIF($B$6:$B6,$B6)>1)  → 2 回目以降はコードのセル"),
    "신청코드": ("App code", "申請コード"),
    "신청자": ("Applicant", "申請者"),
    "신청일": ("Applied", "申請日"),
    "금액": ("Amount", "金額"),
    "비고": ("Note", "備考"),
    "하늘": ("Mia", "佐藤"),
    "정상": ("OK", "正常"),
    "바다": ("Leo", "鈴木"),
    "재입금 확인": ("Re-deposit check", "再入金の確認"),
    "구름": ("Nora", "高橋"),
    "나무": ("Theo", "田中"),
    "강": ("Ben", "伊藤"),
    "별": ("Ivy", "渡辺"),
    "같은 코드 다른 이름": ("Same code, different name", "同じコードで別の名前"),
    "들": ("Sam", "山本"),
    "봄": ("Ada", "中村"),
    "중복 입력?": ("Duplicate entry?", "重複入力?"),
    "여름": ("June", "小林"),
    "겨울": ("Wes", "加藤"),
    "다시 입력됨": ("Entered again", "再入力"),
    "파란 칸 B6:E19 = 입력 칸  ·  빈 두 행(18~19행)은 비어 있어서 규칙이 아무것도 칠하지 않습니다(빈 값 보호 $B6<>\"\").": (
        "Blue cells B6:E19 are inputs  ·  rows 18–19 are empty, so no rule colours them (the blank guard $B6<>\"\").",
        "青いセル B6:E19 が入力セル  ·  18〜19 行目は空なのでルールは何も塗りません(空白ガード $B6<>\"\")。"),

    # ---------- sheet 4 ----------
    "③ 예산 초과 자동 경고 — 12월 생활비 예산 (가상)": (
        "③ Automatic over-budget alert — December living expenses (fictional)",
        "③ 予算オーバーの自動警告 — 12 月の生活費予算(架空)"),
    "지출(C열)이 예산(B열)을 넘으면 빨강, 90% 이상이면 노랑, 사용률(E열)엔 데이터 막대 · 예시 금액은 가상": (
        "Spending (C) above budget (B) is red, 90 % or more is amber, and column E carries a usage data bar · all amounts fictional",
        "支出(C 列)が予算(B 列)を超えると赤、90% 以上で黄色、E 列には使用率のデータ バー・金額は架空"),
    "핵심 수식  =AND($B6>0,$C6>$B6)  (초과 → 빨강)   ·   =AND($B6>0,$E6>=0.9,$C6<=$B6)  (90% 이상 → 노랑)   ·   F열 상태  =IF(B6=0,\"\",IF(C6>B6,\"초과\",IF(E6>=0.9,\"주의\",\"정상\")))": (
        "Key formulas  =AND($B6>0,$C6>$B6)  (over → red)   ·   =AND($B6>0,$E6>=0.9,$C6<=$B6)  (90 % or more → amber)   ·   column F status  =IF(B6=0,\"\",IF(C6>B6,\"Over\",IF(E6>=0.9,\"Near\",\"OK\")))",
        "要点の数式  =AND($B6>0,$C6>$B6)(超過 → 赤)   ·   =AND($B6>0,$E6>=0.9,$C6<=$B6)(90% 以上 → 黄)   ·   F 列ステータス  =IF(B6=0,\"\",IF(C6>B6,\"超過\",IF(E6>=0.9,\"注意\",\"正常\")))"),
    "항목": ("Category", "項目"),
    "예산": ("Budget", "予算"),
    "지출": ("Spent", "支出"),
    "남은 예산": ("Remaining", "残り"),
    "사용률": ("Used", "使用率"),
    "식비": ("Food", "食費"),
    "외식 2회 포함": ("Includes two meals out", "外食 2 回分を含む"),
    "교통·통신": ("Transport & phone", "交通・通信"),
    "지하철 정기권": ("Monthly transit pass", "定期券"),
    "주거·관리비": ("Housing & utilities", "住居・管理費"),
    "정확히 100% — '초과' 아님": ("Exactly 100 % — not over", "ちょうど 100% — 超過ではない"),
    "카페·간식": ("Coffee & snacks", "カフェ・間食"),
    "커피값 줄이기": ("Cut back on coffee", "コーヒー代を減らす"),
    "쇼핑": ("Shopping", "ショッピング"),
    "생필품만": ("Essentials only", "日用品のみ"),
    "취미·문화": ("Hobbies & culture", "趣味・文化"),
    "영화 1회": ("One cinema trip", "映画 1 回"),
    "건강·운동": ("Health & fitness", "健康・運動"),
    "헬스장 월회비": ("Gym monthly fee", "ジムの月会費"),
    "경조사·선물": ("Gifts & events", "冠婚葬祭・贈り物"),
    "경조사 없음": ("No events this month", "冠婚葬祭なし"),
    "구독료": ("Subscriptions", "サブスク"),
    "음악·클라우드": ("Music and cloud", "音楽・クラウド"),
    "기타": ("Other", "その他"),
    "예비비": ("Buffer", "予備費"),
    "합계": ("Total", "合計"),
    "10개 항목 합계": ("Ten categories", "10 項目の合計"),
    "결과 한 줄": ("Result line", "結果の 1 行"),
    "항목 요약": ("Category summary", "項目のまとめ"),
    "파란 칸 B6:C15 = 예산·지출 입력 칸  ·  회색 칸 D:F = 수식  ·  16행 합계와 18~19행 요약은 자동 계산됩니다.": (
        "Blue cells B6:C15 are budget and spending inputs  ·  grey cells D:F are formulas  ·  the total row 16 and the summary in rows 18–19 calculate themselves.",
        "青いセル B6:C15 が予算・支出の入力セル  ·  灰色のセル D:F は数式  ·  16 行目の合計と 18〜19 行目のまとめは自動計算です。"),
}

# ---------------------------------------------------------------- formula literals
FORMULAS = {
    "지연": STATUS["지연"],
    "완료": STATUS["완료"],
    "진행 중": STATUS["진행 중"],
    "보류": STATUS["보류"],
    "초과": BUDGET_STATUS["초과"],
    "주의": BUDGET_STATUS["주의"],
    "정상": BUDGET_STATUS["정상"],
    "완료,진행 중,지연,보류": ("Done,In progress,Delayed,On hold", "完了,進行中,遅延,保留"),
    "높음,보통,낮음": ("High,Medium,Low", "高,中,低"),
}

# whole text of the two summary formulas per language
SUMMARY_FORMULAS = {
    "en": {
        "B18": '=IF(C16>B16,"Over budget by $"&TEXT(C16-B16,"#,##0")&" — trim your spending",'
               '"Within budget — $"&TEXT(B16-C16,"#,##0")&" left ("&TEXT(IF(B16=0,0,1-E16),"0.0%")&" spare)")',
        "B19": '=COUNTIF(F6:F15,"Over")&" over · "&COUNTIF(F6:F15,"Near")&" near · "&COUNTIF(F6:F15,"OK")&" OK"',
    },
    "ja": {
        "B18": '=IF(C16>B16,"予算超過 "&TEXT(C16-B16,"#,##0")&"円 — 支出を減らしましょう",'
               '"予算内 — "&TEXT(B16-C16,"#,##0")&"円 残り("&TEXT(IF(B16=0,0,1-E16),"0.0%")&" 余裕)")',
        "B19": '=COUNTIF(F6:F15,"超過")&"項目 超過 · "&COUNTIF(F6:F15,"注意")&"項目 注意 · "&COUNTIF(F6:F15,"正常")&"項目 正常"',
    },
}

# ---------------------------------------------------------------- numbers
BUDGET_ROWS_KO = [("식비", 350000, 372000), ("교통·통신", 180000, 168000), ("주거·관리비", 250000, 250000),
                  ("카페·간식", 80000, 86500), ("쇼핑", 100000, 92000), ("취미·문화", 60000, 45000),
                  ("건강·운동", 120000, 120000), ("경조사·선물", 50000, 20000), ("구독료", 40000, 38500),
                  ("기타", 50000, 10000)]
DIVISOR = {"en": 500, "ja": 10}
WON_FMT = {"en": "$#,##0", "ja": '#,##0"円"'}

# ---------------------------------------------------------------- assembled configs
PROPS = {
    "en": dict(title="Conditional Formatting in Practice (3 patterns) — practice workbook",
               subject="SheetLab guide #4 practice workbook (English)",
               keywords="Excel, conditional formatting, row highlight, duplicate values, budget alert, COUNTIF",
               description="SheetLab guide #4 free practice workbook, English edition. 100 % fictional data, no macros.",
               category="Excel template"),
    "ja": dict(title="条件付き書式の実践 3 パターン — 練習用ワークブック",
               subject="SheetLab 第 4 回 練習用ワークブック(日本語版)",
               keywords="Excel, 条件付き書式, 行全体, 重複値, 予算オーバー, COUNTIF",
               description="SheetLab 第 4 回の無料練習用ワークブック日本語版。100% 架空データ、マクロなし。",
               category="Excel template"),
}


def build(lang):
    text = {}
    for ko, pair in TEXT.items():
        text[ko] = pair[0] if lang == "en" else pair[1]
    forms = {}
    for ko, pair in FORMULAS.items():
        forms[ko] = pair[0] if lang == "en" else pair[1]
    div = DIVISOR[lang]
    numeric = {
        "4_예산_초과_경고": {},
    }
    for i, (_name, b, c) in enumerate(BUDGET_ROWS_KO):
        rr = 6 + i
        assert b % div == 0 and c % div == 0, (lang, b, c)
        numeric["4_예산_초과_경고"][f"B{rr}"] = b // div
        numeric["4_예산_초과_경고"][f"C{rr}"] = c // div
    return {
        "sheets": {ko: pair[0 if lang == "en" else 1] for ko, pair in SHEETS.items()},
        "names": {},
        "text": text,
        "formulas": forms,
        "summary_formulas": {"4_예산_초과_경고": SUMMARY_FORMULAS[lang]},
        "won_fmt": WON_FMT[lang],
        "numeric": numeric,
        "divide": {"3_중복값": {"E": (div, 6, 17)}},
        "props": PROPS[lang],
        "divisor": div,
        "labels": None,
    }



# ---------------------------------------------------------------- derived labels
for _pair in list(STATUS.values()) + list(PRIORITY.values()) + list(BUDGET_STATUS.values()):
    pass
for _ko, _pair in {**STATUS, **PRIORITY, **BUDGET_STATUS, **WHO}.items():
    TEXT[_ko] = _pair

TEXT.update({
    '=$D6="지연"': ('=$D6="Delayed"', '=$D6="遅延"'),
    '=$D6="완료"': ('=$D6="Done"', '=$D6="完了"'),
    '=$D6="진행 중"': ('=$D6="In progress"', '=$D6="進行中"'),
    '=$D6="보류"': ('=$D6="On hold"', '=$D6="保留"'),
    "A6:G17 · 채우기 #FEE2E2, 글자 #991B1B": ("A6:G17 · fill #FEE2E2, font #991B1B", "A6:G17・塗り #FEE2E2、文字 #991B1B"),
    "A6:G17 · 채우기 #D1FAE5, 글자 #065F46": ("A6:G17 · fill #D1FAE5, font #065F46", "A6:G17・塗り #D1FAE5、文字 #065F46"),
    "A6:G17 · 채우기 #DBEAFE, 글자 #1D4ED8": ("A6:G17 · fill #DBEAFE, font #1D4ED8", "A6:G17・塗り #DBEAFE、文字 #1D4ED8"),
    "A6:G17 · 채우기 #E2E8F0, 글자 #475569": ("A6:G17 · fill #E2E8F0, font #475569", "A6:G17・塗り #E2E8F0、文字 #475569"),
    "B6:B19 · 채우기 #FEE2E2, 글자 #991B1B 굵게": ("B6:B19 · fill #FEE2E2, font #991B1B bold",
                                                "B6:B19・塗り #FEE2E2、文字 #991B1B 太字"),
    "A6:F19 · 채우기 #FEF3C7, 글자 #92400E": ("A6:F19 · fill #FEF3C7, font #92400E", "A6:F19・塗り #FEF3C7、文字 #92400E"),
    "A6:F15 · 채우기 #FEE2E2, 글자 #991B1B 굵게": ("A6:F15 · fill #FEE2E2, font #991B1B bold",
                                                "A6:F15・塗り #FEE2E2、文字 #991B1B 太字"),
    "A6:F15 · 채우기 #FEF3C7, 글자 #92400E": ("A6:F15 · fill #FEF3C7, font #92400E", "A6:F15・塗り #FEF3C7、文字 #92400E"),
    "A16:F16 · 채우기 #FEF3C7, 글자 #92400E": ("A16:F16 · fill #FEF3C7, font #92400E", "A16:F16・塗り #FEF3C7、文字 #92400E"),
    "E6:E15 · 막대 색 #10B981": ("E6:E15 · bar colour #10B981", "E6:E15・バーの色 #10B981"),
    "데이터 막대 · 최소 0 · 최대 1(100%)": ("Data bar · minimum 0 · maximum 1 (100 %)", "データ バー・最小 0・最大 1(100%)"),
    "C11(취미·문화) 45,000 → 78,000으로": ("C11 (Hobbies & culture) 90 → 156", "C11(趣味・文化)を 4,500 → 7,800 に"),
    "목록에서 고르세요": ("Pick from the list", "リストから選んでください"),
    "완료 · 진행 중 · 지연 · 보류 중 하나만 입력할 수 있습니다.": (
        "Only Done, In progress, Delayed or On hold can be entered.",
        "完了・進行中・遅延・保留 のいずれか 1 つだけ入力できます。"),
    "높음 · 보통 · 낮음 중 하나만 입력할 수 있습니다.": (
        "Only High, Medium or Low can be entered.",
        "高・中・低 のいずれか 1 つだけ入力できます。"),
})


LANG = {"en": build("en"), "ja": build("ja")}

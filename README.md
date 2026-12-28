# SheetLab

**Multilingual Excel & Google Sheets practical guides with downloadable templates.**

SheetLab is a small static blog that publishes hands-on spreadsheet guides in **한국어**, **English** and **日本語**.
Every guide comes with real, working `.xlsx` files you can download and a screenshot-style figure of the sheet it explains.

- 🌐 Live site: <https://j-mu.github.io/sheetlab/>
- 🇰🇷 한국어: <https://j-mu.github.io/sheetlab/ko/>
- 🇺🇸 English: <https://j-mu.github.io/sheetlab/en/>
- 🇯🇵 日本語: <https://j-mu.github.io/sheetlab/ja/>

## Guides

### #4 — 엑셀 조건부 서식 실전 3종: 행 전체 색칠 · 중복값 · 예산 초과 경고 (한국어)

| Language | URL |
| --- | --- |
| 한국어 | <https://j-mu.github.io/sheetlab/ko/posts/conditional-formatting-row-highlight-budget.html> |

Download: [`assets/downloads/conditional-formatting-practice.xlsx`](assets/downloads/conditional-formatting-practice.xlsx)

(Workbook: 4 sheets, 10 conditional-formatting rules, 37 formulas, verified 291/291 checks. CTA to the 시트랩웍스 1인 자취 2027 가계부 — 크몽 '시트랩웍스' 검색.)

### #3 — 2026 귀속 연말정산 환급 계산기 (무료 간이판, 한국어)

| Language | URL |
| --- | --- |
| 한국어 | <https://j-mu.github.io/sheetlab/ko/posts/yearend-tax-2026-calculator.html> |

Download: [`assets/downloads/yearend-tax-2026-calculator-lite.xlsx`](assets/downloads/yearend-tax-2026-calculator-lite.xlsx)

(한국 세법 2026년 귀속 기준이라 한국어 전용입니다. Premium full version: 맞벌이 공제 몰아주기 3시나리오, 연금 +50/+100/+200만원 시뮬레이션, 27항목 체크리스트, A4 PDF — 크몽 '시트랩웍스' 검색.)

### #2 — SUMIFS & COUNTIFS: a monthly budget tracker that totals itself

| Language | URL |
| --- | --- |
| 한국어 | <https://j-mu.github.io/sheetlab/ko/posts/sumifs-monthly-budget-tracker.html> |
| English | <https://j-mu.github.io/sheetlab/en/posts/sumifs-monthly-budget-tracker.html> |
| 日本語 | <https://j-mu.github.io/sheetlab/ja/posts/sumifs-monthly-budget-tracker.html> |

Download: [`assets/downloads/sumifs-monthly-budget-tracker.xlsx`](assets/downloads/sumifs-monthly-budget-tracker.xlsx)

### #1 — XLOOKUP: look up to the left & match multiple criteria

| Language | URL |
| --- | --- |
| 한국어 | <https://j-mu.github.io/sheetlab/ko/posts/xlookup-multi-criteria.html> |
| English | <https://j-mu.github.io/sheetlab/en/posts/xlookup-multi-criteria.html> |
| 日本語 | <https://j-mu.github.io/sheetlab/ja/posts/xlookup-multi-criteria.html> |

Download: [`assets/downloads/xlookup-multi-criteria.xlsx`](assets/downloads/xlookup-multi-criteria.xlsx)

## Repository layout

```
sheetlab/
├── index.html                  Language picker + latest guides (hreflang / og meta)
├── ko/  en/  ja/               One folder per language
│   ├── index.html              Language home
│   └── posts/
│       ├── conditional-formatting-row-highlight-budget.html  (ko only)
│       ├── yearend-tax-2026-calculator.html   (ko only)
│       ├── sumifs-monthly-budget-tracker.html
│       └── xlookup-multi-criteria.html
├── assets/
│   ├── css/style.css           Shared stylesheet (pure CSS, no framework)
│   ├── favicon.svg
│   ├── images/
│   │   ├── conditional-formatting-row-duplicate.png  2_행전체_색칠 + 3_중복값 sheets with rule manager panels
│   │   ├── conditional-formatting-budget-alert.png   4_예산_초과_경고 sheet, F6 selected
│   │   ├── yearend-tax-2026-calculator-inputs.png  STEP 1 inputs sheet, B7 selected
│   │   ├── yearend-tax-2026-calculator-result.png  STEP 3–4 result sheet, B80 selected
│   │   ├── sumifs-transactions-sheet.png   Transactions sheet + formula bar (=TEXT(A2,"yyyy-mm"))
│   │   ├── sumifs-monthly-summary.png      Monthly_Summary: SUMIFS / COUNTIFS matrices + result card
│   │   ├── xlookup-orders-sheet.png        Orders sheet + formula bar (=E2*F2)
│   │   └── xlookup-multi-formula.png       Multi-criteria XLOOKUP, matched row highlighted
│   └── downloads/
│       ├── conditional-formatting-practice.xlsx  Conditional formatting practice workbook (ko)
│       ├── yearend-tax-2026-calculator-lite.xlsx  2026 year-end tax refund calculator (lite, ko)
│       ├── sumifs-monthly-budget-tracker.xlsx  Sample budget workbook (Transactions, Monthly_Summary)
│       └── xlookup-multi-criteria.xlsx         Sample workbook (Orders, Lookup_Guide)
├── scripts/
│   ├── build_conditional_formatting.py  Rebuilds the guide #4 .xlsx with openpyxl
│   ├── verify_conditional_formatting.py Independent rule-simulator + `formulas` check (291 checks)
│   ├── render_conditional_formatting_images.py Re-renders the two guide #4 PNG figures
│   ├── build_yearend_tax_lite.py  Rebuilds the guide #3 .xlsx with openpyxl
│   ├── verify_yearend_tax_lite.py Independent Python + `formulas` check (198 checks)
│   ├── render_yearend_tax_images.py Re-renders the two guide #3 PNG figures with matplotlib
│   ├── build_sumifs_workbook.py   Rebuilds the guide #2 .xlsx with openpyxl
│   ├── render_sumifs_images.py    Re-renders the two guide #2 PNG figures with matplotlib
│   ├── build_workbook.py          Rebuilds the guide #1 .xlsx with openpyxl
│   └── render_images.py           Re-renders the two guide #1 PNG figures with matplotlib
├── sitemap.xml                 All URLs with hreflang alternates
├── robots.txt
├── .nojekyll                   Serve files as-is on GitHub Pages (no Jekyll build)
└── README.md
```

## How the content is produced

Everything in this repo is generated from plain files, so a new guide or a fix can be reproduced in seconds.

```bash
# Guide #4 — Conditional formatting (Korean)
python3 scripts/build_conditional_formatting.py
python3 scripts/render_conditional_formatting_images.py
python3 scripts/verify_conditional_formatting.py

# Guide #3 — 2026 year-end tax refund calculator (lite, Korean)
python3 scripts/build_yearend_tax_lite.py
python3 scripts/render_yearend_tax_images.py
python3 scripts/verify_yearend_tax_lite.py

# Guide #2 — SUMIFS monthly budget tracker
python3 scripts/build_sumifs_workbook.py
python3 scripts/render_sumifs_images.py

# Guide #1 — XLOOKUP
python3 scripts/build_workbook.py
python3 scripts/render_images.py
```

### Guide #4 — `conditional-formatting-practice.xlsx`

- **1_사용방법** — sheet guide, the full rule sheet (10 rules), 4-step how-to, `$` reference cheat sheet, Google Sheets notes, tests to try, FAQ.
- **2_행전체_색칠** — 12 fake tasks (A6:G17) with status/priority dropdowns; 4 whole-row rules
  (`$D6="지연"`, `"완료"`, `"진행 중"`, `"보류"`).
- **3_중복값** — 12 fake application codes + 2 blank rows (A6:F19); 2 COUNTIF rules: duplicate row (amber)
  and 2nd+ occurrence code cell (red, priority 1), blank-safe (`$B6<>""`).
- **4_예산_초과_경고** — 10 fake budget rows (A6:F15), D/E/F helper formulas, totals row 16, result lines 18–19;
  4 rules: over budget (`AND($B6>0,$C6>$B6)`), ≥90% (`AND($B6>0,$E6>=0.9,$C6<=$B6)`), data bar on E6:E15 (0–100%),
  and total row (`AND($B$16>0,$E$16>=0.9)`). 37 formula cells.
- Verified by `scripts/verify_conditional_formatting.py`: rule spec, a standalone evaluator of the actual rule
  formulas over every cell, `formulas` engine vs independent model over 6 scenarios, PII scan — 291 checks, 0 failures.
- `scripts/render_conditional_formatting_images.py` — draws `conditional-formatting-row-duplicate.png` (3000×4310)
  and `conditional-formatting-budget-alert.png` (3000×2236) with the Noto Sans CJK KR font.

### Guide #3 — `yearend-tax-2026-calculator-lite.xlsx`

- **1_사용방법** — 3-step usage, free vs. premium scope, items not covered, 2026 key numbers, FAQ.
- **2_환급_간이계산기** — 26 blue input cells (B7:B32) → STEP 2 income deductions → STEP 3 tax and
  11 tax credits → STEP 4 refund / extra payment and effective rate (`B80` result line). Korean labels,
  "맑은 고딕", all formulas flagged to recalculate on open. 100% virtual sample worker.
- Verified by `scripts/verify_yearend_tax_lite.py`: 5 scenarios (EXAMPLE, LOW_30M, FAMILY_62M,
  HIGH_85M, EDGE_20M), 198 checks against an independent Python model — all pass.
- `scripts/render_yearend_tax_images.py` — draws `yearend-tax-2026-calculator-inputs.png` (3000×1924)
  and `yearend-tax-2026-calculator-result.png` (3000×2200) with the Noto Sans CJK KR font.

### Guide #2 — `sumifs-monthly-budget-tracker.xlsx`

- **Transactions** — 20 sample expenses (rows 2–21: Date, Month, Category, Description, Amount),
  `Month = TEXT(A2,"yyyy-mm")`, `TOTAL` in E23 (`=SUM(E2:E21)`), emerald header, banding, currency
  format, AutoFilter (A1:E21) and frozen header (A2).
- **Monthly_Summary** — month × category matrices built with live `SUMIFS` (rows 4–10) and
  `COUNTIFS` (rows 12–17), month totals, category shares and averages, a date-range block using
  `">="&start` / `"<="&end` with `EOMONTH` tips (rows 19–23), and a live Month + Category picker
  with drop-downs (rows 25–30). Formulas are flagged to recalculate on open.
- `scripts/render_sumifs_images.py` — draws `sumifs-transactions-sheet.png` (2280×1704) and
  `sumifs-monthly-summary.png` (2760×1624) with matplotlib (`Liberation Sans` / `Liberation Mono`),
  rendered at 2× pixel density. Text is ASCII only so no CJK font is required.

### Guide #1 — `xlookup-multi-criteria.xlsx`

- **Orders**: 9 sample orders (Region × Product pairs are unique), `Total = E2*F2`, `TOTAL` row with `SUM`,
  emerald header, banding, number formats, autofilter and frozen header.
- **Lookup_Guide**: yellow input cells `B10` (product code), `B18` (Region) and `B19` (Product) with drop-down
  lists; live `XLOOKUP` examples for a *left lookup* and a *multi-criteria lookup*, plus `INDEX/MATCH`
  equivalents for older Excel. Formulas are flagged to recalculate on open.
- Workbook data is English/number only, so it opens cleanly in any locale.
- `scripts/render_images.py` — draws the two figures with matplotlib (`Liberation Sans` / `Liberation Mono`),
  rendered at 2× pixel density (2280×1400 and 3040×1440). Text is ASCII only so no CJK font is required.

## Adding a new guide

1. Create `ko/posts/<slug>.html`, `en/posts/<slug>.html`, `ja/posts/<slug>.html` from the existing post as a template.
2. Keep in sync for each page:
   - `<link rel="canonical">` and the three `hreflang` alternates (`ko`, `en`, `ja`, `x-default`)
   - `og:*` / `twitter:*` meta and the `Article` + `FAQPage` JSON-LD
   - the header language switcher (point it at the same slug in the other languages)
3. Link the new post from each language home page (`ko/index.html`, `en/index.html`, `ja/index.html`)
   and from the root `index.html`.
4. Add the new URLs (with `xhtml:link` alternates) to `sitemap.xml` and bump `lastmod`.

## Deployment

- Hosted on **GitHub Pages** from the `main` branch, root folder (`/`), with `build_type: legacy`.
- `.nojekyll` is present so Pages serves the files without running Jekyll.
- All internal links are absolute under `/sheetlab/...`, which keeps them working from nested `/posts/` pages.
- Push to `main` and Pages redeploys automatically.

## Notes

- No JavaScript, no build step at deploy time: plain HTML + one CSS file.
- Guides #1 and #2 are available in Korean, English and Japanese (`x-default` points to English);
  guide #3 is Korean-only because it follows Korean tax law for the 2026 tax year, and guide #4 is
  Korean-only for now (its workbook rules compare Korean status text such as "완료").
- Content © 2026 SheetLab. Templates and workbooks are free to download and adapt.

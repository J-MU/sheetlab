# SheetLab

**Multilingual Excel & Google Sheets practical guides with downloadable templates.**

SheetLab is a small static blog that publishes hands-on spreadsheet guides in **한국어**, **English** and **日本語**.
Every guide comes with real, working `.xlsx` files you can download and a screenshot-style figure of the sheet it explains.

- 🌐 Live site: <https://j-mu.github.io/sheetlab/>
- 🇰🇷 한국어: <https://j-mu.github.io/sheetlab/ko/>
- 🇺🇸 English: <https://j-mu.github.io/sheetlab/en/>
- 🇯🇵 日本語: <https://j-mu.github.io/sheetlab/ja/>

## First guide

**XLOOKUP — look up to the left & match multiple criteria**

| Language | URL |
| --- | --- |
| 한국어 | <https://j-mu.github.io/sheetlab/ko/posts/xlookup-multi-criteria.html> |
| English | <https://j-mu.github.io/sheetlab/en/posts/xlookup-multi-criteria.html> |
| 日本語 | <https://j-mu.github.io/sheetlab/ja/posts/xlookup-multi-criteria.html> |

Download: [`assets/downloads/xlookup-multi-criteria.xlsx`](assets/downloads/xlookup-multi-criteria.xlsx)

## Repository layout

```
sheetlab/
├── index.html                  Language picker + latest guide (hreflang / og meta)
├── ko/  en/  ja/               One folder per language
│   ├── index.html              Language home
│   └── posts/
│       └── xlookup-multi-criteria.html
├── assets/
│   ├── css/style.css           Shared stylesheet (pure CSS, no framework)
│   ├── favicon.svg
│   ├── images/
│   │   ├── xlookup-orders-sheet.png    Orders sheet + formula bar (=E2*F2)
│   │   └── xlookup-multi-formula.png   Multi-criteria XLOOKUP, matched row highlighted
│   └── downloads/
│       └── xlookup-multi-criteria.xlsx  Sample workbook (Orders, Lookup_Guide)
├── scripts/
│   ├── build_workbook.py       Rebuilds the .xlsx with openpyxl
│   └── render_images.py        Re-renders both PNG figures with matplotlib
├── sitemap.xml                 All URLs with hreflang alternates
├── robots.txt
├── .nojekyll                   Serve files as-is on GitHub Pages (no Jekyll build)
└── README.md
```

## How the content is produced

Everything in this repo is generated from plain files, so a new guide or a fix can be reproduced in seconds.

```bash
# 1. Rebuild the Excel workbook (openpyxl)
python3 scripts/build_workbook.py

# 2. Re-render the two Excel-style figures (matplotlib)
python3 scripts/render_images.py
```

- `scripts/build_workbook.py` — builds `assets/downloads/xlookup-multi-criteria.xlsx`:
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
- Guides are available in Korean, English and Japanese; the `x-default` alternate points to English for posts.
- Content © 2026 SheetLab. Templates and workbooks are free to download and adapt.

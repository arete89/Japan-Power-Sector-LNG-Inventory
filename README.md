# Japan-Power-Sector-LNG-Inventory

A single-file Python tool that tracks **Japan's power-sector LNG inventory** published weekly by
METI (the Agency for Natural Resources and Energy). Each run downloads the latest official PDF,
parses it, accumulates the history, and produces an Excel workbook plus a chart.

**Data source:** METI «発電用ＬＮＧの在庫状況»
`https://www.enecho.meti.go.jp/category/electricity_and_gas/electricity_measures/pdf/denryoku_LNG_stock.pdf`
(updated weekly, usually Tuesdays). Values are in **万トン** (10,000 tonnes); the chart and
weekly tab also show **mn t** (million tonnes).

![Japan power-sector LNG inventory chart](docs/chart.png)

---

## What it does

On every run the script:

1. **Downloads** the latest METI PDF into the working folder (`denryoku_LNG_stock.pdf`).
2. **Parses** the PDF's text table — the weekly readings (`週末在庫量`) and the month-end
   reference values (previous year `前年同月末` and the N-year average `過去平均`).
3. **Extracts** the bottom "参考" line chart as an image (`denryoku_LNG_chart.png`).
4. **Accumulates** everything into `lng_data.json` so history builds up week by week.
5. **Writes** `japan_lng_inventory.xlsx` with two tabs:
   - **Monthly (month-end)** — the bottom chart digitized as a table
     (`2024` / `5-yr average` / `2025` / `2026`), with the source chart image embedded
     for visual verification.
   - **Weekly (<year>)** — the current year's weekly readings, in both 万トン and mn t.
6. **Renders** a seasonal line chart (`japan_lng_inventory.png`, shown above), titled with the
   publication date of the latest METI edition (DD/MM/YYYY).

---

## Install

Requires Python 3.10+.

```bash
pip install pdfplumber matplotlib numpy requests openpyxl
```

Keep `lng_data.json` next to the script: it holds the accumulated history, including the
chart-read values that cannot be re-parsed from a single PDF.

## Usage

```bash
# Normal weekly run — download the latest PDF and rebuild everything:
python3 japan_lng_chart.py

# Parse a PDF you downloaded manually (skips the network download):
python3 japan_lng_chart.py --pdf /path/to/denryoku_LNG_stock.pdf

# Hand-enter the current-year month-end figures from the chart image
# (the one column that can't be auto-parsed — see "How the data is sourced"):
python3 japan_lng_chart.py --read-chart

# One-time historical backfill from the web archives:
python3 japan_lng_chart.py --bootstrap

# Cache a browser aws-waf-token for automated downloads (see "WAF" below):
python3 japan_lng_chart.py --set-token "<paste value from browser DevTools>"
```

### Typical routine

```bash
python3 japan_lng_chart.py               # weekly: refresh weekly data, 2025 and the average
python3 japan_lng_chart.py --read-chart  # monthly: fill in the newly completed month-end
```

`--read-chart` opens the extracted chart image and prompts for each completed month's
current-year value (the red line). Press Enter to keep the shown value, type a number to set
it, or `q` to finish; the workbook is rebuilt automatically. The latest point on METI's chart
is often a *weekly* reading standing in until the true month-end is published, so re-check
the most recent month next time.

---

## Sample input

The script reads the text table at the top of METI's PDF. An excerpt from the 25/11/2026
edition (`週末在庫量` = weekly stock; the `月末` rows give the previous-year month-end and the
5-year average):

```
○発電用ＬＮＧの在庫推移 （単位：万トン）
週末在庫量 前年同月末※ 過去平均※
9/13 時点 250
9/20 時点 252
9 月末 165 205
9/27 時点 240
10/4 時点 257
10/11 時点 264
10/18 時点 253
10 月末 187 210
```

## Sample output

Console (paths shortened):

```
$ python3 japan_lng_chart.py
Downloading latest METI LNG inventory PDF ...
  Trying direct download (without WAF token) ... OK (202,752 bytes)
  PDF saved → denryoku_LNG_stock.pdf
Parsing PDF ...
  Source           : live
  Publication year : 2026
  5-yr avg range   : 2021–2025
  Weekly dates     : ['2026-09-13', '2026-09-20', ..., '2026-11-15', '2026-11-22']
  Prev-year dates  : ['2025-09-30', '2025-10-31', '2025-11-30']
  Data saved → lng_data.json
Extracting bottom chart image from PDF ...
  Chart image extracted → denryoku_LNG_chart.png
Writing Excel workbook ...
  Excel workbook saved → japan_lng_inventory.xlsx  (46 weekly rows, 12 monthly rows)
Generating line chart (bonus) ...
  Chart saved → japan_lng_inventory.png
```

`japan_lng_inventory.xlsx` → **Monthly (month-end)** tab (万トン):

| Month | 2024 | 5-yr avg (21-25) | 2025 | 2026 |
|-------|-----:|-----------------:|-----:|-----:|
| Jan (end) | 215 | 215 | 241 | 201 |
| Feb (end) | 218 | 214 | 203 | 214 |
| Mar (end) | 148 | 200 | 212 | 221 |
| Apr (end) | 218 | 213 | 200 | 205 |
| May (end) | 207 | 216 | 232 | 190 |
| Jun (end) | 213 | 209 | 223 | 213 |
| Jul (end) | 194 | 204 | 176 | 184 |
| Aug (end) | 170 | 212 | 201 | 252 |
| Sep (end) | 183 | 205 | 165 | 232 |
| Oct (end) | 184 | 210 | 187 | 188 |
| Nov (end) | 172 | 213 | 207 | |
| Dec (end) | 215 | 245 | 254 | |

`japan_lng_inventory.xlsx` → **Weekly (2026)** tab (first and last rows):

| Week ending | Inventory (万トン) | Inventory (mn t) |
|-------------|------------------:|-----------------:|
| 2026-01-11 | 228 | 2.28 |
| 2026-01-18 | 229 | 2.29 |
| 2026-01-25 | 225 | 2.25 |
| … | … | … |
| 2026-11-08 | 192 | 1.92 |
| 2026-11-15 | 192 | 1.92 |
| 2026-11-22 | 182 | 1.82 |

## Outputs

| File | Description |
|------|-------------|
| `japan_lng_inventory.xlsx` | Main deliverable — monthly table + weekly tab + embedded chart |
| `japan_lng_inventory.png`  | Seasonal line chart (matplotlib) |
| `denryoku_LNG_stock.pdf`   | The latest downloaded source PDF |
| `denryoku_LNG_chart.png`   | The bottom chart lifted out of the PDF (raster) |
| `lng_data.json`            | Accumulated data store (weekly + month-end refs + archive cache) |

---

## How the data is sourced (important)

METI's PDF contains **two** things, handled differently:

- **The text table** (top of the page) — machine-readable. The weekly readings and the
  `前年同月末` / `過去平均` month-end references are parsed directly from text. These are exact,
  and they overwrite any chart-read estimate for the same month. The table only shows a rolling
  ~6–8 week window, so full history is built up across editions.

- **The bottom "参考" chart** (`2024 / 5-yr avg / 2025 / 2026`) — a **flat raster image**.
  Its data labels are pixels, not text, so they cannot be parsed. The **2024 line and the
  current-year month-end points** in the Monthly tab are therefore **digitized** (read from the
  chart, via `--read-chart` for new months) rather than text-parsed. Where editions overlap,
  these digitized values have been cross-checked against the archive and match exactly. The
  source chart image is embedded in the workbook so every figure can be verified by eye.

## Historical backfill (`--bootstrap`)

Full year-round history is reconstructed from two web archives:

- **NDL WARP** (`warp.ndl.go.jp`) — primary. The National Diet Library's archive covers periods
  the Internet Archive misses (e.g. Sep 2025 → Apr 2026). It has no CDX API, so the script
  enumerates captures by probing dates and resolving each to the nearest real capture.
  **WARP rate-limits bursts (HTTP 403)**, so the bootstrap is *resumable*: the capture list and an
  "already ingested" set are cached in `lng_data.json`, requests are spaced out with back-off, and
  if it gets throttled part-way you simply run `--bootstrap` again later to finish — no lost work.
- **Internet Archive / Wayback Machine** — secondary supplement for older editions.

## About the "WAF" and `--set-token`

METI sits behind AWS WAF. In practice a plain HTTP `GET` for the PDF succeeds, so no setup is
usually needed. If METI ever tightens the rules and direct downloads start failing, the script
falls back to the latest WARP capture, and `--set-token` lets you paste your browser's
`aws-waf-token` cookie (DevTools → Application → Cookies) to restore direct downloads. The token
is stored locally in `.meti_waf_token`, which `.gitignore` excludes — keep it out of version
control.

---

## Notes & limitations

- The 5-year-average window shifts by edition (e.g. `2021–2025` vs the fiscal-year `2020–2024`);
  each window is stored under its own key so they never mix.
- `--bootstrap` should not be run repeatedly in quick succession, or WARP will throttle you for a
  few minutes.
- The current-year month-end column only fills in as months complete and are entered via
  `--read-chart`; the in-progress month stays blank.

## License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.

Copyright (c) 2026 Ronald Kim

The METI data the script downloads is published by METI and remains subject to METI's own
terms of use.

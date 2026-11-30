# MTC Performance Report Claude

Tooling for the monthly MTC sales/commission report cycle. It replaces the manual
data-entry portion of the process — logging into MMS/EPICOR and downloading the source
reports stays manual — by taking those source files, preparing the rows/values that go
into the master workbook, merging them in safely, appending the purchase ledger, and
optionally building the interactive **MTC Performance Report** HTML for distribution.

## Monthly processing steps

1. **Download source files** from MMS/EPICOR (manual, unchanged):

   - `IVR032.xlsx` — sales export
   - `STANDARD EXCHANGE RATE-YYYY-MM.xls` — monthly FX rates
   - `Sales & Commission Report-MTC.xlsx` — commission data (feeds Net Selling Price)
   - `EPI_Purchase Commission Combined.xlsx` — purchase commission/PO data
   - `ACT001.xlsx` — purchase receipts export (needed for the optional Step 6)
   - `Domestic Orders … (for Accounts).xlsx` — monthly domestic-orders snapshot
     supplied by Peggy/Keith for the report's Domestic tab (see
     [appendix](Documentation/DOMESTIC-AND-GLOBE-SOP-appendix.md))
2. **Pre-check the exports**: run `PowerShell\Check-SourceTransactionCounts.ps1`. It
   counts real transaction rows in the three core exports (title/blank rows excluded) and
   fails if they disagree — a mismatch means one export is incomplete or covers the
   wrong period. Do this before staging.
3. **Stage the data** with the browser tool in [app/index.html](app/index.html) (loads
   `app/xlsx.full.min.js`, SheetJS, entirely client-side — no data leaves the browser).
   It reads the four sources plus the current cleaned master (read-only) and produces
   `MTC_Import_Rows.xlsx` — tabs for MTC Sales Details, Exchange Rate, Net Selling
   Price, and PO comm.
4. **Review** `MTC_Import_Rows.xlsx` by hand.
5. **Merge into the master** with [PowerShell/Combine-Into-Master.ps1](PowerShell/Combine-Into-Master.ps1):

   ```powershell
   cd "C:\Users\User\Desktop\MTC Performance Report Claude"
   powershell -ExecutionPolicy Bypass -File PowerShell\Combine-Into-Master.ps1 `
     -MasterPath "Sales-Data-MTC-Mthly Rate - UPDATED.xlsx" `
     -ImportPath "MTC_Import_Rows.xlsx" `
     -OutputPath "Sales-Data-MTC-Mthly Rate - UPDATED_YYYYMM.xlsx"
   ```

   Real Excel automation (COM) against a **copy** — the master is never touched. Since
   the 2026-11-03 revision the MTC Sales Details tab is merged **by header name** through
   the `MTC_Sales_Details` table: only the 19 approved input fields are written, every
   calculated column's formula is extended from the nearest real formula found scanning
   upward, headers are schema-validated first (missing/duplicate/unknown = abort with a
   list), and the workbook is recalculated and all pivot tables refreshed before saving.
   A failed run leaves nothing: the partial output is deleted. Net Selling Price and
   PO comm keep the positional FillDown + seed-column merge; Exchange Rate fills the
   month's pre-built row. The script now **requires** the MTC Sales Details tab in the
   import file.
6. **Append the purchase ledger (when ACT001 exists)** with
   [PowerShell/Convert-ACT001ToPurDetails.ps1](PowerShell/Convert-ACT001ToPurDetails.ps1),
   run on a separate copy via `-OutputPath`: it reads the `ACT001_MMYY` +
   `Pur_Combined_MMYY` sheets already inside the workbook, enriches and appends them to
   `Pur Details`, refuses duplicate months/keys, and validates row counts, month labels,
   keys, error cells and five amount-column reconciliations — anything failing rolls the
   new rows back and saves nothing.
7. **Promote** the verified month-dated output as the next cleaned master after
   spot-checking; keep the previous cleaned master archived and never use the
   145-column reference copy as a merge target.

Use `Builder Data.bat` for a menu around Steps 2–7, or ask Claude to run the cycle.

## Interactive HTML report — MTC Performance Report

Once the monthly master is finalized, an interactive, single-file HTML report is built
for email distribution or presenting — no Excel needed to view it:

```powershell
powershell -ExecutionPolicy Bypass -File PowerShell\Generate-MTCSalesReportHtml.ps1
```

`Builder HTML.bat` wraps this. No arguments are required for the normal monthly case —
the script auto-detects the newest `FIN_MTC Sales & Margin (...)_YYYYMMDD_R#.xlsx` in
the project root, reads it read-only via Excel COM, reads the Domestic Orders workbook
(via the `Domestic Orders*.xlsx` wildcard — its name contains em/en dashes) and the
monthly FX `.xls`, and the newest `Forecast/MTC_FORECAST_*_UPDATED.xlsx`, stages **twelve
JSON data islands** under `HTML_Report_Generator\_work` (incl. `forecast_sheet.json`, plus
`family_category_map.json`), then runs `HTML_Report_Generator/build_report.js` to
assemble `FIN_MTC_Performance_Report_html_TEMP.html` in the project root. The default
output path of the generator matches this filename. Pass `-KeepWork`
to keep the islands for inspection.

The report has **twelve tabs**: Dashboard, **Shipped Data** (the actuals ledger, formerly
"Data"), **Forecast Data** (outstanding orders, see below), Exchange Rate, five YoY
(2026 vs 2025) tabs each with a Total Index and pie chart, Customer-Quarter, **Domestic**
(2026–2027 MJP/MCN/MZQ/MIN orders and commission, per-currency cards, derived-USD memos
only), and Purchase: YTD by Vendor.

The **Dashboard index reads in four rows** — **Total Performance / Shipped / Domestic /
Forecast** — each with a bold filter-context line (period · customer · vendor · country).
A three-checkbox **section filter** (Shipped / Forecast / Domestic) gates **only the Total
row**. Basis: Shipped = filter-reactive actuals; Forecast = full outstanding snapshot
(Sales_USD / Prime_USD / Gross_Cont, no commission yet); **Domestic = MTC commission
earning only** (the domestic companies' sales are NOT MTC revenue), so Total Net Sales =
Shipped + Forecast + Domestic commission. Below the index: a live one-line action title,
a full-width **3D trade globe** (Global Sales by destination ⇄ Global Purchase by origin;
clicking a country drills into Shipped Data pre-filtered), and the charts. Every tab
supports English/繁中 and light/dark toggles; exhibits are numbered with source footnotes.
One self-contained file (keep under the 11 MB email budget; currently ~10 MB).

A **Qwen AI assistant panel** ("Ask AI", bottom-right) is **shell-level — available on
every tab** — and uses the hosted Cloudflare AI service by default; no access code needed.
It sends only filters and aggregate figures, never transaction rows or credentials, and
can propose filters/tabs you confirm with Apply. If Cloudflare is unreachable it tries the
local office relay at `127.0.0.1:8765`; if both are unavailable the report still works
from `file://` with no network.

A **🤖 Grok Bot** button (tab bar) opens a bilingual modal to connect a personal Grok to
the report's live data via the **MCP server** `mtc-mcp` (Cloudflare Worker, Streamable
HTTP at `https://mtc-mcp.anthonym-354.workers.dev/mcp`, public/free): copy the URL, open
Grok → Connectors → Add custom connector. The worker lives in the GPR-Web repo
(`workers/mtc-mcp`); tools `mtc_summary / mtc_monthly / mtc_top / mtc_query / mtc_forecast`.

## Forecast data pipeline (Forecast/ folder)

The **Forecast Data** tab comes from `Forecast/MTC_FORECAST_YYYYMM_UPDATED.xlsx` (98-col
`data` sheet, outstanding orders). The generator auto-detects the newest
`MTC_FORECAST_*_UPDATED.xlsx` and extracts it to `forecast_sheet.json`; absent → the
Forecast tab is skipped (build still succeeds). Pipeline (Python, in `Forecast/`):

1. `fetch_mtc_details.py` — Epicor portal Retrieve of each SO/PO (env `EPICOR_USER/PASS`),
   cached to `_work_mtc_details_raw.json`; `fetch_missing_pos/sos.py` backfill the 1:1 join.
2. `combine_mtc_data.py` — joins SO.PonumE27 == PO.PonumJ16 (FIFO by SKU), **outstanding
   only** (excludes COMPLETED/CANCELLED), values at **Epidueqty** (unshipped qty), buckets
   by **Ship By Date**, FX from the report's Exchange Rate island (`fx_report_island.json`,
   USD-per-unit, latest populated month). Lookups (Family Category = Brand Name, Family =
   Product Family Desc, Meyer Brand, Commodity) from the workbook's Sku/Part/BRAND sheets.
3. The `Sku`/`Part` lookup sheets are refreshed from MMS (`mms-login` skill; SKU Excel
   export + GetPartList). Output `MTC_FORECAST_YYYYMM_UPDATED.xlsx` is the forecast source.
4. `build_forecast_from_scf017.py <SCF017.xlsx> [output.xlsx]` — rebuild the 98-col
   forecast directly from the **current-time SCF017** (complete coverage; forecast ==
   SC17). Lookups auto-detected from the newest `MTC_FORECAST_*_UPDATED.xlsx` that has
   Sku/Part/BRAND sheets (data-only rebuild outputs are skipped).
5. `verify_forecast_vs_sc17.py [forecast.xlsx] <SC17_or_SCF017.xlsx>` — SOP Stage-1
   quantity verify; accept only `RESULT: IDENTICAL`. Empty forecast arg = newest
   `MTC_FORECAST_*_UPDATED.xlsx`.
6. **Month-end automation:** `Run-ForecastMonthEnd.ps1` (SOP Stage 1) — last-business-day
   date guard (`-Force` bypasses), prefers the newest downloaded SCF017, falls back to
   Epicor auto-fetch when DPAPI creds are stored (`-SetCredentials`), then verifies and
   logs to `forecast_monthend_log.txt`. Designed for a daily 16:00 Scheduled Task with
   `StartWhenAvailable` (registration command in `Documentation/MONTHLY-SOP.md`).
   `Builder Forecast.bat` wraps all of it (also option 4 in `Builder HTML.bat`).

## Current progress (2026-11-30)

- 2026-11-30: **Forecast ranking splits 2026 and 2027, and Purchase YTD’s 2026 total includes only 2026 outstanding.** On the Dashboard, under the Forecast boxes, Customers and Vendors each have a whole-year table. Click a column to sort that table by 2026 outstanding, 2027 outstanding, or 2026 estimated. 2026 estimated = 2026 shipped + outstanding that ships in 2026. 2027 is not inside that estimate. Customer, vendor and country filters apply; Year and Month do not. Shipped Exhibits 4 and 5 stay on shipped amounts. Checked totals: customer sales 2026 outstanding 2,049,941, 2027 outstanding 4,184,794, 2026 estimated 20,373,334. Vendor cost 2026 outstanding 1,637,844, 2027 outstanding 3,351,037, 2026 estimated 15,291,692 (shipped Net Cost + 2026 Prime USD; forecast has no commission). Purchase: YTD by Vendor now has 2026 outstanding cost, 2026 total cost, and a standalone 2027 outstanding column. 2026 total = 2026 PO Price w/comm 10,671,742 + 2026 outstanding 1,637,844 = 12,309,586. 2027 outstanding 3,351,037 is not in that total, and the 2025 vs 2026 % change stays actual-vs-actual (−41.5%). Four forecast vendor names still do not match a YTD vendor (145,405.22) and stay on their own rows. Regenerated `FIN_MTC_Performance_Report_html_TEMP.html` locally; GitHub Pages is unchanged until this file is pushed.
- 2026-11-30: **Dashboard Forecast index shows 2027.** The Year filter is 2025, 2026, and 2027. It opens on 2026 + 2027. The four Forecast boxes follow that Year filter and print each year's amount underneath (2027 Net Sales 4,184,794, Net Cost 3,351,037, Net Margin 833,757, Net Margin 19.9%). Month filter also lists forecast Ship By Date months through 2027-06. Shipped report period stays 2025-01 to 2026-10. Regenerated `FIN_MTC_Performance_Report_html_TEMP.html` locally; the GitHub Pages copy is unchanged until this file is pushed.
- 2026-11-30: **Forecast context is one line per year, and Total Performance excludes 2027 outstanding.** The Forecast label is now “2026 YEAR · Outstanding orders · Ship By Date Oct–Dec 2026” and “2027 YEAR · Outstanding orders · Ship By Date Jan–Jun 2027”. Each Forecast box keeps the filtered total and lists 2026 YEAR and 2027 YEAR on separate lines. With 2026 + 2027 selected, Forecast still shows Net Sales 6,234,735, Net Cost 4,988,882, Net Margin 1,245,853, Net Margin 20.0%. Total Performance adds shipped + 2026 outstanding + domestic commission only: Net Sales 20,420,046, Net Cost 15,291,692, Net Margin 5,128,354 (25.1%). The Total label says “2027 outstanding is not included”. Year = 2027 only leaves Total at the domestic commission (46,712 sales and margin, cost 0). Checked in Chrome in English and 中文. Regenerated `FIN_MTC_Performance_Report_html_TEMP.html` locally; GitHub Pages is unchanged until this file is pushed.
- 2026-11-30: **Forecast index text matches the blue figure size.** The two Forecast context lines and each box’s 2026 YEAR and 2027 YEAR lines are 24px bold in the same blue as the KPI figures (`#1a5c8a`). The four Forecast boxes stay on one row. Checked in Chrome at 1440px. Regenerated `FIN_MTC_Performance_Report_html_TEMP.html` locally; GitHub Pages is unchanged until this file is pushed.
- 2026-11-30: **Public report page no longer contains the dataset.** `build_report.js` writes the filled HTML to gitignored `FIN_MTC_Performance_Report_PRIVATE.html` and writes a sign-in pointer to `FIN_MTC_Performance_Report_html_TEMP.html`. The pointer has no rows and no access code. Opening the report requires the `mtc-report` Worker (server-checked code, HttpOnly session, report file as a Workers static asset). The MCP service now refuses calls that have no bearer token. Live GitHub Pages and the live MCP stay on the old behaviour until those changes are pushed and deployed.
- 2026-11-30: **Whole report text is two points larger.** Shell, dashboard, tables, Domestic, charts, the Ask AI panel, and the embedded Purchase tab each moved up 2px. Body text is 15px (was 13px). KPI figures and the Forecast year lines are 26px bold in the same blue (`#1a5c8a`) and still match each other. Figures, filters, and layout are unchanged. The four Forecast boxes stay on one row, and each year line still fits on one line. Checked in Chrome at 1440px on Dashboard, Shipped Data, Domestic, and Purchase: YTD by Vendor. Regenerated `FIN_MTC_Performance_Report_html_TEMP.html` locally; GitHub Pages is unchanged until this file is pushed.
- 2026-11-27: **Forecast rebuilt complete from SCF017 (Nov-27)** — 948 keys / 951 rows /
  1,851,210 qty, `RESULT: IDENTICAL` vs SCF017 (the old Oct-cutoff forecast missed 266
  still-outstanding keys). Month-end automation added: `Run-ForecastMonthEnd.ps1`
  (last-business-day guard, SCF017-preferred + Epicor-creds fallback, auto-verify),
  `Builder Forecast.bat` (+ `Builder HTML.bat` option 4), parameterized
  `build_forecast_from_scf017.py`. Generator brand lookup repointed to the live master
  `Sales-Data-MTC-Mthly Rate - UPDATED.xlsx`. Scheduled Task `MTC_Forecast_MonthEnd`
  (daily 16:00, `StartWhenAvailable`) — registration command in the SOP. Full end-to-end
  SOP drafted: `Documentation/MTC Performance Report SOP.md` + `.docx` (v1.0).
- 2026-11-26: **Forecast section shipped.** New Forecast Data tab + Shipped Data rename;
  Dashboard split into 4 rows (Total/Shipped/Domestic/Forecast) with a Total-only section
  filter and per-row filter-context lines; Domestic = MTC commission earning; Ask AI made
  shell-level (all tabs); 🤖 Grok Bot connect button + `mtc-mcp` Cloudflare MCP worker
  (GPR-Web repo). Generator now extracts `forecast_sheet.json`. `FIN_MTC_Performance_Report_html_TEMP.html`
  is the finished version (pushed to `origin/MTC`). Forecast data pipeline lives in `Forecast/`.
- 2026-11-11: Desktop folder renamed from `MTC Sales Report Claude` to `MTC Performance Report Claude`, matching the combined MTC Performance Report. The GitHub repository name stays `MTC_Sales_Report`. Sheet names, source file names, and script names are unchanged.
- Docs consolidated (2026-11-10): README and the report's welcome intro (now v3) were
  rewritten to match the 11-tab MTC Performance Report; the legacy *Import* SOP docx was retired
  (archived) — the written procedure is now this README + the full
  **`Documentation/MTC Performance Report SOP.md`** (+ Word **`MTC Performance Report SOP.docx`**,
  drafted 2026-11-27: end-to-end cycle, acceptance checklist, troubleshooting) with
  **`Documentation/MONTHLY-SOP.md`** (+ Word **`MTC Performance Report Monthly SOP.docx`**) as the
  3-stage quick reference (month-end Forecast + SC17 verify → Peggy email → build/publish) +
  `DOMESTIC-AND-GLOBE-SOP-appendix.md` + `PowerShell List.md` + `presentation.md`.
- 2026-11-09 cycle (all pushed to GitHub `origin/MTC`): Domestic tab + 3D globe + YoY KPI
  cards landed; report retitled to MTC Performance Report; McKinsey-style presentation
  pass (action titles, exhibit numbering, source footnotes).
- 2026-11-03 cycle: header-driven merge promoted; master cleaned 145 → 95 columns
  (`Sales-Data-MTC-Mthly Rate - UPDATED_20261103_CLEANED_95COL.xlsx`, 3,876 rows);
  full-folder reorg into `PowerShell/`, `Documentation/`, `Reports/`, `Reference/`;
  `Builder Data.bat` / `Builder HTML.bat` launchers; ACT001 converter validated
  (282 rows, reconciliation passed).
- The Ask AI panel is built into `build_report.js` and the current TEMP HTML but was not
  yet committed to GitHub as of 2026-11-09.

## Structure

| Path | Purpose |
| --- | --- |
| `Builder Data.bat`, `Builder HTML.bat` | Menu launchers for the data cycle and HTML builder |
| `Builder Forecast.bat` | Forecast menu: month-end run, Epicor creds, fetch, build from SCF017, verify |
| `Forecast/Run-ForecastMonthEnd.ps1` | SOP Stage-1 month-end runner (date guard + SCF017/Epicor combine + verify) |
| `app/index.html` | Browser staging tool (tool Steps 1–5, output = SOP Step 3–4) |
| `app/xlsx.full.min.js` | SheetJS library used client-side by the tool |
| `PowerShell/Check-SourceTransactionCounts.ps1` | Pre-staging row-count gate on the three core exports |
| `PowerShell/Combine-Into-Master.ps1` | Header-driven Excel-COM merge into the cleaned master |
| `PowerShell/Convert-ACT001ToPurDetails.ps1` | ACT001 + Pur_Combined → Pur Details append, with rollback |
| `PowerShell/Generate-MTCSalesReportHtml.ps1` | Excel-COM extractor → data islands + report builder |
| `PowerShell/App/`, `PowerShell/Backup/` | Staging-workflow copy and retained backup of the combine script |
| `Documentation/` (this README + appendix + lists) | Written procedure — the former `MTC Sales Report Import SOP.docx` was retired 2026-11-10; archived copy under `Documentation/Archive/` |
| `Documentation/DOMESTIC-AND-GLOBE-SOP-appendix.md` | Domestic data sources, FX rules, globe drill-down, troubleshooting |
| `Documentation/PowerShell List.md`, `Documentation/presentation.md` | Script inventory and workflow briefing |
| `HTML_Report_Generator/build_report.js` | Assembles islands + vendored libs into the single-file report |
| `HTML_Report_Generator/globe/globe.js` | 3D earth engine (ported from the Global Purchase Report build) |
| `HTML_Report_Generator/vendor/` | jQuery, DataTables, Chart.js, three.module.min.js, land-110m.json |
| `HTML_Report_Generator/_work/` | Transient JSON islands (rebuilt each run; `-KeepWork` keeps them) |
| `Sales-Data-MTC-Mthly Rate.xlsx` | Original 145-column reference master — never a merge target |
| `Sales-Data-MTC-Mthly Rate - UPDATED.xlsx` | Current cleaned 95-column master (promoted; former `…_20261103_CLEANED_95COL.xlsx`) |
| `Sales-Data-MTC-Mthly Rate - UPDATED_YYYYMM.xlsx` | Month-dated merge output (promote after checking) |
| `MTC_Import_Rows.xlsx` | Staged output from `app/index.html`, ready to merge |
| `IVR032.xlsx`, `STANDARD EXCHANGE RATE-YYYY-MM.xls`, `Sales & Commission Report-MTC.xlsx`, `EPI_Purchase Commission Combined.xlsx`, `ACT001.xlsx` | Current-month source files in the root |
| `Domestic Orders 2026–2027 — MJP _ MCN _ MZQ _ MIN (for Accounts).xlsx` | Domestic snapshot for the Domestic tab (read via wildcard) |
| `FIN_MTC Sales & Margin (...)_YYYYMMDD_R#.xlsx` | Finance source for the HTML report (auto-detected newest) |
| `FIN_MTC_Performance_Report_html_TEMP.html` | Output of the HTML report generator — shareable single file |
| `202609/`, `2026-10/`, `Pur Comm/` | Archived monthly outputs and purchase-commission history. `2026-10/` holds the Oct-2026 cycle supporting files (FIN (1-10) R0 + BEFORE_PRES, UPDATED_202610 master, Oct FX, BEFORE_REGION_PRES html). The live TEMP report stays in root. |
| `Documentation/MTC Performance Report SOP.md` / `.docx` | Full end-to-end SOP (v1.0, 2026-11-27): stages, acceptance checklist, troubleshooting, tooling map |
| `Documentation/MTC Performance Report Monthly SOP.docx` | Word version of the 3-stage monthly quick-reference SOP (generated from `MONTHLY-SOP.md`) |
| `Reports/Audit Summaries/`, `Reference/Prompts/` | Dated audit exports; reusable reference prompts |
| `MTC SANDBOX/` | Untracked test area (revised-script trials, `TEST_*.xlsx`) — never merge-target |
| `Forecast/` | Forecast data pipeline (Python): `fetch_mtc_details.py`, `combine_mtc_data.py`, `MTC_FORECAST_YYYYMM_UPDATED.xlsx` (forecast source), `fx_report_island.json`, MMS-refreshed Sku/Part lookups |

## Folder map

- Root keeps launchers, active sources, masters and outputs — everything the scripts
  expect by name or wildcard.
- `PowerShell/` — all executable workflow scripts; `App/` and `Backup/` hold secondary
  copies of the combine script (root copy is canonical).
- `Documentation/` — the Domestic & globe appendix (SOP companion), script list, briefing; `Archive/` holds the retired SOP docx (2026-11-10).
- `HTML_Report_Generator/` — builder script, globe engine, vendored libraries, `_work/` islands.
- `MTC SANDBOX/` — renamed former `SANDBOX/`; test artifacts only, untracked (add to
  `.gitignore` before anyone runs `git add .`).
- `202609/`, `Pur Comm/`, `Reports/`, `Reference/` — archives. Monthly folders before
  202609 were removed from the repo on 2026-11-03; they remain in git history.

## Notes

- **Master-promotion caveat:** `PowerShell/Generate-MTCSalesReportHtml.ps1` reads the
  `Family1 → Family Category` brand lookup from the live master
  `Sales-Data-MTC-Mthly Rate - UPDATED.xlsx` (falls back to the old
  `…_20261103_CLEANED_95COL.xlsx` name if absent). Keep the promoted master at that
  filename — otherwise the Brand column degrades to blank with a console warning.
- **Re-extraction caveat:** the Domestic INR rate is synthesised from the **newest by
  filename date** `FIN_Ex Rate_PSBUILD_YYYYMMDD.xlsx` in
  `..\Weekly Exchange Report - CLAUDE\Output`. Re-running the full generator after the
  weekly project rolls to a new month changes that figure. For visual/copy-only changes,
  rebuild from the surviving islands instead:
  `node HTML_Report_Generator\build_report.js HTML_Report_Generator\_work <output.html>`.
- GitHub for the MTC Performance Report is https://github.com/anthonymankaho/MTC_Sales_Report (`origin`). The repository name stays `MTC_Sales_Report`. The default branch is `MTC`. The `backup` remote (AnthonyManhk) cannot be pushed from this machine.
- This repo is **private** and contains real sales, commission, and margin data — keep it
  that way.
- The large `Sales-Data-MTC-Mthly Rate*.xlsx` files are tracked as-is (no Git LFS); the
  10 MB TEMP html also churns per rebuild — expect the repo to grow by roughly their
  size each time they're updated.

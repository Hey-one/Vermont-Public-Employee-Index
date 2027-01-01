# Vermont Employee Index

One master workbook of every Vermont state public employee the state publishes: **232,278 individual fiscal-year records (FY2009–FY2026)** plus the latest monthly snapshot (10,440 active staff, 24 Dec 2026), rolled into **54,609 person rows and 37,594 distinct names**, with **started / ended years, status, sub-indexes by sector, sub-sector and county**, and the contact and relative columns.

## The workbook supplied (built 30 December 2026)

`output/Vermont_Public_Employees_Master.xlsx` — **27.2 MB, 14 sheets, unprotected and editable** (no password, no locked cells). Built by the GitHub Actions job from the seven live datasets; the run record is in `output/build_summary.txt` and `output/build_status.txt`.

Start Here · **Master List** (one row per person, every distinct name) · Employee Index (54,609 rows) · Sub-index by Sector · Sub-index by Sub-sector · Sub-index by County · Current Salaries 2026-11 (10,440 rows, data as of 24 Dec 2026) · All Records (242,718 rows) · Agencies by Year · Departments by Year · Agencies FY2026 · Headcount & FTE · Vacant Positions · Sources · Coverage Gaps.

Companion flat files: `output/Vermont_Public_Employee_Master_List.csv` (the list on its own) and `output/Vermont_Public_Employees_All_Records.csv` (40.0 MB, every source row).

Two workbook sizes are produced: the full one above, and `output/Vermont_Public_Employees_Master_compact.xlsx` — the same workbook without the 242k-row All Records sheet, small enough to attach to an email. Every build also publishes all three files as GitHub Release assets (tag `latest`) in the public repo, giving direct download URLs:

`https://github.com/Hey-one/Vermont-Public-Employee-Index/releases/latest/download/Vermont_Public_Employees_Master.xlsx`
`https://github.com/Hey-one/Vermont-Public-Employee-Index/releases/latest/download/Vermont_Public_Employees_Master_compact.xlsx`

**The Master List** is the complete list: one row per distinct name across all 18 fiscal years and the latest snapshot, carrying the sector(s) and sub-sector(s) that person worked in, Started, Ended, Status, years and job titles.

Build numbers: 232,278 fiscal-year records · 10,440 active in the snapshot · 10,389 of the 54,609 index rows active, 44,220 no longer listed · 11,374 entries started FY2009 or earlier (left-censored).

## What's in the workbook

`output/Vermont_Public_Employees_Master.xlsx`

| Sheet | What it holds |
|---|---|
| **Employee Index** | One row per **Name × Sector × Sub-sector**: Status, **Started**, **Ended**, first/last year in the data, years seen, years in the record, records, job titles, job types, same-surname colleagues (relative heuristic), known associates, Phone, Email |
| **Sub-index by Sector** | Sector totals: employees, active, no longer listed, share active |
| **Sub-index by Sub-sector** | The same one level down, every department |
| **Sub-index by County** | The 14 counties and what employee data exists for each (state payroll is statewide) |
| **Current Salaries 2026-11** | The live monthly snapshot (25 Nov 2026) |
| **All Records** | Every source row, normalised |
| **Agencies by Year / Departments by Year / Agencies FY2026** | Cost summaries by fiscal year |
| **Headcount & FTE / Vacant Positions** | Staffing by department |
| **Sources / Coverage Gaps** | What exists, what does not, and why |
| **Start Here** | Method, licence, definitions, how to rebuild |

Companion flat file: `output/Vermont_Public_Employees_All_Records.csv`.

## How started and ended years are derived

The state publishes **no hire date and no separation date**. So:

- **Started** = the first fiscal year the person appears in the record. Anyone already employed when the record begins (FY2009) reads **"2009 or earlier"** — that is a floor, not a hire year.
- **Ended** = filled only for people **not** in the latest snapshot (data as of 24 Dec 2026): their last fiscal year. Active staff have a blank Ended cell and Status "Active (Nov 2026 snapshot)" — that string is the sheet's label for the current snapshot.

## What the record does and doesn't contain

- **No unique employee ID.** A "person" is a Name + Sector + Sub-sector combination; same-name people in one department merge, a department move splits a person in two.
- **No phone, no email, no associates, no relatives.** Those columns exist and read `NA`. Verified **work** contacts can be dropped into [`data/enrichment/contacts.csv`](data/enrichment/contacts.csv) (`Name,Email,Phone,Source`) and the build merges them on Name. Nothing is guessed from name patterns.
- **Relatives** are a heuristic only: same-surname colleagues in the same Sub-sector are listed as an unverified lead, with a count for the wider Sector.
- **No work county.** State payroll is statewide; the record carries no location, so state staff are not assigned to a county.
- **18 fiscal years, not 20.** The public record begins FY2009; FY2007–FY2008 were never published.
- **Row counts ≠ headcount** (`Multiple Record` marks multiple jobs in a year).
- **Exclusions:** Safe at Home Act participants (15 V.S.A. §§1150–1160) are removed from every dataset.
- **Licence:** Open Data Commons Open Database License (ODbL) — attribution Vermont Department of Human Resources.

## Not in this workbook

Town and city payrolls (only Burlington publishes a PDF personnel list), school districts, UVM, Vermont State Colleges, county offices, National Guard, and pay-grade tables (on `spotlight.vermont.gov`). Listed with reasons on the **Coverage Gaps** sheet.

## Rebuilding it

The build downloads the seven live datasets from `data.vermont.gov` and rewrites `output/`.

- **On GitHub:** Actions tab → *Build Vermont employee master workbook* → **Run workflow**. The workbook is committed back to `main` and attached to the run page as the `vermont-public-employees-master` artifact. Every run also writes `output/build_status.txt` (exit code + last 150 log lines), so a failure can be read straight from the repo. The workbook is written unprotected — every sheet is editable, no password. Also runs on push to `main` and on the 2nd of each month.
- **On a computer:** `pip install -r requirements.txt && python src/build_master.py`

## Source datasets

| Dataset | ID | Rows |
|---|---|---|
| Total Compensation and Expenses FY2025-2026 | `g7qe-dtz3` | 26,608 |
| Total Compensation and Expenses FY2020-2024 | `2is8-zt8g` | 64,358 |
| Total Compensation and Expenses FY2015-2019 | `69uf-6qeu` | 66,711 |
| Total Pay and Expenses FY2009-2014 | `dbyi-rak2` | 74,601 |
| State of Vermont Employee Salaries (monthly) | `jgqy-2smf` | 10,397 |
| Executive Branch Employee Count and FTE | `u3m9-s665` | 52 |
| Executive Branch Positions by Department | `mg9z-zscq` | 53 |

The old `rows.csv?accessType=DOWNLOAD` endpoint returns HTTP 410 on this portal; the script uses `/api/v3/views/{id}/export.csv` first, then falls back to SoQL paging.

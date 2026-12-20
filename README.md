# Vermont Employee Index

One master workbook of every Vermont state public employee the state publishes: **242,675 individual pay records across FY2009–FY2026**, the current monthly salary snapshot (10,397 active staff), plus headcount/FTE, vacant positions and the full source list.

## What's in the workbook

`output/Vermont_Public_Employees_Master.xlsx`

| Sheet | Rows | What it holds |
|---|---|---|
| **Master Index** | one per name × dept | The index: every **Name × Sector × Sub-sector** combination with first/last year seen, years seen, job titles, job types, average and maximum compensation |
| **Current Salaries 2026-11** | 10,397 | The live monthly snapshot (25 Nov 2026), with the department mapped to its agency |
| **All Records** | ~253k | Every source row, normalised: name, sector, sub-sector, job title, job type, year, pay, overtime, benefits, total compensation, expenses, multiple-record flag, source dataset |
| **Agencies by Year** | ~230 | Cost by agency and fiscal year: records, pay, overtime, benefits, expenses, total comp |
| **Departments by Year** | ~900 | Same, one level down |
| **Agencies FY2026** | ~50 | Latest fiscal year ranked, with share of total comp |
| **Headcount & FTE** | 52 | Executive-branch headcount and FTE by department |
| **Vacant Positions** | 53 | Filled, vacant, vacancy rate, permanent/limited/exempt by department |
| **Sources** | 11 | Every dataset used and every related one, with IDs and URLs |
| **Coverage Gaps** | 11 | What is *not* in here and why (municipal, schools, UVM, VTSU, counties, Safe at Home) |
| **Start Here** | 11 | Method, licence, how to rebuild |

Companion flat file: `output/Vermont_Public_Employees_All_Records.csv` (every row, opens in Excel/Numbers/Sheets).

## How Sector and Sub-sector are derived

- **Sector** = the state **Agency** (e.g. *Agency of Human Services*)
- **Sub-sector** = the **Department** inside it (e.g. *Health*)
- The monthly salary snapshot has no agency column, so its department is mapped to an agency via the agency/department pairs in the fiscal-year files.

## Things to know before using it

- **No employee ID exists.** A "person" in Master Index is a Name + Sector + Sub-sector combination. Same-name people in one department merge; one person who changes department appears twice. Treat it as an index of names, not verified individuals.
- **Rows ≠ headcount.** A *Multiple Record* flag marks one person with more than one job/title in a year. FY rows run ~13,200 for ~11–12k people.
- **FY2009–2014 has no benefits breakdown.** Benefits start FY2015.
- **FY2025+ benefits include Family & Medical Leave Insurance**, which departments didn't pay in FY2024 — part of that jump is a definition change.
- **Safe at Home Act** participants (15 V.S.A. §§1150–1160) are removed from every state dataset.
- **Not here:** municipalities (except Burlington's PDF personnel lists), school districts, UVM, Vermont State Colleges, counties, National Guard, pay-grade/step tables (those live on `spotlight.vermont.gov`).
- **Licence:** Open Data Commons Open Database License (ODbL), attribution Vermont Department of Human Resources.

## Rebuilding it

The build downloads the seven live datasets from `data.vermont.gov` and rewrites `output/`.

- **On GitHub:** open the **Actions** tab → *Build Vermont employee master workbook* → **Run workflow**. When it finishes, the workbook is committed straight back to `main` (pull it in Files and open `output/Vermont_Public_Employees_Master.xlsx`), and it is also attached to the run page as the `vermont-public-employees-master` artifact, which is the fallback if the commit step is blocked by branch protection. It also runs on every push to `main` and on the 2nd of each month.
- **On a computer:** `pip install -r requirements.txt && python src/build_master.py`

Source IDs are listed at the top of `src/build_master.py` (`FY_DATASETS`, `CURRENT_ID`, `FTE_ID`, `POS_ID`). When the state opens a new FY2026+ file, add its ID there.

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

The old `rows.csv?accessType=DOWNLOAD` export endpoint returns HTTP 410 on this portal; the script uses `/api/v3/views/{id}/export.csv` first, then falls back to SoQL paging.

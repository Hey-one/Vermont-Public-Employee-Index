#!/usr/bin/env python3
"""Build one master workbook of every Vermont public employee the state publishes.

Source: Vermont Open Data (data.vermont.gov), published by the Vermont Department
of Human Resources under the Open Data Commons Open Database License (ODbL).

The state splits its individual-level employee record across five datasets, plus two
department-level headcount datasets:

    dbyi-rak2   Total Pay and Expenses FY2009-2014   (no benefits breakdown)
    69uf-6qeu   Total Compensation and Expenses FY2015-2019
    2is8-zt8g   Total Compensation and Expenses FY2020-2024
    g7qe-dtz3   Total Compensation and Expenses FY2025-2026
    jgqy-2smf   State of Vermont Employee Salaries  (monthly snapshot, active staff)
    u3m9-s665   Executive Branch Employee Count and FTE by Department
    mg9z-zscq   Executive Branch Positions by Department

This script downloads all of them, lines the columns up, and writes:

    output/Vermont_Public_Employees_Master.xlsx
    output/Vermont_Public_Employees_All_Records.csv

The state publishes no unique employee identifier, so a "person" in the Master
Index sheet is a Name + Sector + Sub-sector combination, not a verified individual.
"""

from __future__ import annotations

import io
import pathlib
import re
import sys

import pandas as pd
import requests

ROOT = pathlib.Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw"
OUT = ROOT / "output"
BASE = "https://data.vermont.gov"

# (dataset id, label, human name)
FY_DATASETS = [
    ("dbyi-rak2", "FY2009-2014", "Total Pay and Expenses FY2009-2014"),
    ("69uf-6qeu", "FY2015-2019", "Total Compensation and Expenses FY2015-2019"),
    ("2is8-zt8g", "FY2020-2024", "Total Compensation and Expenses FY2020-2024"),
    ("g7qe-dtz3", "FY2025-2026", "Total Compensation and Expenses FY2025-2026"),
]
CURRENT_ID = "jgqy-2smf"
FTE_ID = "u3m9-s665"
POS_ID = "mg9z-zscq"

# ---------------------------------------------------------------------------
# Download
# ---------------------------------------------------------------------------


def _norm(name: str) -> str:
    return re.sub(r"\s+", " ", str(name)).strip().lower()


def _download_csv(url: str, path: pathlib.Path) -> bool:
    try:
        with requests.get(url, timeout=600, stream=True) as r:
            r.raise_for_status()
            with open(path, "wb") as fh:
                for chunk in r.iter_content(1 << 20):
                    fh.write(chunk)
    except Exception as exc:  # noqa: BLE001
        print(f"  failed: {url} -> {exc}")
        return False
    ok = path.exists() and path.stat().st_size > 1000
    if ok:
        print(f"  {path.name}: {path.stat().st_size / 1e6:.1f} MB")
    return ok


def _paged_resource(dataset_id: str) -> pd.DataFrame:
    """Fallback: page through the SoQL JSON/CSV endpoint 50,000 rows at a time."""
    page = 50000
    parts = []
    offset = 0
    while True:
        url = f"{BASE}/resource/{dataset_id}.csv?$limit={page}&$offset={offset}"
        r = requests.get(url, timeout=600)
        r.raise_for_status()
        if not r.text.strip():
            break
        part = pd.read_csv(io.StringIO(r.text), dtype=str)
        if part.empty:
            break
        parts.append(part)
        if len(part) < page:
            break
        offset += page
    if not parts:
        raise RuntimeError(f"No rows returned for {dataset_id}")
    return pd.concat(parts, ignore_index=True)


def load_dataset(dataset_id: str) -> pd.DataFrame:
    RAW.mkdir(parents=True, exist_ok=True)
    path = RAW / f"{dataset_id}.csv"
    if path.exists() and path.stat().st_size > 1000:
        print(f"cached {dataset_id} ({path.stat().st_size / 1e6:.1f} MB)")
        return pd.read_csv(path, dtype=str)

    print(f"downloading {dataset_id} ...")
    urls = [
        f"{BASE}/api/v3/views/{dataset_id}/export.csv",
        f"{BASE}/api/views/{dataset_id}/rows.csv?accessType=DOWNLOAD",
    ]
    for url in urls:
        if _download_csv(url, path):
            return pd.read_csv(path, dtype=str)

    print(f"  falling back to paging for {dataset_id}")
    df = _paged_resource(dataset_id)
    df.to_csv(path, index=False)
    return df


# ---------------------------------------------------------------------------
# Column helpers
# ---------------------------------------------------------------------------


def pick(df: pd.DataFrame, *candidates: str) -> pd.Series:
    """Return the first matching column, matched loosely on name."""
    lookup = {_norm(c): c for c in df.columns}
    for cand in candidates:
        key = _norm(cand)
        if key in lookup:
            return df[lookup[key]]
    return pd.Series(pd.NA, index=df.index, dtype="object")


def money(col: pd.Series) -> pd.Series:
    t = (
        col.astype(str)
        .str.replace("$", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    t = t.where(~t.isin(["", "nan", "None", "NA", "<NA>", "-"]))
    return pd.to_numeric(t, errors="coerce")


def text(col: pd.Series) -> pd.Series:
    t = col.astype(str).str.strip()
    return t.where(~t.isin(["", "nan", "None", "NA", "<NA>"]))


# ---------------------------------------------------------------------------
# Normalise the fiscal-year datasets
# ---------------------------------------------------------------------------


def norm_fy(dataset_id: str) -> pd.DataFrame:
    raw = load_dataset(dataset_id)
    out = pd.DataFrame(index=raw.index)
    out["Name"] = text(pick(raw, "Name"))
    out["Sector"] = text(pick(raw, "Agency"))
    out["Sub-sector"] = text(pick(raw, "Department"))
    out["Job Title"] = text(pick(raw, "Job Title"))
    out["Job Type"] = text(pick(raw, "Job Type", "Type of Job"))
    out["Fiscal Year"] = pd.to_numeric(
        pick(raw, "Fiscal Year", "Year", "FY"), errors="coerce"
    ).astype("Int64")
    out["Pay"] = money(pick(raw, "Pay"))
    out["Other Pay"] = money(pick(raw, "Other Pay"))
    out["Overtime Pay"] = money(pick(raw, "Overtime Pay"))
    out["Total Pay"] = money(pick(raw, "Total Pay"))
    out["Total Benefits"] = money(pick(raw, "Total Benefits"))
    out["Total Compensation"] = money(pick(raw, "Total Compensation"))
    out["Total Expenses"] = money(pick(raw, "Total Expenses", "Expenses"))
    out["Multiple Record"] = text(
        pick(raw, "Multiple Record", "Multiple Records", "Multiple")
    )

    # FY2009-2014 files carry a single "Total" column (pay + other + overtime +
    # expenses) and no benefits breakdown. Rebuild Total Pay and treat Total
    # Compensation as Total Pay for that era so the series lines up.
    legacy_total = money(pick(raw, "Total "))
    out["Total Pay"] = out["Total Pay"].where(
        out["Total Pay"].notna(), legacy_total - out["Total Expenses"]
    )
    out["Total Compensation"] = out["Total Compensation"].where(
        out["Total Compensation"].notna(),
        out["Total Pay"] + out["Total Benefits"].fillna(0),
    )

    out["Source Dataset"] = dataset_id
    out["Source"] = f"{BASE}/d/{dataset_id}"
    return out


# ---------------------------------------------------------------------------
# Normalise the monthly salary snapshot
# ---------------------------------------------------------------------------


def dept_to_sector(fy_all: pd.DataFrame) -> dict[str, str]:
    pairs = (
        fy_all.dropna(subset=["Sub-sector", "Sector"])
        .groupby(["Sub-sector", "Sector"])
        .size()
        .reset_index(name="n")
        .sort_values("n", ascending=False)
        .drop_duplicates("Sub-sector")
    )
    return dict(zip(pairs["Sub-sector"], pairs["Sector"]))


def norm_current(sector_lookup: dict[str, str]) -> pd.DataFrame:
    raw = load_dataset(CURRENT_ID)
    out = pd.DataFrame(index=raw.index)
    out["Name"] = text(pick(raw, "Name"))
    out["Sub-sector"] = text(pick(raw, "Department"))
    out["Sector"] = out["Sub-sector"].map(sector_lookup).fillna(
        "State of Vermont (all branches)"
    )
    out["Job Title"] = text(pick(raw, "Job Title"))
    out["Job Type"] = text(pick(raw, "Reg/Temp", "reg_temp"))
    out["Salary"] = money(pick(raw, "Salary"))
    out["Salary Type"] = text(pick(raw, "Salary Type", "salary_type"))
    out["Data as of"] = text(pick(raw, "Data as of", "data_as_of"))
    out["Source Dataset"] = CURRENT_ID
    out["Source"] = f"{BASE}/d/{CURRENT_ID}"
    return out


# ---------------------------------------------------------------------------
# Build the frames
# ---------------------------------------------------------------------------


def build() -> dict[str, pd.DataFrame]:
    OUT.mkdir(parents=True, exist_ok=True)

    frames = []
    for dataset_id, label, _name in FY_DATASETS:
        print(f"normalising {label} ({dataset_id})")
        frames.append(norm_fy(dataset_id))
    fy_all = pd.concat(frames, ignore_index=True)

    sector_lookup = dept_to_sector(fy_all)
    print(f"department -> agency lookup: {len(sector_lookup)} departments")

    cur = norm_current(sector_lookup)

    # --- Master Index: one row per Name + Sector + Sub-sector -------------
    comp = fy_all["Total Compensation"].where(
        fy_all["Total Compensation"].notna(), fy_all["Pay"]
    )
    index_base = pd.DataFrame(
        {
            "Name": fy_all["Name"],
            "Sector": fy_all["Sector"],
            "Sub-sector": fy_all["Sub-sector"],
            "Job Title": fy_all["Job Title"],
            "Job Type": fy_all["Job Type"],
            "Year": fy_all["Fiscal Year"].astype("Float64"),
            "Comp": comp,
            "Source Dataset": fy_all["Source Dataset"],
        }
    )
    index_all = pd.concat(
        [
            index_base,
            pd.DataFrame(
                {
                    "Name": cur["Name"],
                    "Sector": cur["Sector"],
                    "Sub-sector": cur["Sub-sector"],
                    "Job Title": cur["Job Title"],
                    "Job Type": cur["Job Type"],
                    "Year": 2026.0,
                    "Comp": cur["Salary"],
                    "Source Dataset": CURRENT_ID,
                }
            ),
        ],
        ignore_index=True,
    )
    index_all = index_all.dropna(subset=["Name"])

    def joined(series: pd.Series) -> str:
        vals = sorted({str(v) for v in series.dropna() if str(v).strip()})
        return "; ".join(vals)

    grouped = index_all.groupby(["Name", "Sector", "Sub-sector"], dropna=False)
    master = grouped.agg(
        First_year=("Year", "min"),
        Last_year=("Year", "max"),
        Years_seen=("Year", "nunique"),
        Records=("Name", "size"),
        Job_titles=("Job Title", joined),
        Job_types=("Job Type", joined),
        Avg_comp=("Comp", "mean"),
        Max_comp=("Comp", "max"),
        Datasets=("Source Dataset", "nunique"),
    ).reset_index()
    master = master.rename(
        columns={
            "First_year": "First year seen",
            "Last_year": "Last year seen",
            "Years_seen": "Years seen",
            "Records": "Records",
            "Job_titles": "Job titles",
            "Job_types": "Job types",
            "Avg_comp": "Avg Compensation ($)",
            "Max_comp": "Max Compensation ($)",
            "Datasets": "Source datasets",
        }
    )
    master = master.sort_values(
        ["Sector", "Sub-sector", "Name"], kind="mergesort"
    ).reset_index(drop=True)

    # --- All Records ------------------------------------------------------
    fy_all_out = fy_all[
        [
            "Name",
            "Sector",
            "Sub-sector",
            "Job Title",
            "Job Type",
            "Fiscal Year",
            "Pay",
            "Other Pay",
            "Overtime Pay",
            "Total Pay",
            "Total Benefits",
            "Total Compensation",
            "Total Expenses",
            "Multiple Record",
            "Source Dataset",
        ]
    ]
    cur_out = cur[
        [
            "Name",
            "Sector",
            "Sub-sector",
            "Job Title",
            "Job Type",
        ]
    ].copy()
    cur_out["Fiscal Year"] = 2026
    cur_out["Pay"] = pd.NA
    cur_out["Other Pay"] = pd.NA
    cur_out["Overtime Pay"] = pd.NA
    cur_out["Total Pay"] = cur["Salary"]
    cur_out["Total Benefits"] = pd.NA
    cur_out["Total Compensation"] = cur["Salary"]
    cur_out["Total Expenses"] = pd.NA
    cur_out["Multiple Record"] = pd.NA
    cur_out["Source Dataset"] = CURRENT_ID

    all_records = pd.concat([fy_all_out, cur_out[cur_out.columns]], ignore_index=True)

    # --- Summaries for styling / charts ----------------------------------
    agencies_year = (
        fy_all.groupby(["Sector", "Fiscal Year"])
        .agg(
            Records=("Name", "size"),
            Pay=("Pay", "sum"),
            Overtime=("Overtime Pay", "sum"),
            **{
                "Benefits": ("Total Benefits", "sum"),
                "Total Compensation": ("Total Compensation", "sum"),
                "Expenses": ("Total Expenses", "sum"),
            },
        )
        .reset_index()
    )

    depts_year = (
        fy_all.groupby(["Sector", "Sub-sector", "Fiscal Year"])
        .agg(
            Records=("Name", "size"),
            Pay=("Pay", "sum"),
            Overtime=("Overtime Pay", "sum"),
            **{"Total Compensation": ("Total Compensation", "sum")},
        )
        .reset_index()
    )

    latest_fy = int(fy_all["Fiscal Year"].max())
    latest = fy_all[fy_all["Fiscal Year"] == latest_fy]
    latest_agencies = (
        latest.groupby(["Sector", "Sub-sector"])
        .agg(
            Records=("Name", "size"),
            Pay=("Pay", "sum"),
            Overtime=("Overtime Pay", "sum"),
            Total_comp=("Total Compensation", "sum"),
        )
        .reset_index()
        .sort_values("Total_comp", ascending=False)
        .reset_index(drop=True)
    )
    latest_agencies["Share of total comp"] = (
        latest_agencies["Total_comp"] / latest_agencies["Total_comp"].sum()
    )

    # --- Headcount and vacancy (department level, mapped to agency) -------
    def norm_headcount(dataset_id: str) -> pd.DataFrame:
        raw = load_dataset(dataset_id)
        d = text(pick(raw, "Department"))
        out = pd.DataFrame({"Sub-sector": d})
        out["Sector"] = out["Sub-sector"].map(sector_lookup).fillna(
            "State of Vermont (all branches)"
        )
        for col, cands in {
            "Classified Count": ("Classified Count",),
            "Classified FTE": ("Classified FTE",),
            "Exempt Count": ("Exempt Count",),
            "Exempt FTE": ("Exempt FTE",),
            "Total Count": ("Total Count",),
            "Total FTE": ("Total FTE",),
            "Filled Positions": ("Filled Positions",),
            "Vacant Positions": ("Vacant Positions",),
            "Total Position Count": ("Total Position Count",),
            "Vacancy Rate (% as text)": ("Vacancy Rate%", "Vacancy Rate"),
            "Permanent": ("Permanent",),
            "Limited": ("Limited",),
            "Exempt": ("Exempt",),
        }.items():
            col_series = pick(raw, *cands)
            if col_series.notna().any():
                if "Rate" in col:
                    out[col] = text(col_series)
                else:
                    out[col] = pd.to_numeric(col_series, errors="coerce")
        out["Source Dataset"] = dataset_id
        out["Source"] = f"{BASE}/d/{dataset_id}"
        return out

    headcount = norm_headcount(FTE_ID)
    vacancies = norm_headcount(POS_ID)

    # --- Sources and gaps -------------------------------------------------
    def n(dataset_id: str, frame: pd.DataFrame) -> int:
        return len(frame[frame["Source Dataset"] == dataset_id])

    sources = pd.DataFrame(
        [
            {
                "Dataset": "Total Compensation and Expenses FY2025-2026",
                "ID": "g7qe-dtz3",
                "Rows": n("g7qe-dtz3", fy_all),
                "Covers": "FY2025-FY2026",
                "Level": "Individual",
                "URL": f"{BASE}/d/g7qe-dtz3",
            },
            {
                "Dataset": "Total Compensation and Expenses FY2020-2024",
                "ID": "2is8-zt8g",
                "Rows": n("2is8-zt8g", fy_all),
                "Covers": "FY2020-FY2024",
                "Level": "Individual",
                "URL": f"{BASE}/d/2is8-zt8g",
            },
            {
                "Dataset": "Total Compensation and Expenses FY2015-2019",
                "ID": "69uf-6qeu",
                "Rows": n("69uf-6qeu", fy_all),
                "Covers": "FY2015-FY2019",
                "Level": "Individual",
                "URL": f"{BASE}/d/69uf-6qeu",
            },
            {
                "Dataset": "Total Pay and Expenses FY2009-2014",
                "ID": "dbyi-rak2",
                "Rows": n("dbyi-rak2", fy_all),
                "Covers": "FY2009-FY2014",
                "Level": "Individual (no benefits breakdown)",
                "URL": f"{BASE}/d/dbyi-rak2",
            },
            {
                "Dataset": "State of Vermont Employee Salaries (monthly snapshot)",
                "ID": "jgqy-2smf",
                "Rows": len(cur),
                "Covers": "Current active employees, as of the last Friday",
                "Level": "Individual (salary only)",
                "URL": f"{BASE}/d/jgqy-2smf",
            },
            {
                "Dataset": "Executive Branch Employee Count and FTE by Department",
                "ID": "u3m9-s665",
                "Rows": len(headcount),
                "Covers": "Current, by department",
                "Level": "Department summary",
                "URL": f"{BASE}/d/u3m9-s665",
            },
            {
                "Dataset": "Executive Branch Positions by Department",
                "ID": "mg9z-zscq",
                "Rows": len(vacancies),
                "Covers": "Current, by department",
                "Level": "Department summary",
                "URL": f"{BASE}/d/mg9z-zscq",
            },
            {
                "Dataset": "Employee Engagement Survey Score Summary",
                "ID": "vymh-5p4g",
                "Rows": None,
                "Covers": "2014-2022",
                "Level": "Statewide summary (not loaded, not in the index)",
                "URL": f"{BASE}/d/vymh-5p4g",
            },
            {
                "Dataset": "Continuous Improvement Training Counts (agency)",
                "ID": "hch4-ceeg",
                "Rows": None,
                "Covers": "Current",
                "Level": "Agency summary (not loaded, not in the index)",
                "URL": f"{BASE}/d/hch4-ceeg",
            },
            {
                "Dataset": "Continuous Improvement Training Counts (fiscal year)",
                "ID": "5d4i-aacc",
                "Rows": None,
                "Covers": "Multi-year",
                "Level": "Fiscal-year summary (not loaded, not in the index)",
                "URL": f"{BASE}/d/5d4i-aacc",
            },
            {
                "Dataset": "Vermont Vendor Payments",
                "ID": "786x-sbp3",
                "Rows": None,
                "Covers": "FY2009-current quarter",
                "Level": "Vendor, explicitly excludes employee salaries",
                "URL": f"{BASE}/d/786x-sbp3",
            },
        ]
    )

    gaps = pd.DataFrame(
        [
            {
                "Employer / group": "Vermont state government (all three branches)",
                "Status in this workbook": "Included",
                "Why": "DHR publishes all of it on data.vermont.gov",
                "Source": f"{BASE}",
            },
            {
                "Employer / group": "State employees under the Safe at Home Act (address confidentiality)",
                "Status in this workbook": "Missing by design",
                "Why": "State removes them from every dataset (15 V.S.A. §§1150-1160)",
                "Source": "DHR dataset descriptions",
            },
            {
                "Employer / group": "Departments of State's Attorneys and Sheriffs (state-paid staff)",
                "Status in this workbook": "Included",
                "Why": "DHR includes them; county-office staff are county employees",
                "Source": "DHR dataset descriptions",
            },
            {
                "Employer / group": "Vermont municipalities (Burlington, South Burlington, Rutland, Montpelier, etc.)",
                "Status in this workbook": "Not included",
                "Why": "No municipal employee-level dataset on the state portal. Burlington publishes annual Personnel Lists (PDF) and places a 2024 payroll search on the Burlington Free Press site.",
                "Source": "burlingtonvt.gov; databases.burlingtonfreepress.com",
            },
            {
                "Employer / group": "Vermont school districts and supervisory unions",
                "Status in this workbook": "Not included",
                "Why": "No individual payroll published; only grant-level education payments",
                "Source": "Agency of Education grant datasets on data.vermont.gov",
            },
            {
                "Employer / group": "University of Vermont (UVM) and UVM Medical Center",
                "Status in this workbook": "Not included",
                "Why": "UVM publishes summed annual base pay by occupation in PDFs (IRRA 'Annual Lists of Base Pay'), no machine-readable roster",
                "Source": "uvm.edu Office of Institutional Research",
            },
            {
                "Employer / group": "Vermont State Colleges System (VTSU)",
                "Status in this workbook": "Not included",
                "Why": "No open dataset; only third-party mirrors (OpenGovPay, OpenPayrolls)",
                "Source": "opengovpay.com; openpayrolls.com",
            },
            {
                "Employer / group": "County employees (sheriffs' departments, states attorneys, county offices)",
                "Status in this workbook": "Not included",
                "Why": "County payroll is not published anywhere open",
                "Source": "Vermont Association of Counties; county websites",
            },
            {
                "Employer / group": "Vermont National Guard federal technicians and state staff",
                "Status in this workbook": "Not included",
                "Why": "No public employee-level dataset",
                "Source": "vt.policy.ng.mil",
            },
            {
                "Employer / group": "State employee pay grade and step (the pay plan behind the numbers)",
                "Status in this workbook": "Not included",
                "Why": "Spotlight publishes the rate tables on spotlight.vermont.gov ('Employee Base Compensation'); they are not on the open-data portal and the site blocks automated downloads",
                "Source": "spotlight.vermont.gov",
            },
            {
                "Employer / group": "Third-party mirrors of the state data (for cross-checking)",
                "Status in this workbook": "Not included",
                "Why": "Same underlying DHR records; useful for sanity checks only. OpenTheBooks has 156,397 state salary records; OpenPayrolls 34,855 for 2026; OpenGovPay 164 Vermont public employers, 38,757 employees",
                "Source": "openthebooks.com; openpayrolls.com; opengovpay.com; publicaccountability.org",
            },
        ]
    )

    notes = pd.DataFrame(
        [
            ("What this is", "One master workbook of every Vermont state public employee the state publishes: 18 fiscal years of individual pay records (FY2009-FY2026) plus the current monthly snapshot, headcount/FTE and vacant positions."),
            ("Where the data comes from", "data.vermont.gov, the State of Vermont open-data portal, published by the Vermont Department of Human Resources."),
            ("License", "Open Data Commons Open Database License (ODbL). Attribution: Vermont Department of Human Resources."),
            ("Sheets", "Master Index: every Name x Sector x Sub-sector combination, with years seen, job titles, average and maximum compensation. All Records: every source row. Current Salaries 2026-11: the live monthly snapshot. Agencies by Year / Departments by Year: cost summaries. Agencies FY2026: the latest fiscal year ranked. Headcount & FTE, Vacant Positions: staffing. Sources, Coverage Gaps: where the data is and is not."),
            ("Sector and Sub-sector", "Sector = the state Agency (e.g. Agency of Human Services). Sub-sector = the Department inside it (e.g. Health). The monthly salary snapshot has no agency column, so its department is mapped to an agency using the agency/department pairs in the fiscal-year files."),
            ("What counts as one person", "The state publishes no unique employee identifier. In Master Index a 'person' is a Name + Sector + Sub-sector combination. Two different people with the same name in the same department would be merged; one person who changed department appears more than once. Treat it as an index of names, not verified individuals."),
            ("Row counts are not headcount", "A 'Multiple Record' flag marks the same person holding more than one job, title or job type in a year. FY row counts run about 13,200 for about 11-12k people; the monthly snapshot shows about 10,400 active staff."),
            ("What changed over time", "FY2009-FY2014 report pay only (no benefits). From FY2015 the files add Total Benefits. FY2025 onward include Family and Medical Leave Insurance in benefits, which departments did not pay in FY2024, so part of the FY2024-FY2025 benefits jump is a definition change."),
            ("Exclusions", "Employees covered by the Safe at Home Act (15 V.S.A. §§1150-1160) are removed from all state datasets. Headcounts are slightly understated."),
            ("How to rebuild", "Push this repo, or open the Actions tab and run 'Build Vermont employee master workbook'. It downloads the seven datasets and rewrites output/. It also runs automatically on the 2nd of each month, after the state's last-Friday refresh."),
            ("Caveat on the latest year", "The FY2025-2026 file is capped at two fiscal years and gets closed when it reaches five; the state moves to a new file. The build always reads the datasets listed in src/build_master.py, so when the state adds a new ID, add it to FY_DATASETS there."),
        ],
        columns=["Topic", "Detail"],
    )

    return {
        "notes": notes,
        "master": master,
        "current": cur,
        "all_records": all_records,
        "fy_all": fy_all,
        "agencies_year": agencies_year,
        "depts_year": depts_year,
        "latest_agencies": latest_agencies,
        "headcount": headcount,
        "vacancies": vacancies,
        "sources": sources,
        "gaps": gaps,
    }


# ---------------------------------------------------------------------------
# Write the workbook
# ---------------------------------------------------------------------------


def write_workbook(frames: dict[str, pd.DataFrame]) -> pathlib.Path:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    tab_colors = {
        "Start Here": "1F3864",
        "Master Index": "2E75B6",
        "Current Salaries 2026-11": "2E75B6",
        "All Records": "7F7F7F",
        "Agencies by Year": "548235",
        "Departments by Year": "548235",
        "Agencies FY2026": "548235",
        "Headcount & FTE": "BF8F00",
        "Vacant Positions": "BF8F00",
        "Sources": "7030A0",
        "Coverage Gaps": "C00000",
    }

    def style(ws, df: pd.DataFrame, numbers: bool = True) -> None:
        ncols = max(1, len(df.columns))
        for cell in ws[1][:ncols]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        try:
            ws.auto_filter.ref = ws.dimensions
        except Exception:  # noqa: BLE001
            pass
        sample = df.head(3000)
        for i, col in enumerate(df.columns, start=1):
            try:
                longest = int(sample[col].astype(str).str.len().max())
            except Exception:  # noqa: BLE001
                longest = 12
            width = min(55, max(12, longest + 2))
            ws.column_dimensions[get_column_letter(i)].width = width
            if numbers and str(col).startswith(("Pay", "Total", "Avg", "Max", "Salary", "Overtime", "Benefits", "Expenses", "Comp", "Overtime")):
                for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                    for c in row:
                        c.number_format = "#,##0.00"
        ws.row_dimensions[1].height = 30

    xlsx_path = OUT / "Vermont_Public_Employees_Master.xlsx"
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        sheets = [
            ("Start Here", frames["notes"], False),
            ("Master Index", frames["master"], True),
            ("Current Salaries 2026-11", frames["current"], True),
            ("All Records", frames["all_records"], False),
            ("Agencies by Year", frames["agencies_year"], True),
            ("Departments by Year", frames["depts_year"], True),
            ("Agencies FY2026", frames["latest_agencies"], True),
            ("Headcount & FTE", frames["headcount"], True),
            ("Vacant Positions", frames["vacancies"], True),
            ("Sources", frames["sources"], False),
            ("Coverage Gaps", frames["gaps"], False),
        ]
        for name, df, numbers in sheets:
            print(f"writing sheet {name}: {len(df):,} rows")
            df.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.book[name[:31]]
            ws.sheet_properties.tabColor = tab_colors.get(name, "1F3864")
            style(ws, df, numbers=numbers)

    return xlsx_path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> int:
    frames = build()

    csv_path = OUT / "Vermont_Public_Employees_All_Records.csv"
    frames["all_records"].to_csv(csv_path, index=False, encoding="utf-8-sig")

    xlsx_path = write_workbook(frames)

    fy = frames["fy_all"]
    summary = []
    summary.append("Vermont public employee master - build summary")
    summary.append(f"Individual employee-year records (FY2009-FY2026): {len(fy):,}")
    summary.append(f"Fiscal years covered: {int(fy['Fiscal Year'].min())}-{int(fy['Fiscal Year'].max())}")
    summary.append(f"Current monthly snapshot rows: {len(frames['current']):,}")
    summary.append(f"Master Index rows (Name x Sector x Sub-sector): {len(frames['master']):,}")
    summary.append(f"Total Compensation FY2009-2026: ${fy['Total Compensation'].sum():,.2f}")
    summary.append(f"Workbook: {xlsx_path.name} ({xlsx_path.stat().st_size / 1e6:.1f} MB)")
    summary.append(f"Records CSV: {csv_path.name} ({csv_path.stat().st_size / 1e6:.1f} MB)")
    text_out = "\n".join(summary)
    print(text_out)
    (OUT / "build_summary.txt").write_text(text_out + "\n", encoding="utf-8")

    if len(fy) < 200000:
        print("WARNING: fewer records than expected - a source may have failed to download.")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

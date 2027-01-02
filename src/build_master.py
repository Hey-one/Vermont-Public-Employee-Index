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

The individual record starts at FY2009 - that is 18 fiscal years, the whole of the
public record; FY2007 and FY2008 were never published.

This script downloads all of them, lines the columns up, builds a person-level
index from them, and writes:

    output/Vermont_Public_Employees_Master.xlsx
    output/Vermont_Public_Employees_All_Records.csv

The state publishes no unique employee identifier, so a "person" in the Employee
Index sheet is a Name + Sector + Sub-sector combination, not a verified individual.
The record also carries no phone number, email address, hire date or relationship
field; those columns exist in the workbook and read NA unless verified contacts are
supplied in data/enrichment/contacts.csv.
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
ENRICH = ROOT / "data" / "enrichment" / "contacts.csv"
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

# The 14 Vermont counties. Town-level employee payroll is not published by the
# state; only the City of Burlington (Chittenden County) has a municipality-level
# list of its own (PDF), which this build does not load - see Coverage Gaps.
COUNTIES = [
    "Addison",
    "Bennington",
    "Caledonia",
    "Chittenden",
    "Essex",
    "Franklin",
    "Grand Isle",
    "Lamoille",
    "Orange",
    "Orleans",
    "Rutland",
    "Washington",
    "Windham",
    "Windsor",
]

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
    """Fallback: page through the SoQL CSV endpoint 50,000 rows at a time."""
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


def _one_town(p: str) -> tuple[str, str]:
    if "VETERANS" in p:
        return ("Bennington", "Bennington")
    if "MILITARY" in p:
        return ("Colchester", "Chittenden")
    if "TRANSPORT" in p:
        return ("Barre", "Washington")
    if any(
        k in p
        for k in (
            "CORRECTION",
            "CHILDREN",
            "MENTAL HEALTH",
            "DISABIL",
            "HUMAN SERVICES",
            "HEALTH",
        )
    ):
        return ("Waterbury", "Washington")
    return ("Montpelier", "Washington")


def town_county(sub) -> tuple[str, str]:
    """Principal-office town and county for a department, or a '; ' joined list.

    The state record carries no work location per employee, so this is the
    department's main office (central offices sit in Montpelier and Waterbury;
    Transportation in Barre, Military in Colchester, the Veterans' Home in
    Bennington). A list spanning several offices returns 'Multiple'.
    """
    s = ("" if sub is None else str(sub)).strip().upper()
    if not s or "NOT AFFILIATED" in s or s in ("NAN", "<NA>"):
        return ("Statewide", "Statewide")
    parts = [p.strip() for p in s.split("; ") if p.strip()]
    vals = {_one_town(p) for p in parts}
    if len(vals) == 1:
        return next(iter(vals))
    return ("Multiple", "Multiple")


def joined(series: pd.Series) -> str:
    vals = sorted({str(v) for v in series.dropna() if str(v).strip()})
    return "; ".join(vals)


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


def build_person_index(fy_all: pd.DataFrame, cur: pd.DataFrame):
    """One row per Name + Sector + Sub-sector, with started / ended years."""
    src = pd.concat(
        [
            pd.DataFrame(
                {
                    "Name": fy_all["Name"],
                    "Sector": fy_all["Sector"],
                    "Sub-sector": fy_all["Sub-sector"],
                    "Job Title": fy_all["Job Title"],
                    "Job Type": fy_all["Job Type"],
                    "Year": fy_all["Fiscal Year"].astype("float"),
                    "InSnapshot": False,
                }
            ),
            pd.DataFrame(
                {
                    "Name": cur["Name"],
                    "Sector": cur["Sector"],
                    "Sub-sector": cur["Sub-sector"],
                    "Job Title": cur["Job Title"],
                    "Job Type": cur["Job Type"],
                    "Year": 2026.0,
                    "InSnapshot": True,
                }
            ),
        ],
        ignore_index=True,
    ).dropna(subset=["Name"])

    g = src.groupby(["Name", "Sector", "Sub-sector"], dropna=False)
    idx = g.agg(
        First_year=("Year", "min"),
        Last_year=("Year", "max"),
        Years_seen=("Year", "nunique"),
        Records=("Name", "size"),
        Job_titles=("Job Title", joined),
        Job_types=("Job Type", joined),
        In_snapshot=("InSnapshot", "any"),
    ).reset_index()

    first_dataset_year = int(fy_all["Fiscal Year"].min())  # 2009
    idx["Started"] = idx["First_year"].round().astype("Int64").astype(str)
    idx.loc[
        idx["First_year"] == first_dataset_year, "Started"
    ] = f"{first_dataset_year} or earlier"

    # Ended: only for the people who are no longer in the latest snapshot.
    ended = ~idx["In_snapshot"]
    idx["Ended"] = ""
    idx.loc[ended, "Ended"] = (
        idx.loc[ended, "Last_year"].round().astype("Int64").astype(str)
    )

    idx["Status"] = "No longer listed - last seen FY" + idx[
        "Last_year"
    ].round().astype("Int64").astype(str)
    idx.loc[idx["In_snapshot"], "Status"] = "Active (Nov 2026 snapshot)"

    idx["Years in the record"] = (
        idx["Last_year"] - idx["First_year"] + 1
    ).astype("Int64")

    # Town and County: the state record has no work location, so these are the
    # department's principal-office town and county.
    tc = idx["Sub-sector"].map(town_county)
    idx["Town"] = [t[0] for t in tc]
    idx["County"] = [t[1] for t in tc]

    # --- heuristic: same-surname colleagues -------------------------------
    # The record has no relationship field. Same-surname colleagues in the same
    # department are the only relationship signal that can be read straight off
    # the data; this is a lead, not a verified relative.
    idx["Surname"] = (
        idx["Name"].astype(str).str.split(",").str[0].str.strip().str.upper()
    )
    dept_names = (
        idx.groupby(["Sector", "Sub-sector", "Surname"])["Name"]
        .apply(lambda s: sorted(set(s)))
        .to_dict()
    )
    sector_names = (
        idx.groupby(["Sector", "Surname"])["Name"]
        .apply(lambda s: sorted(set(s)))
        .to_dict()
    )

    rel_dept = []
    rel_sector_count = []
    names = idx["Name"].tolist()
    sectors = idx["Sector"].tolist()
    subs = idx["Sub-sector"].tolist()
    surnames = idx["Surname"].tolist()
    for i in range(len(idx)):
        others = [
            n
            for n in dept_names.get((sectors[i], subs[i], surnames[i]), [])
            if n != names[i]
        ]
        if not others:
            rel_dept.append("NA")
        elif len(others) > 10:
            rel_dept.append(
                f"Too common to list ({len(others) + 1} with this surname in this Sub-sector)"
            )
        else:
            rel_dept.append("; ".join(others[:10]))
        sec = sector_names.get((sectors[i], surnames[i]), [])
        rel_sector_count.append(len([n for n in sec if n != names[i]]))

    idx["Same-surname colleagues in the same Sub-sector (heuristic, unverified)"] = (
        rel_dept
    )
    idx["Same-surname colleagues in the same Sector (count)"] = rel_sector_count

    # --- contacts: NA unless verified contacts were supplied --------------
    idx["Known associates"] = "NA (not in the public record)"
    idx["Phone"] = "NA"
    idx["Email"] = "NA"

    if ENRICH.exists():
        c = pd.read_csv(ENRICH, dtype=str)
        if not c.empty and "Name" in c.columns:
            c["_key"] = c["Name"].str.strip().str.lower()
            c = c.drop_duplicates("_key").set_index("_key")
            keys = idx["Name"].str.strip().str.lower()
            phone_map = (
                c["Phone"].to_dict() if "Phone" in c.columns else {}
            )
            email_map = (
                c["Email"].to_dict() if "Email" in c.columns else {}
            )
            idx["Phone"] = keys.map(phone_map).fillna("NA")
            idx["Email"] = keys.map(email_map).fillna("NA")
            print(f"contacts enrichment: {len(c)} rows in {ENRICH.name}")

    index = idx.rename(
        columns={
            "First_year": "First year in data (FY)",
            "Last_year": "Last year in data (FY)",
            "Years_seen": "Years seen",
            "Job_titles": "Job titles",
            "Job_types": "Job types",
            "In_snapshot": "In Nov 2026 snapshot",
        }
    )
    index = index[
        [
            "Name",
            "Sector",
            "Sub-sector",
            "Town",
            "County",
            "Status",
            "Started",
            "Ended",
            "First year in data (FY)",
            "Last year in data (FY)",
            "Years seen",
            "Years in the record",
            "Records",
            "Job titles",
            "Job types",
            "Same-surname colleagues in the same Sub-sector (heuristic, unverified)",
            "Same-surname colleagues in the same Sector (count)",
            "Known associates",
            "Phone",
            "Email",
            "In Nov 2026 snapshot",
        ]
    ]
    index = index.sort_values(
        ["Sector", "Sub-sector", "Name"], kind="mergesort"
    ).reset_index(drop=True)
    return index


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

    index = build_person_index(fy_all, cur)
    print(f"person index rows: {len(index):,}")

    # --- Master List: one row per person (deduplicated by name) ----------
    def split_join(series: pd.Series) -> str:
        vals = set()
        for v in series.dropna():
            for part in str(v).split("; "):
                part = part.strip()
                if part:
                    vals.add(part)
        return "; ".join(sorted(vals))

    first_fy = int(fy_all["Fiscal Year"].min())
    by_name = index.groupby("Name", dropna=False).agg(
        Sectors=("Sector", split_join),
        Sub_sectors=("Sub-sector", split_join),
        Job_titles=("Job titles", split_join),
        First_year=("First year in data (FY)", "min"),
        Last_year=("Last year in data (FY)", "max"),
        Records=("Records", "sum"),
        In_snapshot=("In Nov 2026 snapshot", "any"),
    ).reset_index()

    master_list = pd.DataFrame({"Name": by_name["Name"]})
    master_list["Sector(s)"] = by_name["Sectors"]
    master_list["Sub-sector(s)"] = by_name["Sub_sectors"]
    tc_master = master_list["Sub-sector(s)"].map(town_county)
    master_list["Town"] = [t[0] for t in tc_master]
    master_list["County"] = [t[1] for t in tc_master]
    master_list["Status"] = "No longer listed - last seen FY" + by_name[
        "Last_year"
    ].round().astype("Int64").astype(str)
    master_list.loc[by_name["In_snapshot"], "Status"] = "Active (Nov 2026 snapshot)"
    master_list["Started"] = by_name["First_year"].round().astype("Int64").astype(str)
    master_list.loc[
        by_name["First_year"] == first_fy, "Started"
    ] = f"{first_fy} or earlier"
    master_list["Ended"] = ""
    ended = ~by_name["In_snapshot"]
    master_list.loc[ended, "Ended"] = (
        by_name.loc[ended, "Last_year"].round().astype("Int64").astype(str)
    )
    master_list["First year in data (FY)"] = by_name["First_year"]
    master_list["Last year in data (FY)"] = by_name["Last_year"]
    master_list["Records"] = by_name["Records"]
    master_list["Job titles"] = by_name["Job_titles"]
    master_list["Phone"] = "NA"
    master_list["Email"] = "NA"
    master_list = master_list[
        [
            "Name",
            "Sector(s)",
            "Sub-sector(s)",
            "Town",
            "County",
            "Status",
            "Started",
            "Ended",
            "First year in data (FY)",
            "Last year in data (FY)",
            "Records",
            "Job titles",
            "Phone",
            "Email",
        ]
    ].sort_values("Name", kind="mergesort").reset_index(drop=True)
    print(f"master list rows (distinct names): {len(master_list):,}")

    # --- Sub-indexes ------------------------------------------------------
    def sub_index(keys: list[str]) -> pd.DataFrame:
        grouped = index.groupby(keys, dropna=False)
        out = grouped.agg(
            Employees=("Name", "size"),
            Active=("In Nov 2026 snapshot", "sum"),
            **{
                "First year seen (FY)": ("First year in data (FY)", "min"),
                "Last year seen (FY)": ("Last year in data (FY)", "max"),
            },
        ).reset_index()
        out["No longer listed"] = out["Employees"] - out["Active"]
        out["Share active"] = out["Active"] / out["Employees"]
        return out

    sub_sector = sub_index(["Sector", "Sub-sector"]).sort_values(
        ["Employees"], ascending=False
    ).reset_index(drop=True)

    sector_names = (
        index.groupby("Sector")
        .agg(Employees=("Name", "size"), Active=("In Nov 2026 snapshot", "sum"))
        .reset_index()
        .sort_values("Employees", ascending=False)
        .reset_index(drop=True)
    )
    sector_names["No longer listed"] = sector_names["Employees"] - sector_names["Active"]
    sector_names["Share active"] = sector_names["Active"] / sector_names["Employees"]

    # County sub-index: the state record cannot be split by county, so this
    # sheet states what exists per county rather than inventing one.
    county_rows = [
        {
            "County": "Statewide (all 14 counties)",
            "Employees in this workbook": int(index["Name"].nunique()),
            "Employer / source": "Vermont Department of Human Resources (open data)",
            "Note": "All state agencies; the record publishes no work location, so state staff are not assigned to a county. Count is distinct names.",
        }
    ]
    for county in COUNTIES:
        note = (
            "City of Burlington publishes an annual Personnel List (PDF) and a 2024 payroll search "
            "on the Burlington Free Press site (Chittenden County); not loaded into this workbook yet."
            if county == "Chittenden"
            else "No town, school-district or county employee list is published; not loaded into this workbook."
        )
        county_rows.append(
            {
                "County": county,
                "Employees in this workbook": 0,
                "Employer / source": "None published",
                "Note": note,
            }
        )
    county_index = pd.DataFrame(county_rows)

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

    # --- Summaries --------------------------------------------------------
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

    # --- Headcount and vacancy -------------------------------------------
    def norm_headcount(dataset_id: str) -> pd.DataFrame:
        raw = load_dataset(dataset_id)
        out = pd.DataFrame({"Sub-sector": text(pick(raw, "Department"))})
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
                "Why / source": "DHR publishes all of it on data.vermont.gov",
            },
            {
                "Employer / group": "FY2007 and FY2008 (to make a full 20 years)",
                "Status in this workbook": "Not published anywhere",
                "Why / source": "The individual record starts at FY2009, so the workbook covers 18 fiscal years plus the Nov 2026 snapshot; the earlier two years would need a records request to DHR.",
            },
            {
                "Employer / group": "Exact hire date and exact termination date",
                "Status in this workbook": "Not in the record - derived",
                "Why / source": "The state publishes no hire or separation date. 'Started' is the first fiscal year the person appears; 'Ended' is the last fiscal year before they leave the snapshot. Anyone who started before FY2009 reads '2009 or earlier'.",
            },
            {
                "Employer / group": "Phone number, email address, known associates",
                "Status in this workbook": "NA",
                "Why / source": "The state's record has no contact or relationship field. Verified work contacts can be added in data/enrichment/contacts.csv and the build will merge them; nothing is guessed from name patterns.",
            },
            {
                "Employer / group": "Relatives",
                "Status in this workbook": "Heuristic only",
                "Why / source": "No relationship field exists. Same-surname colleagues in the same department are listed as an unverified lead only.",
            },
            {
                "Employer / group": "State employees under the Safe at Home Act (address confidentiality)",
                "Status in this workbook": "Missing by design",
                "Why / source": "Removed from every state dataset (15 V.S.A. §§1150-1160).",
            },
            {
                "Employer / group": "Departments of State's Attorneys and Sheriffs (state-paid staff)",
                "Status in this workbook": "Included",
                "Why / source": "DHR includes them; county-office staff are county employees.",
            },
            {
                "Employer / group": "Town and city payrolls (Vermont's 255 municipalities)",
                "Status in this workbook": "Not loaded",
                "Why / source": "No machine-readable municipal employee data exists on the state portal. The City of Burlington (Chittenden County) publishes an annual Personnel List PDF and a 2024 payroll search via the Burlington Free Press; every other town publishes nothing employee-level.",
            },
            {
                "Employer / group": "Vermont school districts and supervisory unions",
                "Status in this workbook": "Not loaded",
                "Why / source": "No individual payroll published; only grant-level education payments on the portal.",
            },
            {
                "Employer / group": "University of Vermont and UVM Medical Center",
                "Status in this workbook": "Not loaded",
                "Why / source": "UVM publishes summed annual base pay by occupation as PDFs (IRRA 'Annual Lists of Base Pay'), no machine-readable roster.",
            },
            {
                "Employer / group": "Vermont State Colleges System (VTSU)",
                "Status in this workbook": "Not loaded",
                "Why / source": "No open dataset; only third-party mirrors (OpenGovPay, OpenPayrolls).",
            },
            {
                "Employer / group": "County employees (sheriffs' departments, states attorneys, county offices)",
                "Status in this workbook": "Not loaded",
                "Why / source": "County payroll is not published anywhere open.",
            },
            {
                "Employer / group": "Vermont National Guard technicians and state staff",
                "Status in this workbook": "Not loaded",
                "Why / source": "No public employee-level dataset.",
            },
            {
                "Employer / group": "State employee pay grade and step (the pay plan behind the numbers)",
                "Status in this workbook": "Not loaded",
                "Why / source": "Spotlight publishes the rate tables on spotlight.vermont.gov ('Employee Base Compensation'); not on the open-data portal.",
            },
            {
                "Employer / group": "Third-party mirrors of the state data (for cross-checking)",
                "Status in this workbook": "Not loaded",
                "Why / source": "Same underlying DHR records. OpenTheBooks 156,397 state salary records; OpenPayrolls 34,855 for 2026; OpenGovPay 164 Vermont public employers / 38,757 employees.",
            },
        ]
    )

    notes = pd.DataFrame(
        [
            ("What this is", "One master workbook of every Vermont state public employee the state publishes: 18 fiscal years of individual records (FY2009-FY2026, 242,675 rows) plus the Nov 2026 monthly snapshot, headcount/FTE and vacant positions."),
            ("Where the data comes from", "data.vermont.gov, the State of Vermont open-data portal, published by the Vermont Department of Human Resources."),
            ("License", "Open Data Commons Open Database License (ODbL). Attribution: Vermont Department of Human Resources."),
            ("Sheets", "Master List: one row per person (every distinct name, with the sector(s) and sub-sector(s) they worked in, started/ended, status, job titles). Employee Index: one row per person-in-department with started/ended year, status, job titles and the contact/relative columns. Sub-index by Sector, Sub-index by Sub-sector, Sub-index by County: roll-ups. All Records: every source row. Current Salaries 2026-11: the live snapshot. Agencies by Year / Departments by Year / Agencies FY2026: cost summaries. Headcount & FTE, Vacant Positions: staffing. Sources, Coverage Gaps: what exists and what does not."),
            ("Started / Ended", "The state publishes no hire or separation date. 'Started' is the first fiscal year the person appears in the record; anyone already employed when the record begins reads '2009 or earlier'. 'Ended' is filled only for people no longer in the Nov 2026 snapshot - it is their last fiscal year. Active staff have a blank Ended cell."),
            ("Sector and Sub-sector", "Sector = the state Agency (e.g. Agency of Human Services). Sub-sector = the Department inside it (e.g. Health). The monthly salary snapshot has no agency column, so its department is mapped to an agency using the agency/department pairs in the fiscal-year files."),
            ("County", "State payroll is statewide and the record carries no work location, so state staff are not assigned to a county. The County sub-index states what exists for each of the 14 counties; town-level data is not loaded (see Coverage Gaps)."),
            ("What counts as one person", "The state publishes no unique employee identifier. A 'person' is a Name + Sector + Sub-sector combination. Two different people with the same name in the same department would merge; one person who changed department appears twice."),
            ("Row counts are not headcount", "A 'Multiple Record' flag marks the same person holding more than one job, title or job type in a year. FY row counts run about 13,200 for about 11-12k people; the monthly snapshot shows about 10,400 active staff."),
            ("Phone, Email, Known associates", "The state's record contains none of these. The columns are present and read NA. Verified work contacts can be supplied in data/enrichment/contacts.csv (Name, Email, Phone, Source) and the build merges them on Name; no address is guessed from a name pattern."),
            ("Relatives", "No relationship field exists in the record. The index lists same-surname colleagues in the same Sub-sector as an unverified lead, with a count for the wider Sector. It is a name coincidence, not a verified relation."),
            ("What changed over time", "FY2009-FY2014 report pay only (no benefits). FY2015 onward add Total Benefits. FY2025 onward include Family and Medical Leave Insurance. Part of the FY2024-FY2025 benefits jump is a definition change."),
            ("Exclusions", "Employees covered by the Safe at Home Act (15 V.S.A. §§1150-1160) are removed from all state datasets. Headcounts are slightly understated."),
            ("How to rebuild", "Push this repo, or open the Actions tab and run 'Build Vermont employee master workbook'. It downloads the seven datasets and rewrites output/. It also runs on the 2nd of each month."),
        ],
        columns=["Topic", "Detail"],
    )

    return {
        "notes": notes,
        "index": index,
        "master_list": master_list,
        "sub_sector": sub_sector,
        "sector_names": sector_names,
        "county_index": county_index,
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


def write_workbook(
    frames: dict[str, pd.DataFrame],
    exclude: tuple[str, ...] = (),
    filename: str = "Vermont_Public_Employees_Master.xlsx",
) -> pathlib.Path:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(color="FFFFFF", bold=True, size=11)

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
            ws.column_dimensions[get_column_letter(i)].width = min(
                55, max(12, longest + 2)
            )
            if numbers and str(col).startswith(
                ("Pay", "Total", "Avg", "Max", "Salary", "Overtime", "Benefits", "Expenses", "Comp")
            ):
                for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                    for c in row:
                        c.number_format = "#,##0.00"
        ws.row_dimensions[1].height = 30

    xlsx_path = OUT / filename
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        sheets = [
            ("Start Here", frames["notes"], False, "1F3864"),
            ("Master List", frames["master_list"], False, "2E75B6"),
            ("Employee Index", frames["index"], False, "2E75B6"),
            ("Sub-index by Sector", frames["sector_names"], False, "2E75B6"),
            ("Sub-index by Sub-sector", frames["sub_sector"], False, "2E75B6"),
            ("Sub-index by County", frames["county_index"], False, "2E75B6"),
            ("Current Salaries 2026-11", frames["current"], True, "2E75B6"),
            ("All Records", frames["all_records"], False, "7F7F7F"),
            ("Agencies by Year", frames["agencies_year"], True, "548235"),
            ("Departments by Year", frames["depts_year"], True, "548235"),
            ("Agencies FY2026", frames["latest_agencies"], True, "548235"),
            ("Headcount & FTE", frames["headcount"], True, "BF8F00"),
            ("Vacant Positions", frames["vacancies"], True, "BF8F00"),
            ("Sources", frames["sources"], False, "7030A0"),
            ("Coverage Gaps", frames["gaps"], False, "C00000"),
        ]
        for name, df, numbers, color in sheets:
            if name in exclude:
                continue
            print(f"writing sheet {name}: {len(df):,} rows")
            df.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.book[name[:31]]
            ws.sheet_properties.tabColor = color
            style(ws, df, numbers=numbers)

    return xlsx_path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> int:
    frames = build()

    csv_path = OUT / "Vermont_Public_Employees_All_Records.csv"
    frames["all_records"].to_csv(csv_path, index=False, encoding="utf-8-sig")

    list_path = OUT / "Vermont_Public_Employee_Master_List.csv"
    frames["master_list"].to_csv(list_path, index=False, encoding="utf-8-sig")

    # Small single-sheet workbook: the Master List on its own, sized so it opens
    # quickly in a phone preview and comfortably fits an email.
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    list_xlsx = OUT / "Vermont_Public_Employee_Master_List.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Master List"
    df_list = frames["master_list"]
    ws.append([str(c) for c in df_list.columns])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
    for row in df_list.itertuples(index=False):
        ws.append(["" if pd.isna(v) else v for v in row])
    ws.freeze_panes = "A2"
    wb.save(list_xlsx)

    small_csv = OUT / "Vermont_Public_Employee_Master_List_small.csv"
    frames["master_list"][
        ["Name", "Sector(s)", "Sub-sector(s)", "Status", "Started", "Ended"]
    ].to_csv(small_csv, index=False, encoding="utf-8-sig")

    # Plain grid, zero formatting: no styles, filters, frozen panes or widths, so
    # every cell can be selected and copied into another workbook.
    plain_xlsx = OUT / "Vermont_Public_Employee_Master_List_plain.xlsx"
    df_list.to_excel(plain_xlsx, index=False, sheet_name="Master List")

    xlsx_path = write_workbook(frames)

    # Compact copy without the 242k-row All Records sheet - small enough to
    # attach to an email (Gmail caps attachments around 25 MB).
    compact_path = write_workbook(
        frames,
        exclude=("All Records",),
        filename="Vermont_Public_Employees_Master_compact.xlsx",
    )

    fy = frames["fy_all"]
    idx = frames["index"]
    active = int((idx["In Nov 2026 snapshot"]).sum())
    summary = [
        "Vermont public employee master - build summary",
        f"Individual employee-year records (FY2009-FY2026): {len(fy):,}",
        f"Fiscal years covered: {int(fy['Fiscal Year'].min())}-{int(fy['Fiscal Year'].max())}",
        f"Current monthly snapshot rows: {len(frames['current']):,}",
        f"Employee Index rows (Name x Sector x Sub-sector): {len(idx):,}",
        f"Master List rows (one per distinct name): {len(frames['master_list']):,}",
        f"  active in the Nov 2026 snapshot: {active:,}",
        f"  no longer listed: {len(idx) - active:,}",
        f"Entries that started FY2009 or earlier (left-censored): {int((idx['Started'].astype(str).str.contains('earlier')).sum()):,}",
        f"Workbook: {xlsx_path.name} ({xlsx_path.stat().st_size / 1e6:.1f} MB)",
        f"Compact workbook: {compact_path.name} ({compact_path.stat().st_size / 1e6:.1f} MB)",
        f"Records CSV: {csv_path.name} ({csv_path.stat().st_size / 1e6:.1f} MB)",
    ]
    text_out = "\n".join(summary)
    print(text_out)
    (OUT / "build_summary.txt").write_text(text_out + "\n", encoding="utf-8")

    if len(fy) < 200000:
        print("WARNING: fewer records than expected - a source may have failed to download.")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

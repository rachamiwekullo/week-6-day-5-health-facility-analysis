from pathlib import Path

import pandas as pd


SCRIPT_DIR = Path(__file__).resolve().parent
FILE_PATH = SCRIPT_DIR / "Health.xlsx"

EXPECTED_47_COUNTIES = [
    "Baringo", "Bomet", "Bungoma", "Busia", "Elgeyo-Marakwet", "Embu",
    "Garissa", "Homa Bay", "Isiolo", "Kajiado", "Kakamega", "Kericho",
    "Kiambu", "Kilifi", "Kirinyaga", "Kisii", "Kisumu", "Kitui",
    "Kwale", "Laikipia", "Lamu", "Machakos", "Makueni", "Mandera",
    "Marsabit", "Meru", "Migori", "Mombasa", "Murang'a", "Nairobi",
    "Nakuru", "Nandi", "Narok", "Nyamira", "Nyandarua", "Nyeri",
    "Samburu", "Siaya", "Taita-Taveta", "Tana River", "Tharaka-Nithi",
    "Trans Nzoia", "Turkana", "Uasin Gishu", "Vihiga", "Wajir",
    "West Pokot",
]


def load_first_sheet(file_path: str) -> tuple[pd.DataFrame, str, list[str]]:
    """Inspect Excel workbook sheets and load the first sheet."""
    excel_file = pd.ExcelFile(file_path)
    sheet_names = excel_file.sheet_names
    first_sheet = sheet_names[0]
    df = pd.read_excel(excel_file, sheet_name=first_sheet)
    return df, first_sheet, sheet_names


def run_consistency_and_gap_checks(df: pd.DataFrame, county_col: str, facility_col: str, share_col: str | None = None) -> dict:
    """Run structural, completeness, and numerical consistency checks."""
    report = {}

    # 1. Missing / null values per column
    report["null_counts"] = df.isna().sum().to_dict()
    report["rows_with_any_null"] = df[df.isna().any(axis=1)]

    # 2. Clean county names (trim extra spaces, collapse multiple spaces)
    cleaned_counties = (
        df[county_col]
        .astype(str)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
    )
    county_aliases = {
        "elegeyo-marakwet": "Elgeyo-Marakwet",
        "elgeyo marakwet": "Elgeyo-Marakwet",
        "taita taveta": "Taita-Taveta",
        "tharaka - nithi": "Tharaka-Nithi",
        "tharaka nithi": "Tharaka-Nithi",
    }
    cleaned_counties = cleaned_counties.apply(
        lambda county: county_aliases.get(county.lower(), county)
    )
    df = df.copy()
    df["_clean_county"] = cleaned_counties

    # 3. Duplicate or unrecognized county names
    duplicates = df[df.duplicated(subset=["_clean_county"], keep=False)]
    report["duplicate_counties"] = duplicates

    present_set = set(df["_clean_county"])
    expected_set = set(EXPECTED_47_COUNTIES)
    report["missing_counties"] = sorted(expected_set - present_set)
    report["unexpected_or_variant_names"] = sorted(present_set - expected_set)

    # 4. Facility count data types and range checks
    facilities_numeric = pd.to_numeric(df[facility_col], errors="coerce")
    report["non_numeric_facility_rows"] = df[facilities_numeric.isna() & df[facility_col].notna()]
    report["zero_or_negative_facilities"] = df[facilities_numeric <= 0]

    total_facilities = facilities_numeric.sum()
    report["total_facilities_47_counties"] = total_facilities

    # 5. Percentage share consistency check (if a share column exists)
    if share_col and share_col in df.columns:
        share_numeric = pd.to_numeric(df[share_col], errors="coerce")
        raw_share_sum = share_numeric.sum()
        recomputed_share = (facilities_numeric / total_facilities) * 100

        df["_recomputed_share_pct"] = recomputed_share.round(2)
        df["_share_diff_pct_pts"] = (share_numeric - recomputed_share).round(2)

        # Estimate what total denominator the raw percentage implies
        implied_totals = (facilities_numeric / (share_numeric / 100)).round(0)
        df["_implied_denominator"] = implied_totals

        report["raw_share_sum_pct"] = round(float(raw_share_sum), 2)
        report["share_sum_gap_from_100_pct"] = round(float(100.0 - raw_share_sum), 2)
        report["share_audit_preview"] = df[
            [county_col, facility_col, share_col, "_recomputed_share_pct", "_share_diff_pct_pts", "_implied_denominator"]
        ]

    return report


if __name__ == "__main__":
    if not FILE_PATH.exists():
        candidates = [path for path in SCRIPT_DIR.glob("*.xlsx") if path.stem.lower() == "health"]
        if not candidates:
            raise FileNotFoundError(f"Could not find health.xlsx in {SCRIPT_DIR}")
        FILE_PATH = candidates[0]

    raw_df, active_sheet, all_sheets = load_first_sheet(FILE_PATH)

    print(f"Sheets found: {all_sheets} | Using sheet: '{active_sheet}'")
    print(f"Shape: {raw_df.shape[0]} rows x {raw_df.shape[1]} columns")
    print(f"Columns: {list(raw_df.columns)}\n")

    COUNTY_COL = "County" if "County" in raw_df.columns else raw_df.columns[0]
    FACILITY_COL = "Value" if "Value" in raw_df.columns else raw_df.columns[1]
    SHARE_COL = "Share" if "Share" in raw_df.columns else None

    audit = run_consistency_and_gap_checks(raw_df, COUNTY_COL, FACILITY_COL, SHARE_COL)

    print("--- 1. Missing / Null Values ---")
    print(audit["null_counts"])

    print("\n--- 2. County Coverage Gaps ---")
    print("Missing expected counties:", audit["missing_counties"])
    print("Unmatched/variant county labels:", audit["unexpected_or_variant_names"])
    print("Duplicate county rows:", len(audit["duplicate_counties"]))

    print("\n--- 3. Facility Count Checks ---")
    print("Total facilities:", audit["total_facilities_47_counties"])
    print("Zero or negative facility rows:", len(audit["zero_or_negative_facilities"]))
    print("Non-numeric facility rows:", len(audit["non_numeric_facility_rows"]))

    if "raw_share_sum_pct" in audit:
        print("\n--- 4. Share Column Audit ---")
        print(f"Raw percentage sum: {audit['raw_share_sum_pct']}% (Gap from 100%: {audit['share_sum_gap_from_100_pct']} pts)")
        print(audit["share_audit_preview"].head(10).to_string(index=False))

"""
Kenya Health Facility Network, 2024: cleaning, KPIs and bar charts.

Usage:
    python tire.py [path/to/Health.xlsx] [output_dir]

Requires: pandas, numpy, matplotlib, openpyxl
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

SCRIPT_DIR = Path(__file__).resolve().parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else SCRIPT_DIR / "Health.xlsx"
OUT = Path(sys.argv[2]) if len(sys.argv) > 2 else SCRIPT_DIR / "output"
OUT.mkdir(parents=True, exist_ok=True)

# Counties whose counts are implausibly low (12-36 facilities each); excluded from KPIs.
INCOMPLETE = ["Baringo", "Nairobi", "Nyeri", "Nakuru", "Kisumu"]

# ------------------------------------------------------------------ 1. LOAD & CLEAN
raw = pd.read_excel(SRC)
df = raw.drop_duplicates().copy()  # removes the duplicated Taita Taveta block

df["County"] = (
    df["County"].str.strip()
    .replace({"elegeyo-marakwet": "Elgeyo-Marakwet", "tharaka - nithi": "Tharaka-Nithi"})
)
df["Facility Type"] = (
    df["Facility Type"].str.strip()
    .replace({
        "Medical Center": "Medical Centre",
        "Basic Health Centre": "Health Centre",
        "Primary care hospitals": "Primary Care Hospitals",
    })
)
df["L"] = df["Level"].str.extract(r"(\d)").astype(int)  # numeric KEPH level

print(f"Rows: {len(raw)} raw -> {len(df)} after removing duplicates")
print(f"Facilities: {raw['Value'].sum():,} raw -> {df['Value'].sum():,} cleaned")

# ------------------------------------------------------------------ 2. COUNTY TABLE
county = df.pivot_table(index="County", columns="L", values="Value",
                        aggfunc="sum", fill_value=0)
county.columns = [f"L{i}" for i in county.columns]
county["Total"] = county.sum(axis=1)
county["Primary"] = county["L2"] + county["L3"]            # Level 2-3
county["Hospitals"] = county["L4"] + county["L5"] + county["L6"]  # Level 4+
county["HigherTier"] = county["L5"] + county["L6"]
county["Ratio"] = county["Primary"] / county["Hospitals"].replace(0, np.nan)
county["L2share"] = county["L2"] / county["Total"] * 100

cc = county[~county.index.isin(INCOMPLETE)].copy()  # complete-data counties only

# ------------------------------------------------------------------ 3. KPIs
kpi = {
    "counties_analysed": len(cc),
    "facilities_analysed": int(cc["Total"].sum()),
    # KPI 1: referral load = (Level 2+3) / (Level 4+)
    "referral_load_ratio": cc["Primary"].sum() / cc["Hospitals"].sum(),
    "referral_load_median_county": cc["Ratio"].median(),
    "counties_above_25_to_1": list(cc.index[cc["Ratio"] > 25]),
    # KPI 2: counties with no Level 5 or 6 hospital
    "coverage_gap_pct": (cc["HigherTier"] == 0).mean() * 100,
    "counties_without_L5_L6": int((cc["HigherTier"] == 0).sum()),
    # KPI 3: Level 2 dependence
    "level2_share_pct": cc["L2"].sum() / cc["Total"].sum() * 100,
    "counties_L2_share_83_plus": list(cc.index[cc["L2share"] >= 83]),
}
print("\nKPIs")
for k, v in kpi.items():
    print(f"  {k}: {v:.1f}" if isinstance(v, float) else f"  {k}: {v}")

county.to_csv(OUT / "county_table.csv")

# ------------------------------------------------------------------ 4. CHARTS
NAVY, TEAL, AMBER, RED = "#12403C", "#1F8A70", "#E0A526", "#C0392B"
plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False, "font.size": 11})
title_kw = dict(loc="left", fontweight="bold", color=NAVY)

# Chart 1: referral load, 8 heaviest counties
w = cc.sort_values("Ratio", ascending=False).head(8).iloc[::-1]
fig, ax = plt.subplots(figsize=(8, 3.5))
ax.barh(w.index, w["Ratio"].clip(upper=60), color=[RED if r > 25 else AMBER for r in w["Ratio"]])
for i, (name, r) in enumerate(zip(w.index, w["Ratio"])):
    note = " (bar cut at 60)" if r > 60 else ""
    ax.text(min(r, 60) + 0.8, i, f"{r:.0f}:1{note}", va="center", fontsize=10)
ax.axvline(kpi["referral_load_ratio"], color=NAVY, ls="--", lw=1.2)
ax.text(kpi["referral_load_ratio"] + 0.5, -0.75, f"National {kpi['referral_load_ratio']:.1f}:1",
        color=NAVY, fontsize=9)
ax.set_xlim(0, 80)
ax.set_xlabel("Level 2-3 facilities per Level 4+ hospital")
ax.set_title("Which counties have the heaviest referral load?", **title_kw)
plt.tight_layout(); plt.savefig(OUT / "chart1_referral_load.png", dpi=200); plt.close()

# Chart 2: hospital pyramid (Level 4 / 5 / 6)
lv = pd.Series({"Level 4\n(primary hospitals)": cc["L4"].sum(),
                "Level 5\n(secondary)": cc["L5"].sum(),
                "Level 6\n(tertiary)": cc["L6"].sum()})
fig, ax = plt.subplots(figsize=(8, 3.2))
bars = ax.bar(lv.index, lv.values, color=[TEAL, AMBER, RED])
for b, v in zip(bars, lv.values):
    ax.text(b.get_x() + b.get_width() / 2, v + 12, f"{int(v)}", ha="center", fontweight="bold")
ax.set_ylabel(f"Hospitals ({len(cc)} counties)")
ax.text(0.98, 0.80, f"{kpi['counties_without_L5_L6']} of {len(cc)} counties have\nno Level 5 or 6 hospital",
        transform=ax.transAxes, ha="right", fontsize=12, color=RED, fontweight="bold")
ax.set_title("How thin is the hospital referral pyramid?", **title_kw)
plt.tight_layout(); plt.savefig(OUT / "chart2_hospital_pyramid.png", dpi=200); plt.close()

# Chart 3: Level 2 share, 8 most dependent counties
s = cc.sort_values("L2share", ascending=False).head(8).iloc[::-1]
fig, ax = plt.subplots(figsize=(8, 3.5))
ax.barh(s.index, s["L2share"], color=TEAL)
for i, v in enumerate(s["L2share"]):
    ax.text(v + 0.4, i, f"{v:.0f}%", va="center", fontsize=10)
ax.axvline(kpi["level2_share_pct"], color=NAVY, ls="--", lw=1.2)
ax.text(kpi["level2_share_pct"] + 0.4, -0.75, f"National {kpi['level2_share_pct']:.0f}%",
        color=NAVY, fontsize=9)
ax.set_xlim(60, 95)
ax.set_xlabel("Level 2 (dispensaries/clinics) as % of all facilities")
ax.set_title("Where is the network most dependent on Level 2?", **title_kw)
plt.tight_layout(); plt.savefig(OUT / "chart3_level2_dependence.png", dpi=200); plt.close()

print(f"\nSaved county_table.csv and 3 charts to {OUT.resolve()}")
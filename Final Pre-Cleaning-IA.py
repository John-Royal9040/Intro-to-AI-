from pathlib import Path
import re
import pandas as pd


def find_file(filename: str) -> Path:
    search_dirs = [
        Path.cwd(),
        Path.home() / "Downloads",
        Path.home() / "Desktop",
    ]
    found = next((d / filename for d in search_dirs if (d / filename).exists()), None)
    if found is None:
        raise FileNotFoundError(
            f"Could not find '{filename}' in {[str(d) for d in search_dirs]}."
        )
    print(f"Found '{filename}' at: {found}")
    return found


def normalize_year(series: pd.Series) -> pd.Series:
    """Extract a 4-digit year (e.g., '2024/25' -> 2024, 2024.0 -> 2024) as nullable Int64."""
    as_str = series.astype(str).str.strip()
    extracted = as_str.str.extract(r"(\d{4})", expand=False)
    years = pd.to_numeric(extracted, errors="coerce")
    fallback = pd.to_numeric(series, errors="coerce")
    return years.fillna(fallback).astype("Int64")


def extract_min_max_pound_fees(series: pd.Series) -> pd.DataFrame:
    """
    Extracts minimum and maximum amounts from fee cells.
    - 2+ pound amounts (e.g., '£36£85 from 1 Jul'): min = min(amounts), max = max(amounts).
    - 1 pound amount (e.g., '£120'): min = 120, max = 120.
    - No '£' syntax / plain number (e.g., 36, '36', '36.5'): puts that number in both min and max.
    - Empty / NaN / non-numeric text: returns (NA, NA).
    """
    pound_pattern = re.compile(r"£\s*(\d+(?:\.\d+)?)")
    plain_num_pattern = re.compile(r"(?<![A-Za-z0-9.])(\d+(?:\.\d+)?)(?![A-Za-z0-9.])")

    mins = []
    maxs = []

    for val in series:
        if pd.isna(val):
            mins.append(pd.NA)
            maxs.append(pd.NA)
            continue

        # If already a numeric type (int/float), use it directly for both min and max
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            num = float(val)
            mins.append(num)
            maxs.append(num)
            continue

        text = str(val).strip()
        if not text:
            mins.append(pd.NA)
            maxs.append(pd.NA)
            continue

        pound_matches = [float(x) for x in pound_pattern.findall(text)]
        if pound_matches:
            if len(pound_matches) == 1:
                mins.append(pound_matches[0])
                maxs.append(pound_matches[0])
            else:
                mins.append(min(pound_matches))
                maxs.append(max(pound_matches))
            continue

        # Fallback when no '£' syntax is present: grab plain number(s) for both min and max
        plain_matches = [float(x) for x in plain_num_pattern.findall(text)]
        if plain_matches:
            if len(plain_matches) == 1:
                mins.append(plain_matches[0])
                maxs.append(plain_matches[0])
            else:
                mins.append(min(plain_matches))
                maxs.append(max(plain_matches))
        else:
            mins.append(pd.NA)
            maxs.append(pd.NA)

    min_s = pd.Series(mins, index=series.index, dtype="Float64")
    max_s = pd.Series(maxs, index=series.index, dtype="Float64")

    if not min_s.dropna().empty and min_s.dropna().apply(float.is_integer).all():
        min_s = min_s.astype("Int64")
    if not max_s.dropna().empty and max_s.dropna().apply(float.is_integer).all():
        max_s = max_s.astype("Int64")

    return pd.DataFrame({"min": min_s, "max": max_s}, index=series.index)


# 1. Locate both input files
visa_data_path = find_file("Entry Clearance Visa - Cleaned Data Set.xlsx")
fees_data_path = find_file("UK_Study_Visa_Fees_2005-2025 (1).xlsx")

# 2. Load and clean the Entry Clearance Visa dataset
df = pd.read_excel(visa_data_path, sheet_name="Sheet2", skiprows=3)

filtered = df[df["Case outcome"].isin(["Issued", "Refused"])].copy()
filtered["Decisions"] = pd.to_numeric(filtered["Decisions"], errors="coerce").fillna(0)
filtered["Year"] = normalize_year(filtered["Year"])
filtered = filtered.dropna(subset=["Year"])

# 3. Consolidate Q1-Q4 by Year and Nationality (Year acts as primary key with Nationality)
by_year_nationality = (
    filtered.pivot_table(
        index=["Year", "Nationality"],
        columns="Case outcome",
        values="Decisions",
        aggfunc="sum",
        fill_value=0,
    )
    .reset_index()
)
by_year_nationality.columns.name = None

# 4. Consolidate Q1-Q4 by Nationality across ALL years combined
by_nationality_total = (
    filtered.pivot_table(
        index="Nationality",
        columns="Case outcome",
        values="Decisions",
        aggfunc="sum",
        fill_value=0,
    )
    .reset_index()
)
by_nationality_total.columns.name = None

for table in (by_year_nationality, by_nationality_total):
    table["Total Decisions"] = table["Issued"] + table["Refused"]
    table["Issue Rate (%)"] = (
        (table["Issued"] / table["Total Decisions"]) * 100
    ).round(2)

# 5. Load 'Annual fees', skip first 8 rows, and filter to Year + target fee columns
fees_raw = pd.read_excel(
    fees_data_path,
    sheet_name="Annual fees",
    skiprows=8,
)
fees_raw.columns = (
    fees_raw.columns.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
)
fees_raw = fees_raw.replace(r"^\s*$", pd.NA, regex=True)

target_fee_cols = [
    "Student NHS surcharge per liable Year",
]

available_cols = list(fees_raw.columns)
used_cols = set()

year_col = next((c for c in available_cols if c.lower() == "year"), None)
if year_col is None:
    raise KeyError(f"'Year' column not found in 'Annual fees'. Available columns: {available_cols}")

resolved_fee_cols = []
for target in target_fee_cols:
    match = next(
        (c for c in available_cols if c not in used_cols and c.lower() == target.lower()),
        None,
    )
    if match is None:
        match = next(
            (
                c
                for c in available_cols
                if c not in used_cols
                and re.sub(r"\.\d+$", "", c).lower() == target.lower()
            ),
            None,
        )
    if match is not None:
        resolved_fee_cols.append(match)
        used_cols.add(match)
    else:
        print(f"Note: Optional column '{target}' not found in 'Annual fees'; skipping.")

fees_clean = fees_raw[[year_col] + resolved_fee_cols].rename(columns={year_col: "Year"}).copy()
fees_clean["Year"] = normalize_year(fees_clean["Year"])
fees_clean = fees_clean.dropna(subset=["Year"])

# Split each target fee column into <Column> (Min) and <Column> (Max) right next to it
for col in resolved_fee_cols:
    bounds = extract_min_max_pound_fees(fees_clean[col])
    col_idx = fees_clean.columns.get_loc(col)
    fees_clean.insert(col_idx + 1, f"{col} (Min)", bounds["min"])
    fees_clean.insert(col_idx + 2, f"{col} (Max)", bounds["max"])

# Ensure Year is unique in fees_clean so Year acts cleanly as a lookup key
if fees_clean["Year"].duplicated().any():
    print("Warning: Duplicate Year rows found in fees table; keeping first occurrence per Year.")
    fees_clean = fees_clean.drop_duplicates(subset=["Year"], keep="first")

visa_years = set(by_year_nationality["Year"].dropna())
fee_years = set(fees_clean["Year"].dropna())
matched_years = sorted(visa_years & fee_years)
print(f"Visa years: {sorted(visa_years)}")
print(f"Fee years:  {sorted(fee_years)}")
print(f"Matched Years ({len(matched_years)}): {matched_years}")

# 6. Join on Year as key
by_year_nationality_with_fees = pd.merge(
    by_year_nationality,
    fees_clean,
    on="Year",
    how="left",
)

# 7. Replace existing output file if present, then export to Excel
output_path = visa_data_path.parent / "Consolidated_Issued_vs_Refused_with_Fees.xlsx"
if output_path.exists():
    output_path.unlink()
    print(f"Existing file found and removed for replacement: {output_path}")

with pd.ExcelWriter(output_path, engine="openpyxl", mode="w") as writer:
    by_year_nationality_with_fees.to_excel(
        writer, sheet_name="By Year & Nationality", index=False
    )
    by_nationality_total.to_excel(
        writer, sheet_name="All Years Combined", index=False
    )
    fees_clean.to_excel(
        writer, sheet_name="Cleaned Visa Fees", index=False
    )

print(f"Done! Saved consolidated tables to '{output_path}'.")
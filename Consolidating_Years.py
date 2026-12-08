from pathlib import Path
import pandas as pd
import pip

pip.main(['install', 'xlsxwriter'])
pip.main(['install', 'pandas'])
pip.main(['install', 'requests'])
pip.main(['install', 'pathlib'])
pip.main(['install', 'tqdm'])
pip.main(['install', 'openpyxl'])

# 1. Locate the file automatically (checks Downloads, Desktop, and current folder)
filename = "Entry Clearance Visa - Cleaned Data Set.xlsx"
search_dirs = [
    Path.cwd(),
    Path.home() / "Downloads",
    Path.home() / "Desktop",
]

file_path = next((d / filename for d in search_dirs if (d / filename).exists()), None)

if file_path is None:
    raise FileNotFoundError(
        f"Could not find '{filename}' in {[str(d) for d in search_dirs]}. "
        "Move the file into your WelcomeScreen folder or update file_path manually."
    )

print(f"Found file at: {file_path}")

# 2. Load Sheet2, skipping the top 3 title/metadata rows so row 4 becomes the header
df = pd.read_excel(file_path, sheet_name="Sheet2", skiprows=3)

# 3. Filter only for 'Issued' and 'Refused' outcomes
filtered = df[df["Case outcome"].isin(["Issued", "Refused"])].copy()
filtered["Decisions"] = pd.to_numeric(filtered["Decisions"], errors="coerce").fillna(0)

# 4. Option A: Consolidate Q1-Q4 by Year and Nationality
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

# 5. Option B: Consolidate Q1-Q4 by Nationality across ALL years combined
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

# Add Total Decisions and Issue Rate (%) columns
for table in (by_year_nationality, by_nationality_total):
    table["Total Decisions"] = table["Issued"] + table["Refused"]
    table["Issue Rate (%)"] = (
        (table["Issued"] / table["Total Decisions"]) * 100
    ).round(2)

# 6. Export both consolidated views to the same folder where the input file was found
output_path = file_path.parent / "Consolidated_Issued_vs_Refused.xlsx"
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    by_year_nationality.to_excel(writer, sheet_name="By Year & Nationality", index=False)
    by_nationality_total.to_excel(writer, sheet_name="All Years Combined", index=False)

print(f"Done! Saved consolidated tables to '{output_path}'.")
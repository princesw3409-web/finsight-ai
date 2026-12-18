
from pathlib import Path
import pandas as pd
import numpy as np

# ==========================================
# PROJECT 03: TATA CONSUMER FP&A SYSTEM
# STAGE 2: DATA VALIDATION
# ==========================================

# Project paths
BASE_DIR = Path(__file__).resolve().parent.parent

DATA_FILE = (
    BASE_DIR
    / "data"
    / "Tata_Consumer_Products_FP&A_Stage1_Real_Data.xlsx"
)

OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

print("=" * 55)
print("TATA CONSUMER PRODUCTS - FINANCIAL DATA VALIDATION")
print("=" * 55)

# 1. Check whether the Excel file exists
if not DATA_FILE.exists():
    raise FileNotFoundError(
        f"Excel file not found: {DATA_FILE}"
    )

print("\n[1] Excel file found successfully.")

# 2. Load quarterly actual data
df = pd.read_excel(
    DATA_FILE,
    sheet_name="Quarterly_Actuals"
)

print("\n[2] Dataset loaded successfully.")
print("Rows:", len(df))
print("Columns:", len(df.columns))

# 3. Inspect dataset
print("\n[3] Dataset preview:")
print(df.head())

print("\n[4] Column information:")
print(df.info())

# 4. Check missing values
missing_values = df.isnull().sum()

print("\n[5] Missing values:")
print(missing_values)

# 5. Check duplicate records
duplicate_count = df.duplicated(
    subset=["Quarter"]
).sum()

print("\n[6] Duplicate quarters:", duplicate_count)

# 6. Convert numeric fields safely
numeric_columns = [
    "Revenue_from_Operations_INR_Cr",
    "EBITDA_INR_Cr",
    "Group_Net_Profit_INR_Cr"
]

for col in numeric_columns:
    df[col] = pd.to_numeric(
        df[col],
        errors="coerce"
    )

# 7. Validate financial values
invalid_values = {}

for col in numeric_columns:
    invalid_values[col] = int(
        (df[col].isna() | (df[col] < 0)).sum()
    )

print("\n[7] Invalid financial values:")
print(invalid_values)

# 8. Sort quarters chronologically
df["Quarter_End"] = pd.to_datetime(
    df["Quarter_End"],
    errors="coerce"
)

df = df.sort_values(
    "Quarter_End"
).reset_index(drop=True)

# 9. Recalculate financial KPIs in Python
df["EBITDA_Margin_Calculated"] = (
    df["EBITDA_INR_Cr"]
    / df["Revenue_from_Operations_INR_Cr"]
)

df["Net_Profit_Margin_Calculated"] = (
    df["Group_Net_Profit_INR_Cr"]
    / df["Revenue_from_Operations_INR_Cr"]
)

df["Revenue_Growth_QoQ"] = (
    df["Revenue_from_Operations_INR_Cr"]
    .pct_change()
)

df["EBITDA_Growth_QoQ"] = (
    df["EBITDA_INR_Cr"]
    .pct_change()
)

print("\n[8] Financial KPIs calculated.")

# 10. Display financial analysis
print("\n[9] FINANCIAL PERFORMANCE")
print(
    df[
        [
            "Quarter",
            "Revenue_from_Operations_INR_Cr",
            "EBITDA_INR_Cr",
            "Group_Net_Profit_INR_Cr",
            "EBITDA_Margin_Calculated",
            "Net_Profit_Margin_Calculated"
        ]
    ].to_string(index=False)
)

# 11. Create validation report
checks = {
    "Excel file exists": True,
    "Dataset contains records": len(df) > 0,
    "No duplicate quarters": duplicate_count == 0,
    "No missing quarter dates": df["Quarter_End"].notna().all(),
    "No missing financial values": (
        df[numeric_columns].notna().all().all()
    ),
    "No negative financial values": (
        (df[numeric_columns] >= 0).all().all()
    ),
    "Source URLs available": (
        df["Official_Source_URL"].notna().all()
    )
}

print("\n" + "=" * 55)
print("DATA QUALITY CHECKS")
print("=" * 55)

for check, result in checks.items():
    status = "PASS" if result else "FAIL"
    print(f"{status}: {check}")

# 12. Save results
df.to_csv(
    OUTPUT_DIR / "quarterly_financial_analysis.csv",
    index=False
)

report = OUTPUT_DIR / "data_quality_report.txt"

with open(report, "w", encoding="utf-8") as file:
    file.write("TATA CONSUMER FP&A - DATA QUALITY REPORT\n")
    file.write("=" * 45 + "\n\n")

    for check, result in checks.items():
        file.write(
            f"{'PASS' if result else 'FAIL'}: {check}\n"
        )

    file.write(
        f"\nTotal records: {len(df)}\n"
    )

    file.write(
        f"Duplicate quarters: {duplicate_count}\n"
    )

print("\nResults saved in the outputs folder.")

print("\n" + "=" * 55)
print("VALIDATION PROGRAM COMPLETED")
print("=" * 55)

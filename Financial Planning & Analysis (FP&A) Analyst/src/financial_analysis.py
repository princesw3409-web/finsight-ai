"""
Project 03 — Tata Consumer Products FP&A
Financial analysis script compatible with the user's uploaded Stage 1 workbook.

Run from project root:
    py src/financial_analysis.py

The script searches the data folder for an Excel workbook containing
the expected Quarterly_Actuals sheet and required columns. It supports
the uploaded workbook layout and the newer VERIFIED workbook layout.
"""

from pathlib import Path
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

REQUIRED = {
    "Quarter", "Quarter_End",
    "Revenue_from_Operations_INR_Cr",
    "EBITDA_INR_Cr",
    "Group_Net_Profit_INR_Cr",
    "Company_Reported_Revenue_YoY_Growth_Pct",
    "Company_Reported_EBITDA_YoY_Growth_Pct",
    "Company_Reported_Group_Net_Profit_YoY_Growth_Pct",
}

def find_workbook():
    candidates = sorted(DATA_DIR.glob("*.xlsx"))
    if not candidates:
        raise FileNotFoundError(
            f"No .xlsx workbook found in: {DATA_DIR}\n"
            "Place the Tata Consumer Stage 1 workbook inside data/."
        )

    compatible = []
    errors = []
    for file_path in candidates:
        try:
            book = pd.ExcelFile(file_path)
            if "Quarterly_Actuals" not in book.sheet_names:
                continue
            preview = pd.read_excel(
                file_path, sheet_name="Quarterly_Actuals", nrows=2
            )
            if REQUIRED.issubset(set(preview.columns)):
                compatible.append(file_path)
        except Exception as exc:
            errors.append(f"{file_path.name}: {exc}")

    if not compatible:
        detail = "\n".join(errors) if errors else "No workbook had the required sheet/columns."
        raise ValueError(
            "No compatible Tata Consumer workbook was found in data/.\n"
            "Required sheet: Quarterly_Actuals\n"
            f"Required fields: {sorted(REQUIRED)}\n{detail}"
        )

    # Prefer a workbook with VERIFIED in its name; otherwise use the first
    # compatible workbook. If multiple remain, print which one is selected.
    verified = [f for f in compatible if "verified" in f.name.lower()]
    selected = verified[0] if verified else compatible[0]
    if len(compatible) > 1:
        print("Compatible workbooks found:")
        for item in compatible:
            print(" -", item.name)
        print("Selected:", selected.name)
    return selected

print("=" * 68)
print("TATA CONSUMER PRODUCTS | FINANCIAL PERFORMANCE ANALYSIS")
print("=" * 68)

DATA_FILE = find_workbook()
print(f"\nUsing workbook: {DATA_FILE.name}")

df = pd.read_excel(DATA_FILE, sheet_name="Quarterly_Actuals")

# Standardise required numeric columns.
revenue = "Revenue_from_Operations_INR_Cr"
ebitda = "EBITDA_INR_Cr"
profit = "Group_Net_Profit_INR_Cr"

df["Quarter_End"] = pd.to_datetime(df["Quarter_End"], errors="coerce")
numeric = [
    revenue, ebitda, profit,
    "Company_Reported_Revenue_YoY_Growth_Pct",
    "Company_Reported_EBITDA_YoY_Growth_Pct",
    "Company_Reported_Group_Net_Profit_YoY_Growth_Pct",
]
for col in numeric:
    df[col] = pd.to_numeric(df[col], errors="coerce")

if df.empty:
    raise ValueError("Quarterly_Actuals sheet is empty.")
if df["Quarter"].duplicated().any():
    raise ValueError("Duplicate quarter labels found.")
if df["Quarter_End"].isna().any():
    raise ValueError("Missing or invalid quarter-end dates.")
if df[[revenue, ebitda, profit]].isna().any().any():
    raise ValueError("Missing financial actuals detected.")
if (df[[revenue, ebitda, profit]] <= 0).any().any():
    raise ValueError("Financial actuals must be positive.")

df = df.sort_values("Quarter_End").reset_index(drop=True)

# Calculate margins and growth from the reported headline amounts.
df["Calculated_EBITDA_Margin_Pct"] = df[ebitda] / df[revenue] * 100
df["Calculated_Group_Net_Profit_Margin_Pct"] = df[profit] / df[revenue] * 100

df["Calculated_Revenue_QoQ_Growth_Pct"] = df[revenue].pct_change() * 100
df["Calculated_EBITDA_QoQ_Growth_Pct"] = df[ebitda].pct_change() * 100
df["Calculated_Group_Net_Profit_QoQ_Growth_Pct"] = df[profit].pct_change() * 100

df["Calculated_Revenue_YoY_From_Rounded_Values_Pct"] = df[revenue].pct_change(4) * 100
df["Calculated_EBITDA_YoY_From_Rounded_Values_Pct"] = df[ebitda].pct_change(4) * 100
df["Calculated_Group_Net_Profit_YoY_From_Rounded_Values_Pct"] = df[profit].pct_change(4) * 100

# Explicitly preserve company-reported growth separately from calculated growth.
growth = pd.DataFrame({
    "Quarter": df["Quarter"],
    "Company_Reported_Revenue_YoY_Pct": df["Company_Reported_Revenue_YoY_Growth_Pct"],
    "Python_Calculated_Revenue_YoY_From_Rounded_Values_Pct": df["Calculated_Revenue_YoY_From_Rounded_Values_Pct"],
    "Company_Reported_EBITDA_YoY_Pct": df["Company_Reported_EBITDA_YoY_Growth_Pct"],
    "Python_Calculated_EBITDA_YoY_From_Rounded_Values_Pct": df["Calculated_EBITDA_YoY_From_Rounded_Values_Pct"],
    "Company_Reported_Group_Net_Profit_YoY_Pct": df["Company_Reported_Group_Net_Profit_YoY_Growth_Pct"],
    "Python_Calculated_Group_Net_Profit_YoY_From_Rounded_Values_Pct": df["Calculated_Group_Net_Profit_YoY_From_Rounded_Values_Pct"],
})

# Four-quarter rolling totals, labelled trailing twelve months (TTM).
df["Revenue_TTM_INR_Cr"] = df[revenue].rolling(4).sum()
df["EBITDA_TTM_INR_Cr"] = df[ebitda].rolling(4).sum()
df["Group_Net_Profit_TTM_INR_Cr"] = df[profit].rolling(4).sum()

latest = df.iloc[-1]
print(f"\nLoaded {len(df)} quarters: {df['Quarter'].iloc[0]} to {df['Quarter'].iloc[-1]}")
print("\nLATEST QUARTER")
print("-" * 68)
print(f"Quarter: {latest['Quarter']}")
print(f"Revenue: ₹{latest[revenue]:,.0f} crore")
print(f"EBITDA: ₹{latest[ebitda]:,.0f} crore")
print(f"Group net profit: ₹{latest[profit]:,.0f} crore")
print(f"Calculated EBITDA margin: {latest['Calculated_EBITDA_Margin_Pct']:.2f}%")
print(f"Calculated group net profit margin: {latest['Calculated_Group_Net_Profit_Margin_Pct']:.2f}%")

print("\nCOMPANY-REPORTED VS PYTHON-CALCULATED YOY GROWTH")
print("-" * 68)
for label, reported_col, calc_col in [
    ("Revenue", "Company_Reported_Revenue_YoY_Growth_Pct", "Calculated_Revenue_YoY_From_Rounded_Values_Pct"),
    ("EBITDA", "Company_Reported_EBITDA_YoY_Growth_Pct", "Calculated_EBITDA_YoY_From_Rounded_Values_Pct"),
    ("Group net profit", "Company_Reported_Group_Net_Profit_YoY_Growth_Pct", "Calculated_Group_Net_Profit_YoY_From_Rounded_Values_Pct"),
]:
    print(
        f"{label}: Company {latest[reported_col]:.2f}% | "
        f"Python from rounded values {latest[calc_col]:.2f}%"
    )

# Export tables.
df.to_csv(OUTPUT_DIR / "financial_kpi_analysis.csv", index=False)
growth.to_csv(OUTPUT_DIR / "growth_reconciliation.csv", index=False)

# Charts.
sns.set_theme(style="whitegrid")

fig, ax1 = plt.subplots(figsize=(12, 6))
ax1.plot(df["Quarter"], df[revenue], marker="o", linewidth=2, label="Revenue")
ax1.set_xlabel("Quarter")
ax1.set_ylabel("Revenue (₹ crore)")
ax1.tick_params(axis="x", rotation=35)
ax2 = ax1.twinx()
ax2.plot(df["Quarter"], df[ebitda], marker="s", linewidth=2, label="EBITDA")
ax2.set_ylabel("EBITDA (₹ crore)")
l1, lab1 = ax1.get_legend_handles_labels()
l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lab1 + lab2, loc="upper left")
ax1.set_title("Tata Consumer Products: Revenue and EBITDA Trend")
fig.tight_layout()
fig.savefig(OUTPUT_DIR / "revenue_ebitda_trend.png", dpi=200, bbox_inches="tight")
plt.close(fig)

fig, ax = plt.subplots(figsize=(12, 6))
ax.plot(df["Quarter"], df["Calculated_EBITDA_Margin_Pct"], marker="o", label="EBITDA margin")
ax.plot(df["Quarter"], df["Calculated_Group_Net_Profit_Margin_Pct"], marker="s", label="Group net profit margin")
ax.set_title("Tata Consumer Products: Profitability Margins")
ax.set_xlabel("Quarter")
ax.set_ylabel("Margin (%)")
ax.tick_params(axis="x", rotation=35)
ax.legend()
fig.tight_layout()
fig.savefig(OUTPUT_DIR / "profitability_margins.png", dpi=200, bbox_inches="tight")
plt.close(fig)

# Compare company-reported and Python-calculated growth for latest quarter.
last_growth = growth.iloc[-1]
labels = ["Revenue", "EBITDA", "Group net profit"]
company_values = [
    last_growth["Company_Reported_Revenue_YoY_Pct"],
    last_growth["Company_Reported_EBITDA_YoY_Pct"],
    last_growth["Company_Reported_Group_Net_Profit_YoY_Pct"],
]
python_values = [
    last_growth["Python_Calculated_Revenue_YoY_From_Rounded_Values_Pct"],
    last_growth["Python_Calculated_EBITDA_YoY_From_Rounded_Values_Pct"],
    last_growth["Python_Calculated_Group_Net_Profit_YoY_From_Rounded_Values_Pct"],
]
x = np.arange(len(labels))
width = 0.36
fig, ax = plt.subplots(figsize=(10, 6))
ax.bar(x - width / 2, company_values, width, label="Company reported")
ax.bar(x + width / 2, python_values, width, label="Python from rounded values")
ax.set_xticks(x)
ax.set_xticklabels(labels)
ax.set_ylabel("YoY growth (%)")
ax.set_title(f"YoY Growth Reconciliation: {latest['Quarter']}")
ax.legend()
fig.tight_layout()
fig.savefig(OUTPUT_DIR / "yoy_growth_reconciliation.png", dpi=200, bbox_inches="tight")
plt.close(fig)

# Company-reported YoY trend.
fig, ax = plt.subplots(figsize=(12, 6))
ax.plot(df["Quarter"], df["Company_Reported_Revenue_YoY_Growth_Pct"], marker="o", label="Revenue")
ax.plot(df["Quarter"], df["Company_Reported_EBITDA_YoY_Growth_Pct"], marker="s", label="EBITDA")
ax.plot(df["Quarter"], df["Company_Reported_Group_Net_Profit_YoY_Growth_Pct"], marker="^", label="Group net profit")
ax.set_title("Company-Reported Year-on-Year Growth")
ax.set_xlabel("Quarter")
ax.set_ylabel("Growth (%)")
ax.tick_params(axis="x", rotation=35)
ax.legend()
fig.tight_layout()
fig.savefig(OUTPUT_DIR / "company_reported_yoy_growth.png", dpi=200, bbox_inches="tight")
plt.close(fig)

# Summary.
with open(OUTPUT_DIR / "financial_analysis_summary.txt", "w", encoding="utf-8") as f:
    f.write("TATA CONSUMER PRODUCTS — FINANCIAL ANALYSIS\n")
    f.write("=" * 58 + "\n\n")
    f.write(f"Workbook used: {DATA_FILE.name}\n")
    f.write(f"Period: {df['Quarter'].iloc[0]} to {df['Quarter'].iloc[-1]}\n")
    f.write(f"Quarters analysed: {len(df)}\n\n")
    f.write(f"Latest quarter: {latest['Quarter']}\n")
    f.write(f"Revenue: ₹{latest[revenue]:,.0f} crore\n")
    f.write(f"EBITDA: ₹{latest[ebitda]:,.0f} crore\n")
    f.write(f"Group net profit: ₹{latest[profit]:,.0f} crore\n")
    f.write(f"EBITDA margin: {latest['Calculated_EBITDA_Margin_Pct']:.2f}%\n")
    f.write(f"Group net profit margin: {latest['Calculated_Group_Net_Profit_Margin_Pct']:.2f}%\n\n")
    f.write("Company-reported YoY rates are kept separate from Python growth\n")
    f.write("calculated using rounded headline values. Differences can occur\n")
    f.write("because published growth may use unrounded figures or specific\n")
    f.write("company reporting definitions. Margins and QoQ rates are analyst-derived.\n")

print("\nOUTPUTS CREATED")
for name in [
    "financial_kpi_analysis.csv",
    "growth_reconciliation.csv",
    "financial_analysis_summary.txt",
    "revenue_ebitda_trend.png",
    "profitability_margins.png",
    "yoy_growth_reconciliation.png",
    "company_reported_yoy_growth.png",
]:
    print("PASS:", name)

print("\nFINANCIAL PERFORMANCE ANALYSIS COMPLETED")

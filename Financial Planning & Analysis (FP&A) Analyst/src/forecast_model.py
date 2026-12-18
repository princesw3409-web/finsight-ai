
from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt

# ============================================================
# TATA CONSUMER PRODUCTS - FP&A BASELINE FORECAST MODEL
# Forecast horizon: Next four quarters
# Currency: INR crore
# ============================================================

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
OUTPUT_DIR = ROOT / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

print("=" * 65)
print("TATA CONSUMER PRODUCTS | FP&A FORECASTING MODEL")
print("=" * 65)


# ------------------------------------------------------------
# 1. FIND THE EXCEL WORKBOOK
# ------------------------------------------------------------

workbooks = list(DATA_DIR.glob("*.xlsx"))

if not workbooks:
    raise FileNotFoundError(
        f"No Excel workbook found in: {DATA_DIR}"
    )

# Prefer VERIFIED workbook if one exists
verified = [
    file for file in workbooks
    if "VERIFIED" in file.name.upper()
]

workbook = verified[0] if verified else workbooks[0]

print(f"\nUsing workbook: {workbook.name}")


# ------------------------------------------------------------
# 2. LOAD QUARTERLY ACTUALS
# ------------------------------------------------------------

df = pd.read_excel(
    workbook,
    sheet_name="Quarterly_Actuals"
)

required_columns = [
    "Quarter",
    "Quarter_End",
    "Revenue_from_Operations_INR_Cr",
    "EBITDA_INR_Cr",
    "Group_Net_Profit_INR_Cr",
    "Company_Reported_Revenue_YoY_Growth_Pct"
]

missing = [
    col for col in required_columns
    if col not in df.columns
]

if missing:
    raise ValueError(
        f"Missing required columns: {missing}"
    )

df["Quarter_End"] = pd.to_datetime(df["Quarter_End"])

df = df.sort_values("Quarter_End").reset_index(drop=True)

if len(df) < 8:
    raise ValueError(
        "At least eight quarters of actual data are required."
    )

# Convert financial columns to numeric
financial_columns = [
    "Revenue_from_Operations_INR_Cr",
    "EBITDA_INR_Cr",
    "Group_Net_Profit_INR_Cr",
    "Company_Reported_Revenue_YoY_Growth_Pct"
]

for col in financial_columns:
    df[col] = pd.to_numeric(df[col], errors="coerce")

if df[financial_columns].tail(8).isna().any().any():
    raise ValueError(
        "Missing numeric values found in the latest eight quarters."
    )

print(f"Loaded {len(df)} quarters of actual data.")


# ------------------------------------------------------------
# 3. CALCULATE HISTORICAL MARGINS
# ------------------------------------------------------------

df["EBITDA_Margin_Pct"] = (
    df["EBITDA_INR_Cr"]
    / df["Revenue_from_Operations_INR_Cr"]
) * 100

df["Group_Net_Profit_Margin_Pct"] = (
    df["Group_Net_Profit_INR_Cr"]
    / df["Revenue_from_Operations_INR_Cr"]
) * 100


# ------------------------------------------------------------
# 4. CALCULATE ANALYST ASSUMPTIONS
# ------------------------------------------------------------

recent = df.tail(4).copy()

revenue_growth_assumption = (
    recent["Company_Reported_Revenue_YoY_Growth_Pct"].mean()
)

ebitda_margin_assumption = (
    recent["EBITDA_Margin_Pct"].mean()
)

net_profit_margin_assumption = (
    recent["Group_Net_Profit_Margin_Pct"].mean()
)

print("\nANALYST ASSUMPTIONS")
print("-" * 65)

print(
    f"Average revenue YoY growth: "
    f"{revenue_growth_assumption:.2f}%"
)

print(
    f"Average EBITDA margin: "
    f"{ebitda_margin_assumption:.2f}%"
)

print(
    f"Average group net profit margin: "
    f"{net_profit_margin_assumption:.2f}%"
)


# ------------------------------------------------------------
# 5. GENERATE THE NEXT FOUR QUARTERS
# ------------------------------------------------------------

# Match historical quarters by year and month,
# rather than exact calendar day.
historical_lookup = {
    (row["Quarter_End"].year, row["Quarter_End"].month): row
    for _, row in df.iterrows()
}

latest_date = df["Quarter_End"].max()

forecast_rows = []

for i in range(1, 5):

    # Generate genuine calendar quarter-end dates
    forecast_date = latest_date + pd.offsets.QuarterEnd(i)

    # Find the same quarter in the previous financial year
    comparable_date = (
        forecast_date - pd.DateOffset(years=1)
    )

    lookup_key = (
        comparable_date.year,
        comparable_date.month
    )

    if lookup_key not in historical_lookup:
        raise ValueError(
            f"No comparable prior-year actual found for "
            f"{comparable_date.strftime('%B %Y')}"
        )

    comparable_actual = historical_lookup[lookup_key]

    # Revenue forecast using comparable prior-year quarter
    forecast_revenue = (
        comparable_actual["Revenue_from_Operations_INR_Cr"]
        * (1 + revenue_growth_assumption / 100)
    )

    # Forecast EBITDA using average recent EBITDA margin
    forecast_ebitda = (
        forecast_revenue
        * ebitda_margin_assumption / 100
    )

    # Forecast group net profit using average recent margin
    forecast_net_profit = (
        forecast_revenue
        * net_profit_margin_assumption / 100
    )

    # Financial year ends in March
    if forecast_date.month == 3:
        fy_start = forecast_date.year - 1
    else:
        fy_start = forecast_date.year

    fy_end = fy_start + 1

    quarter_map = {
        3: "Q4",
        6: "Q1",
        9: "Q2",
        12: "Q3"
    }

    quarter_number = quarter_map[forecast_date.month]

    quarter_label = (
        f"{quarter_number} FY{fy_start}-{str(fy_end)[-2:]}"
    )

    forecast_rows.append({
        "Quarter": quarter_label,
        "Quarter_End": forecast_date,
        "Comparable_Actual_Quarter": comparable_actual["Quarter"],
        "Comparable_Actual_Revenue_INR_Cr":
            comparable_actual["Revenue_from_Operations_INR_Cr"],
        "Forecast_Revenue_INR_Cr": forecast_revenue,
        "Forecast_EBITDA_INR_Cr": forecast_ebitda,
        "Forecast_Group_Net_Profit_INR_Cr": forecast_net_profit,
        "Assumed_Revenue_Growth_Pct":
            revenue_growth_assumption,
        "Assumed_EBITDA_Margin_Pct":
            ebitda_margin_assumption,
        "Assumed_Group_Net_Profit_Margin_Pct":
            net_profit_margin_assumption,
        "Forecast_Type": "Analyst estimate - Base case"
    })

forecast = pd.DataFrame(forecast_rows)



# ------------------------------------------------------------
# 6. EXPORT FORECAST
# ------------------------------------------------------------

forecast_path = OUTPUT_DIR / "base_case_forecast.csv"

forecast.to_csv(
    forecast_path,
    index=False
)


# ------------------------------------------------------------
# 7. CREATE FORECAST SUMMARY
# ------------------------------------------------------------

summary_path = OUTPUT_DIR / "forecast_summary.txt"

with open(summary_path, "w", encoding="utf-8") as file:

    file.write(
        "TATA CONSUMER PRODUCTS - FP&A BASELINE FORECAST\n"
    )

    file.write("=" * 60 + "\n\n")

    file.write("FORECAST METHODOLOGY\n")
    file.write(
        "Revenue uses comparable prior-year quarterly actuals "
        "and average reported revenue growth from the latest "
        "four quarters.\n"
    )

    file.write(
        "EBITDA and group net profit use average margins "
        "from the latest four actual quarters.\n\n"
    )

    file.write("ANALYST ASSUMPTIONS\n")
    file.write(
        f"Revenue growth: {revenue_growth_assumption:.2f}%\n"
    )
    file.write(
        f"EBITDA margin: {ebitda_margin_assumption:.2f}%\n"
    )
    file.write(
        f"Group net profit margin: "
        f"{net_profit_margin_assumption:.2f}%\n\n"
    )

    file.write("FOUR-QUARTER FORECAST\n")
    file.write("-" * 60 + "\n")

    for _, row in forecast.iterrows():

        file.write(f"\n{row['Quarter']}\n")

        file.write(
            f"Revenue: ₹{row['Forecast_Revenue_INR_Cr']:,.2f} Cr\n"
        )

        file.write(
            f"EBITDA: ₹{row['Forecast_EBITDA_INR_Cr']:,.2f} Cr\n"
        )

        file.write(
            f"Group net profit: "
            f"₹{row['Forecast_Group_Net_Profit_INR_Cr']:,.2f} Cr\n"
        )

    file.write(
        "\n\nIMPORTANT: These are independent analyst estimates, "
        "not company guidance or internal budgets.\n"
    )


# ------------------------------------------------------------
# 8. CREATE FORECAST CHART
# ------------------------------------------------------------

plt.figure(figsize=(12, 6))

plt.plot(
    forecast["Quarter"],
    forecast["Forecast_Revenue_INR_Cr"],
    marker="o",
    label="Forecast revenue"
)

plt.plot(
    forecast["Quarter"],
    forecast["Forecast_EBITDA_INR_Cr"],
    marker="s",
    label="Forecast EBITDA"
)

plt.title("Tata Consumer Products - Four Quarter Financial Forecast")

plt.xlabel("Forecast quarter")
plt.ylabel("INR crore")

plt.xticks(rotation=25)
plt.grid(True, alpha=0.3)
plt.legend()
plt.tight_layout()

chart_path = OUTPUT_DIR / "financial_forecast.png"

plt.savefig(
    chart_path,
    dpi=200,
    bbox_inches="tight"
)

plt.close()


# ------------------------------------------------------------
# 9. DISPLAY RESULTS
# ------------------------------------------------------------

print("\nFOUR-QUARTER BASELINE FORECAST")
print("=" * 65)

for _, row in forecast.iterrows():

    print(f"\n{row['Quarter']}")

    print(
        f"Revenue: ₹{row['Forecast_Revenue_INR_Cr']:,.2f} Cr"
    )

    print(
        f"EBITDA: ₹{row['Forecast_EBITDA_INR_Cr']:,.2f} Cr"
    )

    print(
        f"Group net profit: "
        f"₹{row['Forecast_Group_Net_Profit_INR_Cr']:,.2f} Cr"
    )


print("\nOUTPUTS CREATED")
print("-" * 65)

for path in [
    forecast_path,
    summary_path,
    chart_path
]:
    print(f"PASS: {path.name}")

print("\nBASELINE FORECAST COMPLETED SUCCESSFULLY")

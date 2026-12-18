
from pathlib import Path
import pandas as pd

# ============================================================
# TATA CONSUMER PRODUCTS - THREE SCENARIO ANALYSIS
# ============================================================

ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "outputs"

forecast_path = OUTPUT_DIR / "base_case_forecast.csv"

if not forecast_path.exists():
    raise FileNotFoundError(
        "base_case_forecast.csv not found. "
        "Run py src/forecast_model.py first."
    )

base = pd.read_csv(forecast_path)

required = [
    "Quarter",
    "Comparable_Actual_Revenue_INR_Cr"
]

for column in required:
    if column not in base.columns:
        raise ValueError(f"Missing column: {column}")

# ------------------------------------------------------------
# SCENARIO ASSUMPTIONS
# These are illustrative analyst assumptions.
# ------------------------------------------------------------

scenarios = {
    "Optimistic": {
        "revenue_growth_adjustment": 3.0,
        "ebitda_margin_adjustment": 1.0,
        "net_profit_margin_adjustment": 0.5
    },

    "Base": {
        "revenue_growth_adjustment": 0.0,
        "ebitda_margin_adjustment": 0.0,
        "net_profit_margin_adjustment": 0.0
    },

    "Pessimistic": {
        "revenue_growth_adjustment": -4.0,
        "ebitda_margin_adjustment": -1.0,
        "net_profit_margin_adjustment": -0.5
    }
}

results = []

# ------------------------------------------------------------
# CALCULATE ALL THREE SCENARIOS
# ------------------------------------------------------------

for scenario_name, assumptions in scenarios.items():

    for _, row in base.iterrows():

        revenue_growth = (
            row["Assumed_Revenue_Growth_Pct"]
            + assumptions["revenue_growth_adjustment"]
        )

        ebitda_margin = (
            row["Assumed_EBITDA_Margin_Pct"]
            + assumptions["ebitda_margin_adjustment"]
        )

        net_profit_margin = (
            row["Assumed_Group_Net_Profit_Margin_Pct"]
            + assumptions["net_profit_margin_adjustment"]
        )

        revenue = (
            row["Comparable_Actual_Revenue_INR_Cr"]
            * (1 + revenue_growth / 100)
        )

        ebitda = revenue * ebitda_margin / 100

        net_profit = revenue * net_profit_margin / 100

        results.append({
            "Quarter": row["Quarter"],
            "Scenario": scenario_name,
            "Revenue_Growth_Assumption_Pct": revenue_growth,
            "EBITDA_Margin_Assumption_Pct": ebitda_margin,
            "Net_Profit_Margin_Assumption_Pct": net_profit_margin,
            "Forecast_Revenue_INR_Cr": revenue,
            "Forecast_EBITDA_INR_Cr": ebitda,
            "Forecast_Group_Net_Profit_INR_Cr": net_profit
        })

scenario_df = pd.DataFrame(results)

# ------------------------------------------------------------
# EXPORT DETAILED SCENARIO DATA
# ------------------------------------------------------------

detail_path = OUTPUT_DIR / "scenario_analysis.csv"

scenario_df.to_csv(detail_path, index=False)

# ------------------------------------------------------------
# CREATE SCENARIO COMPARISON SUMMARY
# ------------------------------------------------------------

summary = (
    scenario_df
    .groupby("Scenario")[
        [
            "Forecast_Revenue_INR_Cr",
            "Forecast_EBITDA_INR_Cr",
            "Forecast_Group_Net_Profit_INR_Cr"
        ]
    ]
    .sum()
    .reset_index()
)

summary_path = OUTPUT_DIR / "scenario_comparison_summary.csv"

summary.to_csv(summary_path, index=False)

# ------------------------------------------------------------
# VALIDATION
# ------------------------------------------------------------

expected_rows = 4 * 3

if len(scenario_df) != expected_rows:
    raise ValueError(
        f"Expected {expected_rows} rows, got {len(scenario_df)}"
    )

if scenario_df.isna().any().any():
    raise ValueError("Missing values found in scenario output.")

if (scenario_df[
    [
        "Forecast_Revenue_INR_Cr",
        "Forecast_EBITDA_INR_Cr",
        "Forecast_Group_Net_Profit_INR_Cr"
    ]
] < 0).any().any():
    raise ValueError("Negative forecast values found.")

print("=" * 65)
print("TATA CONSUMER PRODUCTS | SCENARIO ANALYSIS")
print("=" * 65)

print("\nSCENARIO COMPARISON")
print("-" * 65)

for _, row in summary.iterrows():

    print(f"\n{row['Scenario'].upper()} SCENARIO")

    print(
        f"Total forecast revenue: "
        f"₹{row['Forecast_Revenue_INR_Cr']:,.2f} Cr"
    )

    print(
        f"Total forecast EBITDA: "
        f"₹{row['Forecast_EBITDA_INR_Cr']:,.2f} Cr"
    )

    print(
        f"Total forecast group net profit: "
        f"₹{row['Forecast_Group_Net_Profit_INR_Cr']:,.2f} Cr"
    )

print("\nVALIDATION")
print("-" * 65)
print(f"PASS: {len(scenario_df)} forecast records")
print("PASS: 3 scenarios")
print("PASS: 4 forecast quarters")
print("PASS: No missing values")
print("PASS: No negative financial values")

print("\nOUTPUTS CREATED")
print(f"PASS: {detail_path.name}")
print(f"PASS: {summary_path.name}")

print("\nSCENARIO ANALYSIS COMPLETED SUCCESSFULLY")

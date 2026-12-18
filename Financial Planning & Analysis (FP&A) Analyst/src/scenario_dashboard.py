
from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt

# ============================================================
# TATA CONSUMER PRODUCTS - SCENARIO DASHBOARD
# ============================================================

ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "outputs"

INPUT_FILE = OUTPUT_DIR / "scenario_analysis.csv"

if not INPUT_FILE.exists():
    raise FileNotFoundError(
        "scenario_analysis.csv not found. "
        "Run py src/scenario_analysis.py first."
    )

df = pd.read_csv(INPUT_FILE)

metrics = {
    "Forecast_Revenue_INR_Cr": "Revenue",
    "Forecast_EBITDA_INR_Cr": "EBITDA",
    "Forecast_Group_Net_Profit_INR_Cr": "Group Net Profit"
}

scenarios = ["Optimistic", "Base", "Pessimistic"]

if set(df["Scenario"].unique()) != set(scenarios):
    raise ValueError("Scenario names do not match expected scenarios.")

if df.groupby("Scenario")["Quarter"].nunique().min() != 4:
    raise ValueError("Each scenario must contain four quarters.")

# ------------------------------------------------------------
# 1. CREATE SUMMARY
# ------------------------------------------------------------

summary = (
    df.groupby("Scenario")[list(metrics.keys())]
    .sum()
    .reindex(scenarios)
)

print("=" * 65)
print("TATA CONSUMER PRODUCTS | SCENARIO DASHBOARD")
print("=" * 65)

print("\nFOUR-QUARTER SCENARIO COMPARISON")
print("-" * 65)

print(summary.round(2).to_string())

# ------------------------------------------------------------
# 2. CREATE COMPARISON CHARTS
# ------------------------------------------------------------

for column, metric_name in metrics.items():

    chart_data = summary[column]

    plt.figure(figsize=(9, 5))

    plt.bar(
        chart_data.index,
        chart_data.values
    )

    plt.title(
        f"Four-Quarter {metric_name} Comparison"
    )

    plt.xlabel("Business scenario")
    plt.ylabel("INR crore")

    plt.grid(axis="y", alpha=0.3)
    plt.tight_layout()

    output_file = (
        OUTPUT_DIR
        / f"scenario_{metric_name.lower().replace(' ', '_')}.png"
    )

    plt.savefig(
        output_file,
        dpi=200,
        bbox_inches="tight"
    )

    plt.close()

    print(f"PASS: {output_file.name}")

# ------------------------------------------------------------
# 3. QUARTER-BY-QUARTER REVENUE TREND
# ------------------------------------------------------------

plt.figure(figsize=(11, 6))

for scenario in scenarios:

    subset = df[df["Scenario"] == scenario]

    plt.plot(
        subset["Quarter"],
        subset["Forecast_Revenue_INR_Cr"],
        marker="o",
        label=scenario
    )

plt.title("Quarterly Revenue Forecast by Scenario")
plt.xlabel("Quarter")
plt.ylabel("Revenue (INR crore)")
plt.xticks(rotation=25)
plt.grid(True, alpha=0.3)
plt.legend()
plt.tight_layout()

revenue_trend_path = (
    OUTPUT_DIR / "scenario_revenue_trend.png"
)

plt.savefig(
    revenue_trend_path,
    dpi=200,
    bbox_inches="tight"
)

plt.close()

# ------------------------------------------------------------
# 4. CALCULATE SCENARIO RISK RANGE
# ------------------------------------------------------------

risk_rows = []

for column, metric_name in metrics.items():

    optimistic = summary.loc["Optimistic", column]
    base = summary.loc["Base", column]
    pessimistic = summary.loc["Pessimistic", column]

    risk_rows.append({
        "Metric": metric_name,
        "Optimistic_INR_Cr": optimistic,
        "Base_INR_Cr": base,
        "Pessimistic_INR_Cr": pessimistic,
        "Upside_vs_Base_INR_Cr": optimistic - base,
        "Downside_vs_Base_INR_Cr": pessimistic - base,
        "Total_Scenario_Range_INR_Cr": optimistic - pessimistic
    })

risk_df = pd.DataFrame(risk_rows)

risk_path = OUTPUT_DIR / "scenario_risk_range.csv"

risk_df.to_csv(risk_path, index=False)

# ------------------------------------------------------------
# 5. EXPORT MANAGEMENT SUMMARY
# ------------------------------------------------------------

summary_path = (
    OUTPUT_DIR / "scenario_dashboard_summary.csv"
)

summary.to_csv(summary_path)

print("\nSCENARIO RISK RANGE")
print("-" * 65)

print(risk_df.round(2).to_string(index=False))

print("\nOUTPUTS CREATED")
print("-" * 65)
print("PASS: scenario_revenue.png")
print("PASS: scenario_ebitda.png")
print("PASS: scenario_group_net_profit.png")
print("PASS: scenario_revenue_trend.png")
print("PASS: scenario_risk_range.csv")
print("PASS: scenario_dashboard_summary.csv")

print("\nSCENARIO DASHBOARD COMPLETED SUCCESSFULLY")

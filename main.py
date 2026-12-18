import json
import os
from pathlib import Path
from typing import Any

import pandas as pd
from fastapi import FastAPI, HTTPException, Body
from fastapi.middleware.cors import CORSMiddleware

DEFAULT_PROJECT_DIR = (     Path(__file__).resolve().parent     / "Financial Planning & Analysis (FP&A) Analyst" )
FPNA_PROJECT_DIR = Path(os.getenv("FINSIGHT_FPNA_DIR", str(DEFAULT_PROJECT_DIR))).expanduser()
OUTPUTS_DIR = FPNA_PROJECT_DIR / "outputs"

app = FastAPI(
    title="FinSight AI API",
    description="Financial Intelligence Backend",
    version="1.1.0",
)

ALLOWED_ORIGINS = [
    origin.strip()
    for origin in os.getenv(
        "FINSIGHT_ALLOWED_ORIGINS",
        "http://localhost:3000,http://127.0.0.1:3000"
    ).split(",")
    if origin.strip()
]

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    # Allow Vercel preview and production domains, plus local development.
    allow_origin_regex=r"https://.*\.vercel\.app",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def load_csv(filename: str) -> list[dict[str, Any]]:
    """Load one FP&A output CSV and convert it to JSON-safe records."""
    file_path = OUTPUTS_DIR / filename
    if not file_path.is_file():
        raise HTTPException(
            status_code=404,
            detail={
                "message": f"Required output file not found: {filename}",
                "expected_path": str(file_path),
                "hint": "Run the relevant FP&A Python script first.",
            },
        )
    try:
        dataframe = pd.read_csv(file_path)
        return json.loads(dataframe.to_json(orient="records"))
    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Could not read {filename}: {exc}",
        ) from exc


def file_status(filename: str) -> dict[str, Any]:
    path = OUTPUTS_DIR / filename
    return {"file": filename, "exists": path.is_file(), "path": str(path)}


@app.get("/")
def home():
    return {
        "application": "FinSight AI",
        "message": "Financial Intelligence API is running",
        "status": "operational",
        "version": "1.1.0",
    }


@app.get("/api/health")
def health_check():
    return {
        "status": "healthy",
        "service": "FinSight AI Backend",
        "version": "1.1.0",
        "fpna_project_directory": str(FPNA_PROJECT_DIR),
        "outputs_directory": str(OUTPUTS_DIR),
        "outputs_directory_exists": OUTPUTS_DIR.is_dir(),
    }


@app.get("/api/status")
def project_status():
    filenames = [
        "quarterly_financial_analysis.csv",
        "financial_kpi_analysis.csv",
        "growth_reconciliation.csv",
        "base_case_forecast.csv",
        "scenario_analysis.csv",
        "scenario_comparison_summary.csv",
        "scenario_dashboard_summary.csv",
        "scenario_risk_range.csv",
    ]
    statuses = [file_status(name) for name in filenames]
    return {
        "project": "Tata Consumer Products FP&A Intelligence System",
        "project_directory": str(FPNA_PROJECT_DIR),
        "outputs_directory": str(OUTPUTS_DIR),
        "outputs_directory_exists": OUTPUTS_DIR.is_dir(),
        "files": statuses,
        "available_file_count": sum(item["exists"] for item in statuses),
        "total_expected_files": len(statuses),
    }


@app.get("/api/actuals")
def get_actuals():
    return {
        "dataset": "Quarterly financial analysis",
        "source_file": "quarterly_financial_analysis.csv",
        "records": load_csv("quarterly_financial_analysis.csv"),
    }


@app.get("/api/financial-analysis")
def get_financial_analysis():
    return {
        "dataset": "Financial KPI analysis",
        "source_file": "financial_kpi_analysis.csv",
        "records": load_csv("financial_kpi_analysis.csv"),
    }


@app.get("/api/growth-reconciliation")
def get_growth_reconciliation():
    return {
        "dataset": "Company-reported versus calculated growth",
        "source_file": "growth_reconciliation.csv",
        "records": load_csv("growth_reconciliation.csv"),
    }


@app.get("/api/forecast")
def get_forecast():
    return {
        "dataset": "Base-case analyst forecast",
        "source_file": "base_case_forecast.csv",
        "forecast_type": "Analyst estimate; not company guidance",
        "records": load_csv("base_case_forecast.csv"),
    }


@app.get("/api/scenarios")
def get_scenarios():
    return {
        "dataset": "Illustrative analyst scenarios",
        "source_file": "scenario_analysis.csv",
        "scenario_type": "Analyst assumptions; not company guidance",
        "records": load_csv("scenario_analysis.csv"),
    }


@app.get("/api/scenario-summary")
def get_scenario_summary():
    return {
        "dataset": "Scenario comparison summary",
        "source_file": "scenario_comparison_summary.csv",
        "records": load_csv("scenario_comparison_summary.csv"),
    }


@app.get("/api/scenario-dashboard")
def get_scenario_dashboard():
    return {
        "dataset": "Scenario dashboard summary",
        "source_file": "scenario_dashboard_summary.csv",
        "records": load_csv("scenario_dashboard_summary.csv"),
    }


@app.get("/api/scenario-risk")
def get_scenario_risk():
    return {
        "dataset": "Scenario risk ranges",
        "source_file": "scenario_risk_range.csv",
        "records": load_csv("scenario_risk_range.csv"),
    }


@app.get("/api/dashboard")
def get_dashboard():
    """Return the core datasets used by the FinSight dashboard."""
    return {
        "application": "FinSight AI",
        "company": "Tata Consumer Products Limited",
        "currency": "INR crore",
        "actuals": load_csv("quarterly_financial_analysis.csv"),
        "financial_analysis": load_csv("financial_kpi_analysis.csv"),
        "forecast": load_csv("base_case_forecast.csv"),
        "scenarios": load_csv("scenario_analysis.csv"),
        "scenario_summary": load_csv("scenario_comparison_summary.csv"),
    }


# Optional AI Analyst: works locally without a Gemini key; Gemini is server-side only.
def _local_financial_answer(question: str) -> str:
    actuals = load_csv("quarterly_financial_analysis.csv")
    forecasts, scenarios = [], []
    for filename, target in (("base_case_forecast.csv", forecasts), ("scenario_analysis.csv", scenarios)):
        try:
            target.extend(load_csv(filename))
        except HTTPException:
            pass

    if not actuals:
        return "No quarterly actuals are available. Check the FP&A output CSV files."

    def norm(value):
        return str(value).lower().replace("_", "").replace(" ", "").replace("-", "")

    def get(row, *names):
        indexed = {norm(k): v for k, v in row.items()}
        for name in names:
            value = indexed.get(norm(name))
            if value is not None and str(value).strip() not in ("", "nan", "None"):
                try:
                    return float(value)
                except (TypeError, ValueError):
                    continue
        return None

    def fmt(value):
        return f"₹{value:,.2f} Cr" if value is not None else "not available"

    latest = actuals[-1]
    previous = actuals[-2] if len(actuals) > 1 else None
    revenue_names = ("Revenue_from_Operations_INR_Cr", "Revenue_INR_Cr", "Revenue")
    ebitda_names = ("EBITDA_INR_Cr", "EBITDA")
    profit_names = ("Group_Net_Profit_INR_Cr", "Group_Net_Profit", "Net_Profit")
    period = next((str(v) for k, v in latest.items() if norm(k) in ("quarter", "period")), "Latest available quarter")
    revenue = get(latest, *revenue_names)
    ebitda = get(latest, *ebitda_names)
    profit = get(latest, *profit_names)
    margin = get(latest, "EBITDA_Margin", "EBITDA_Margin_Calculated")
    if margin is None and revenue and ebitda is not None:
        margin = ebitda / revenue
    if margin is not None and margin <= 1:
        margin *= 100

    q = question.lower()
    wants_margin = any(x in q for x in ("margin", "margins", "ebitda margin"))
    wants_revenue = any(x in q for x in ("revenue", "sales", "turnover"))
    wants_profit = any(x in q for x in ("profit", "net income", "earnings"))
    wants_ebitda = "ebitda" in q
    wants_forecast = any(x in q for x in ("forecast", "future", "projection", "outlook", "base case"))
    wants_scenario = any(x in q for x in ("scenario", "risk", "optimistic", "pessimistic"))
    wants_summary = any(x in q for x in ("summar", "performance", "overview", "latest"))

    lines = [f"Latest available actual period: {period}."]
    if wants_summary or not any((wants_margin, wants_revenue, wants_profit, wants_ebitda, wants_forecast, wants_scenario)):
        lines.append(f"Revenue from operations: {fmt(revenue)}; EBITDA: {fmt(ebitda)}; group net profit: {fmt(profit)}.")
        if margin is not None:
            lines.append(f"EBITDA margin: {margin:.2f}%.")
    if previous:
        prev_revenue = get(previous, *revenue_names)
        prev_ebitda = get(previous, *ebitda_names)
        prev_profit = get(previous, *profit_names)
        prev_margin = get(previous, "EBITDA_Margin", "EBITDA_Margin_Calculated")
        if prev_margin is None and prev_revenue and prev_ebitda is not None:
            prev_margin = prev_ebitda / prev_revenue
        if prev_margin is not None and prev_margin <= 1:
            prev_margin *= 100
        prev_period = next((str(v) for k, v in previous.items() if norm(k) in ("quarter", "period")), "previous quarter")

        if wants_margin:
            if margin is not None and prev_margin is not None:
                change = margin - prev_margin
                lines.append(f"EBITDA margin moved from {prev_margin:.2f}% in {prev_period} to {margin:.2f}% in {period}, a change of {change:+.2f} percentage points.")
            else:
                lines.append("EBITDA margin comparison is unavailable because one of the periods is missing margin data.")
        if wants_revenue and revenue is not None and prev_revenue:
            lines.append(f"Revenue changed by {(revenue / prev_revenue - 1) * 100:+.2f}% quarter-on-quarter.")
        if wants_ebitda and ebitda is not None and prev_ebitda:
            lines.append(f"EBITDA changed by {(ebitda / prev_ebitda - 1) * 100:+.2f}% quarter-on-quarter.")
        if wants_profit and profit is not None and prev_profit:
            lines.append(f"Group net profit changed by {(profit / prev_profit - 1) * 100:+.2f}% quarter-on-quarter.")

    if wants_forecast:
        lines.append(f"Base-case forecast records available: {len(forecasts)}.")
        if forecasts:
            lines.append("Forecast figures are analyst estimates, not company guidance. First available forecast records: " + "; ".join(str(r) for r in forecasts[:4]))
        else:
            lines.append("No base-case forecast CSV was found in the connected outputs.")
    if wants_scenario:
        lines.append("Scenario analysis (illustrative analyst estimates, not company guidance):")
        if not scenarios:
            lines.append("No scenario-analysis CSV was found in the connected outputs.")
        else:
            def text_value(row, *names):
                indexed = {norm(k): v for k, v in row.items()}
                for name in names:
                    value = indexed.get(norm(name))
                    if value is not None and str(value).strip().lower() not in ("", "nan", "none"):
                        return str(value).strip()
                return ""

            scenario_names = ("Scenario", "Scenario_Name", "Case")
            scenario_values = sorted({
                text_value(row, *scenario_names) for row in scenarios
                if text_value(row, *scenario_names)
            })
            selected_name = None
            if "pessimistic" in q or "downside" in q or "bear" in q:
                selected_name = next((n for n in scenario_values if "pessim" in n.lower()), None)
            elif "optimistic" in q or "upside" in q or "bull" in q:
                selected_name = next((n for n in scenario_values if "optim" in n.lower()), None)
            elif "base" in q:
                selected_name = next((n for n in scenario_values if "base" in n.lower()), None)

            def scenario_rows(name):
                return [r for r in scenarios if text_value(r, *scenario_names).lower() == name.lower()]

            def scenario_totals(rows):
                fields = {
                    "revenue": ("Forecast_Revenue_INR_Cr", "Forecast_Revenue", "Revenue_INR_Cr"),
                    "ebitda": ("Forecast_EBITDA_INR_Cr", "Forecast_EBITDA", "EBITDA_INR_Cr"),
                    "profit": ("Forecast_Group_Net_Profit_INR_Cr", "Forecast_Group_Net_Profit", "Group_Net_Profit_INR_Cr"),
                }
                totals = {}
                for metric, aliases in fields.items():
                    vals = [get(r, *aliases) for r in rows]
                    vals = [v for v in vals if v is not None]
                    totals[metric] = sum(vals) if vals else None
                return totals

            if selected_name:
                chosen_rows = scenario_rows(selected_name)
                chosen_totals = scenario_totals(chosen_rows)
                lines.append(f"{selected_name} case covers {len(chosen_rows)} forecast quarters.")
                for metric, title in (("revenue", "Revenue"), ("ebitda", "EBITDA"), ("profit", "Group net profit")):
                    value = chosen_totals.get(metric)
                    if value is not None:
                        lines.append(f"{title} across the available forecast horizon: ₹{value:,.2f} Cr.")
                base_name = next((n for n in scenario_values if "base" in n.lower()), None)
                if base_name and "base" not in selected_name.lower():
                    base_totals = scenario_totals(scenario_rows(base_name))
                    for metric, title in (("revenue", "Revenue"), ("ebitda", "EBITDA"), ("profit", "Group net profit")):
                        a, b = chosen_totals.get(metric), base_totals.get(metric)
                        if a is not None and b not in (None, 0):
                            difference = a - b
                            pct = difference / b * 100
                            direction = "lower" if difference < 0 else "higher"
                            lines.append(f"Versus base case, {title.lower()} is ₹{abs(difference):,.2f} Cr {direction} ({pct:+.2f}%).")
                for field, label in (
                    (("Revenue_Growth_Assumption_Pct", "Revenue_Growth_Pct"), "Revenue growth assumption"),
                    (("EBITDA_Margin_Assumption_Pct", "EBITDA_Margin_Pct"), "EBITDA margin assumption"),
                    (("Net_Profit_Margin_Assumption_Pct", "Net_Profit_Margin_Pct"), "Net profit margin assumption"),
                ):
                    vals = [get(r, *field) for r in chosen_rows]
                    vals = [v for v in vals if v is not None]
                    if vals:
                        lines.append(f"{label}: {sum(vals) / len(vals):.2f}% average across the forecast quarters.")
                if "pessim" in selected_name.lower() or "risk" in q or "downside" in q:
                    lines.append("Key downside sensitivities represented here are weaker assumed revenue growth and lower EBITDA/net profit margins. These are model assumptions, not evidence that these events will occur.")
            else:
                lines.append(f"Available scenario cases: {', '.join(scenario_values) if scenario_values else 'scenario labels unavailable'}.")
                lines.append("Ask about the pessimistic, base or optimistic case for a concise comparison of forecast revenue, EBITDA and group net profit.")
            lines.append("All scenario figures are illustrative analyst estimates, not company guidance.")


    if wants_summary:
        lines.append("Figures are from the connected quarterly actuals. Quarter-on-quarter comparisons use the immediately preceding available quarter.")
    lines.append("The dataset does not establish the causes of performance; no causal explanation is inferred.")
    return "\n".join(lines)


@app.post("/api/analyst")
def ask_financial_analyst(payload: dict = Body(...)):
    question = str(payload.get("question", "")).strip()
    if not question:
        raise HTTPException(status_code=400, detail="Enter a financial question.")
    if len(question) > 2000:
        raise HTTPException(status_code=400, detail="Question is too long (maximum 2,000 characters).")
    local_answer = _local_financial_answer(question)
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        return {"answer": local_answer, "mode": "local", "model": "rule-based financial analyst"}
    # Gemini is called only from this backend. Never return or log the API key.
    import urllib.request
    import urllib.error
    model = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip()
    context = {
        "actuals": load_csv("quarterly_financial_analysis.csv"),
        "forecast": load_csv("base_case_forecast.csv"),
        "scenarios": load_csv("scenario_analysis.csv"),
        "currency": "INR crore",
    }
    prompt = (
        "You are FinSight AI, a careful FP&A analyst. Answer the user's question using ONLY the supplied data. "
        "Do not invent figures, causes, company budgets, or management guidance. Clearly distinguish historical actuals "
        "from analyst forecasts and illustrative scenarios. Forecasts/scenarios are not company guidance. If the data "
        "does not support an answer, say so. Show simple calculations where useful and keep the answer concise.\n\n"
        f"DATA: {json.dumps(context, ensure_ascii=False, default=str)}\n\nQUESTION: {question}"
    )
    body = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode("utf-8")
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=25) as response:
            result = json.loads(response.read().decode("utf-8"))
        answer = result["candidates"][0]["content"]["parts"][0]["text"]
        return {"answer": answer, "mode": "gemini", "model": model}
    except Exception:
        # Graceful fallback: the feature remains usable even if Gemini is unavailable.
        return {"answer": local_answer + "\n\nNote: Gemini was unavailable for this request, so the local analyst was used.", "mode": "local-fallback", "model": "rule-based financial analyst"}

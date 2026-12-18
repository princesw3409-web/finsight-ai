"""Tata Consumer Products (TCPL) - FP&A Excel management dashboard.

Independent portfolio project. All monetary values are INR crore.
Run from the project root:  python src/build_excel_dashboard.py
"""
import hashlib
import math
import re
import sys
from copy import copy
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
OUTPUT_DIR = ROOT / "outputs"
OUTPUT_FILE = OUTPUT_DIR / "Tata_Consumer_FP&A_Management_Dashboard.xlsx"
REPORT_FILE = OUTPUT_DIR / "dashboard_test_report.txt"
BASE_CSV = OUTPUT_DIR / "base_case_forecast.csv"
SCENARIO_CSV = OUTPUT_DIR / "scenario_analysis.csv"

SHEETS = ["Executive Dashboard", "Historical Actuals", "Base Forecast",
          "Scenario Analysis", "Assumptions", "Sources"]
SCENARIOS = ["Optimistic", "Base", "Pessimistic"]

REV = "Revenue_from_Operations_INR_Cr"
EBITDA = "EBITDA_INR_Cr"
PROFIT = "Group_Net_Profit_INR_Cr"
REV_YOY = "Company_Reported_Revenue_YoY_Growth_Pct"
EBITDA_YOY = "Company_Reported_EBITDA_YoY_Growth_Pct"
F_REV = "Forecast_Revenue_INR_Cr"
F_EBITDA = "Forecast_EBITDA_INR_Cr"
F_PROFIT = "Forecast_Group_Net_Profit_INR_Cr"

FONT = "Calibri"
NAVY, BLUE, TEAL, GREEN = "0B1F3A", "1F4E79", "2A7F9E", "2E7D5B"
SLATE, PALE, BAND, WHITE, GREY = "8497B0", "EEF3F8", "E3F1EA", "FFFFFF", "595959"

MONEY = '"₹"#,##0.00'
MONEY_CR = '"₹"#,##0" Cr"'
PCT = "0.00%"
DATE = "dd-mmm-yyyy"


# ------------------------------------------------------------ data
def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def locate_source():
    books = sorted(p for p in DATA_DIR.glob("*.xlsx") if not p.name.startswith("~$"))
    if not books:
        raise FileNotFoundError(f"No Excel workbook found in {DATA_DIR}")
    verified = [p for p in books if "VERIFIED" in p.name.upper()]
    return (verified or books)[0]


def require(df, columns, label, rows=None):
    missing = [c for c in columns if c not in df.columns]
    if missing:
        raise ValueError(f"{label}: missing columns {missing}")
    if rows is not None and len(df) != rows:
        raise ValueError(f"{label}: expected {rows} rows, found {len(df)}")
    empty = [c for c in columns if df[c].isna().any()]
    if empty:
        raise ValueError(f"{label}: missing values in {empty}")


def require_non_negative(df, columns, label):
    bad = [c for c in columns if (pd.to_numeric(df[c], errors="raise") < 0).any()]
    if bad:
        raise ValueError(f"{label}: negative financial values in {bad}")


def read_actuals(source):
    df = pd.read_excel(source, sheet_name="Quarterly_Actuals")
    require(df, ["Quarter", "Quarter_End", REV, EBITDA, PROFIT, REV_YOY], "Actuals", 8)
    require_non_negative(df, [REV, EBITDA, PROFIT], "Actuals")
    df["Quarter_End"] = pd.to_datetime(df["Quarter_End"])
    return df.sort_values("Quarter_End").reset_index(drop=True)


def load_inputs():
    for path, script in [(BASE_CSV, "forecast_model.py"), (SCENARIO_CSV, "scenario_analysis.py")]:
        if not path.exists():
            raise FileNotFoundError(f"{path} not found. Run {script} first.")
    source = locate_source()
    actuals = read_actuals(source)

    fc = pd.read_csv(BASE_CSV)
    require(fc, ["Quarter", "Quarter_End", "Comparable_Actual_Quarter",
                 "Comparable_Actual_Revenue_INR_Cr", F_REV, F_EBITDA, F_PROFIT,
                 "Assumed_Revenue_Growth_Pct", "Assumed_EBITDA_Margin_Pct",
                 "Assumed_Group_Net_Profit_Margin_Pct", "Forecast_Type"], "Base forecast", 4)
    require_non_negative(fc, [F_REV, F_EBITDA, F_PROFIT], "Base forecast")
    fc["Quarter_End"] = pd.to_datetime(fc["Quarter_End"])
    fc = fc.sort_values("Quarter_End").reset_index(drop=True)

    sc = pd.read_csv(SCENARIO_CSV)
    require(sc, ["Quarter", "Scenario", "Revenue_Growth_Assumption_Pct",
                 "EBITDA_Margin_Assumption_Pct", "Net_Profit_Margin_Assumption_Pct",
                 F_REV, F_EBITDA, F_PROFIT], "Scenario analysis", 12)
    require_non_negative(sc, [F_REV, F_EBITDA, F_PROFIT], "Scenario analysis")
    for name in SCENARIOS:
        quarters = sorted(sc.loc[sc["Scenario"] == name, "Quarter"])
        if quarters != sorted(fc["Quarter"]):
            raise ValueError(f"Scenario '{name}' must cover the four forecast quarters once each.")
    return source, actuals, fc, sc


def profit_yoy_column(actuals):
    found = [c for c in actuals.columns
             if "Company" in c and "Profit" in c and "YoY" in c]
    if found and pd.notna(actuals[found[0]].iloc[-1]):
        return found[0]
    return None


def scenario_adjustments(sc):
    """Read the scenario adjustments (percentage points) from the data itself."""
    cols = ["Revenue_Growth_Assumption_Pct", "EBITDA_Margin_Assumption_Pct",
            "Net_Profit_Margin_Assumption_Pct"]
    base = sc[sc["Scenario"] == "Base"].set_index("Quarter")[cols]
    result = {}
    for name in ("Optimistic", "Pessimistic"):
        diff = sc[sc["Scenario"] == name].set_index("Quarter")[cols] - base
        if (diff.max() - diff.min()).abs().max() > 1e-6:
            raise ValueError(f"{name} adjustments differ between quarters.")
        result[name] = [round(float(v), 6) for v in diff.iloc[0]]
    return result


# ------------------------------------------------------------ styling
def fill(color):
    return PatternFill("solid", fgColor=color)


def put(ws, ref, value=None, fmt=None, bold=False, size=10, color="000000",
        bg=None, h="left", wrap=False, italic=False, merge=None):
    cell = ws[ref]
    cell.value = value
    cell.font = Font(name=FONT, size=size, bold=bold, italic=italic, color=color)
    cell.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    if fmt:
        cell.number_format = fmt
    if bg:
        cell.fill = fill(bg)
    if merge:
        ws.merge_cells(f"{ref}:{merge}")
        if bg:
            for row in ws[f"{ref}:{merge}"]:
                for part in row:
                    part.fill = fill(bg)
    return cell


def title_block(ws, title, subtitle, first, last):
    put(ws, f"{first}1", title, bold=True, size=20, color=WHITE, bg=NAVY, merge=f"{last}1")
    put(ws, f"{first}2", subtitle, italic=True, color=GREY, merge=f"{last}2")
    ws.row_dimensions[1].height = 36


def data_sheet(ws, title, subtitle, headers, rows, formats, widths, table_name):
    """Title, header row 4, data from row 5, Excel table with filters."""
    last = get_column_letter(len(headers))
    title_block(ws, title, subtitle, "A", last)
    for c, header in enumerate(headers, 1):
        col = get_column_letter(c)
        put(ws, f"{col}4", header, bold=True, color=WHITE, bg=BLUE, h="center", wrap=True)
        ws.column_dimensions[col].width = widths[c - 1]
    ws.row_dimensions[4].height = 30
    for r, row in enumerate(rows, 5):
        for c, value in enumerate(row, 1):
            number = isinstance(value, (int, float)) or str(value).startswith("=")
            put(ws, f"{get_column_letter(c)}{r}", value, fmt=formats[c - 1],
                h="right" if number else "left", wrap=not number)
    table = Table(displayName=table_name, ref=f"A4:{last}{len(rows) + 4}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "B5"
    ws.print_title_rows = "4:4"


def page_setup(ws):
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3


# ------------------------------------------------------------ detail sheets
def build_historical(ws, actuals, np_col):
    headers = ["Quarter", "Quarter End", "Revenue (₹ Cr)", "EBITDA (₹ Cr)",
               "Group Net Profit (₹ Cr)", "EBITDA Margin", "Net Profit Margin",
               "Company Revenue YoY", "Company EBITDA YoY"]
    if np_col:
        headers.append("Company Net Profit YoY")
    rows = []
    for i, a in actuals.iterrows():
        r = i + 5
        row = [str(a["Quarter"]), a["Quarter_End"].to_pydatetime(), float(a[REV]),
               float(a[EBITDA]), float(a[PROFIT]),
               f"=IFERROR(D{r}/C{r},0)", f"=IFERROR(E{r}/C{r},0)"]
        for col in [REV_YOY, EBITDA_YOY] + ([np_col] if np_col else []):
            value = a.get(col)
            row.append(float(value) / 100 if pd.notna(value) else None)
        rows.append(row)
    n = len(headers)
    data_sheet(ws, "HISTORICAL FINANCIAL ACTUALS",
               "Company-published quarterly headline data | INR crore", headers, rows,
               [None, DATE, MONEY, MONEY, MONEY] + [PCT] * (n - 5),
               [16, 14] + [17] * (n - 2), "tblActuals")
    ws.conditional_formatting.add("F5:G12", DataBarRule(
        start_type="num", start_value=0, end_type="max", color="9CC3D5"))
    ws.conditional_formatting.add(f"H5:{get_column_letter(n)}12", CellIsRule(
        operator="lessThan", formula=["0"], font=Font(color="C00000")))


def build_forecast(ws, fc):
    headers = ["Quarter", "Quarter End", "Comparable Actual Quarter",
               "Comparable Actual Revenue (₹ Cr)", "Forecast Revenue (₹ Cr)",
               "Forecast EBITDA (₹ Cr)", "Forecast Group Net Profit (₹ Cr)",
               "Revenue Growth Assumption", "EBITDA Margin Assumption",
               "Net Profit Margin Assumption", "Classification"]
    rows = [[f["Quarter"], f["Quarter_End"].to_pydatetime(), f["Comparable_Actual_Quarter"],
             float(f["Comparable_Actual_Revenue_INR_Cr"]), float(f[F_REV]),
             float(f[F_EBITDA]), float(f[F_PROFIT]),
             float(f["Assumed_Revenue_Growth_Pct"]) / 100,
             float(f["Assumed_EBITDA_Margin_Pct"]) / 100,
             float(f["Assumed_Group_Net_Profit_Margin_Pct"]) / 100,
             f["Forecast_Type"]] for _, f in fc.iterrows()]
    data_sheet(ws, "BASE CASE FINANCIAL FORECAST",
               "Independent analyst estimates | Not company guidance | INR crore",
               headers, rows, [None, DATE, None] + [MONEY] * 4 + [PCT] * 3 + [None],
               [16, 14, 18, 20, 18, 18, 20, 16, 16, 16, 34], "tblForecast")


def build_scenarios(ws, sc):
    headers = ["Quarter", "Scenario", "Revenue Growth", "EBITDA Margin",
               "Net Profit Margin", "Revenue (₹ Cr)", "EBITDA (₹ Cr)",
               "Group Net Profit (₹ Cr)"]
    rows = [[s["Quarter"], s["Scenario"],
             float(s["Revenue_Growth_Assumption_Pct"]) / 100,
             float(s["EBITDA_Margin_Assumption_Pct"]) / 100,
             float(s["Net_Profit_Margin_Assumption_Pct"]) / 100,
             float(s[F_REV]), float(s[F_EBITDA]), float(s[F_PROFIT])]
            for _, s in sc.iterrows()]
    data_sheet(ws, "THREE-SCENARIO ANALYSIS",
               "Illustrative analyst scenarios | Not company guidance | INR crore",
               headers, rows, [None, None] + [PCT] * 3 + [MONEY] * 3,
               [16, 16, 16, 16, 18, 18, 18, 24], "tblScenarios")
    for name, color in [("Optimistic", BAND), ("Pessimistic", "FBE9E7")]:
        ws.conditional_formatting.add(f"A5:H{len(rows) + 4}", FormulaRule(
            formula=[f'$B5="{name}"'], fill=PatternFill(bgColor=color)))


def build_assumptions(ws, sc):
    adj = scenario_adjustments(sc)
    pp = '+0.00" pp";-0.00" pp";0.00" pp"'
    method = "Average over the latest four actual quarters: "
    rows = [
        ["Revenue growth - Base", "='Base Forecast'!H5", "Analyst assumption",
         method + "company-reported revenue YoY growth"],
        ["EBITDA margin - Base", "='Base Forecast'!I5", "Analyst assumption",
         method + "calculated EBITDA margin"],
        ["Group net profit margin - Base", "='Base Forecast'!J5", "Analyst assumption",
         method + "calculated group net profit margin"],
    ]
    labels = ["revenue growth", "EBITDA margin", "net profit margin"]
    for name in ("Optimistic", "Pessimistic"):
        for label, value in zip(labels, adj[name]):
            rows.append([f"{name} {label} adjustment", value,
                         "Illustrative scenario assumption",
                         f"Percentage-point change to base {label}"])
    rows += [
        ["Forecast base", "Prior-year quarter", "Model design",
         "Comparable prior-year quarter revenue x (1 + growth)"],
        ["Forecast horizon", "4 quarters", "Model design", "Q3 FY2026-27 to Q2 FY2027-28"],
        ["Currency", "INR crore", "Reporting convention", "All monetary values"],
        ["Actuals frequency", "Quarterly", "Source limitation",
         "No monthly actuals created or interpolated"],
        ["Company budget", "Not publicly available", "Disclosure limitation",
         "Estimates are not internal company budgets or management guidance"],
    ]
    data_sheet(ws, "FORECAST ASSUMPTIONS & METHODOLOGY",
               "Analyst assumptions are separate from company-reported actuals",
               ["Assumption", "Value", "Classification", "Methodology"], rows,
               [None] * 4, [42, 22, 32, 72], "tblAssumptions")
    for r in range(5, 14):
        ws[f"B{r}"].number_format = PCT if r <= 7 else pp


def build_sources(ws, source):
    """Copy Source_Register unchanged (values and hyperlinks)."""
    wb = load_workbook(source, data_only=True)
    if "Source_Register" not in wb.sheetnames:
        wb.close()
        raise ValueError("Source_Register sheet not found in the source workbook.")
    src = wb["Source_Register"]
    for row in src.iter_rows():
        for cell in row:
            new = ws.cell(cell.row, cell.column, cell.value)
            new.font = Font(name=FONT, size=10)
            new.alignment = Alignment(vertical="top", wrap_text=True)
            link = cell.hyperlink.target if cell.hyperlink else None
            if not link and str(cell.value).startswith("http"):
                link = str(cell.value)
            if link:
                new.hyperlink = link
                new.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    wb.close()
    for c in range(1, ws.max_column + 1):
        longest = max(len(str(ws.cell(r, c).value or "")) for r in range(1, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(c)].width = min(max(longest + 3, 14), 60)
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    if ws.max_row > 1 and all(isinstance(h, str) and h for h in headers) \
            and len({h.lower() for h in headers}) == len(headers):
        table = Table(displayName="tblSources", ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)
    else:  # layout is not table-shaped (e.g. has a title row): filters only
        ws.auto_filter.ref = ref
    ws.freeze_panes = "A2"


# ------------------------------------------------------------ dashboard
def short_label(quarter):
    """'Q3 FY2024-25' -> 'Q3 FY25'"""
    match = re.match(r"(Q\d)\s*FY\s*\d{4}-(\d{2})", quarter)
    return f"{match[1]} FY{match[2]}" if match else quarter


def anchor(chart, col0, row0, col1, row1):
    """Pin a chart to a cell rectangle (zero-based, end exclusive)."""
    gap = 45000
    chart.anchor = TwoCellAnchor(_from=AnchorMarker(col=col0, row=row0, colOff=gap),
                                 to=AnchorMarker(col=col1, row=row1, colOff=-0))


def tidy_chart(chart, title, y_title):
    chart.title = title
    chart.title.overlay = False
    chart.roundedCorners = False
    chart.y_axis.title = y_title
    chart.y_axis.title.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.number_format = "#,##0"
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(
        ln=LineProperties(solidFill="D9D9D9"))


def revenue_chart(ws, ymax):
    shade = BarChart()
    shade.add_data(Reference(ws, min_col=21, min_row=9, max_row=21), titles_from_data=True)
    shade.set_categories(Reference(ws, min_col=18, min_row=10, max_row=21))
    shade.gapWidth = 0
    shade.series[0].graphicalProperties.solidFill = BAND
    shade.series[0].graphicalProperties.line.noFill = True

    lines = LineChart()
    lines.add_data(Reference(ws, min_col=19, max_col=20, min_row=9, max_row=21),
                   titles_from_data=True)
    for series, color, dash in zip(lines.series, [BLUE, GREEN], ["solid", "dash"]):
        series.smooth = False
        series.marker.symbol = "circle"
        series.marker.size = 7
        series.marker.graphicalProperties = GraphicalProperties(solidFill=color)
        series.marker.graphicalProperties.line.solidFill = color
        series.graphicalProperties.line.solidFill = color
        series.graphicalProperties.line.width = 32000
        series.graphicalProperties.line.prstDash = dash
        series.dLbls = DataLabelList()
        series.dLbls.showVal = True
        for flag in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
            setattr(series.dLbls, flag, False)
        series.dLbls.position = "t"

    tidy_chart(shade, "Revenue: actuals to Q2 FY27 | shaded area = analyst forecast",
               "INR crore")
    shade.y_axis.scaling.min = 0
    shade.y_axis.scaling.max = ymax
    shade.legend.position = "b"
    shade.legend.overlay = False
    shade.display_blanks = "gap"
    shade += lines
    anchor(shade, 1, 9, 16, 27)
    ws.add_chart(shade)


def scenario_chart(ws, title, value_col, col0, col1):
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=value_col, min_row=42, max_row=45),
                   titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=2, min_row=43, max_row=45))
    tidy_chart(chart, title, "INR crore")
    chart.y_axis.scaling.min = 0
    chart.legend = None
    chart.gapWidth = 60
    series = chart.series[0]
    for idx, color in enumerate([GREEN, BLUE, SLATE]):
        point = DataPoint(idx=idx)
        point.graphicalProperties = GraphicalProperties(solidFill=color)
        series.dPt.append(point)
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    for flag in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(chart.dataLabels, flag, False)
    chart.dataLabels.position = "outEnd"
    anchor(chart, col0, 46, col1, 62)
    ws.add_chart(chart)


def section(ws, row, text, first="B", last="P"):
    put(ws, f"{first}{row}", text, bold=True, size=12, color=WHITE, bg=NAVY,
        merge=f"{last}{row}")
    ws.row_dimensions[row].height = 20


def table_row(ws, row, spans, values, formats, header=False):
    for (first, last), value, fmt in zip(spans, values, formats):
        put(ws, f"{first}{row}", value, fmt=None if header else fmt,
            bold=header, color=WHITE if header else "000000",
            bg=BLUE if header else (PALE if row % 2 == 0 else None),
            h="center" if header else ("left" if fmt is None else "right"),
            wrap=header, merge=f"{last}{row}" if last != first else None)
        if not header:
            ws[f"{first}{row}"].border = Border(bottom=Side(style="thin", color="D9E1F2"))


def build_dashboard(ws, actuals, fc, np_col):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.column_dimensions["A"].width = 2
    for c in range(2, 17):
        ws.column_dimensions[get_column_letter(c)].width = 12.5
    ws.column_dimensions["Q"].width = 4
    for col in "RSTU":
        ws.column_dimensions[col].width = 18
    title_block(ws, "TATA CONSUMER PRODUCTS | FP&A MANAGEMENT DASHBOARD",
                "Company-published actuals and independent analyst estimates | INR crore | "
                "Not company guidance or internal budgets", "B", "P")

    ha = "'Historical Actuals'"
    last = len(actuals) + 4
    cards = [("LATEST REVENUE", f"={ha}!C{last}", MONEY_CR),
             ("LATEST EBITDA", f"={ha}!D{last}", MONEY_CR),
             ("LATEST GROUP NET PROFIT", f"={ha}!E{last}", MONEY_CR),
             ("EBITDA MARGIN", f"={ha}!F{last}", PCT),
             ("NET PROFIT MARGIN", f"={ha}!G{last}", PCT)]
    for i, (label, formula, fmt) in enumerate(cards):
        a, b = get_column_letter(2 + i * 3), get_column_letter(4 + i * 3)
        put(ws, f"{a}4", label, bold=True, size=9, color=WHITE, bg=BLUE, h="center",
            merge=f"{b}4")
        put(ws, f"{a}5", formula, fmt=fmt, bold=True, size=22, color=NAVY, bg=PALE,
            h="center", merge=f"{b}6")
        put(ws, f"{a}7", f'={ha}!A{last}&" actual"', size=9, color=GREY, bg=PALE,
            h="center", merge=f"{b}7")
    for r in (5, 6):
        ws.row_dimensions[r].height = 21

    section(ws, 9, "REVENUE TREND: HISTORICAL ACTUALS AND BASE FORECAST")

    # Chart data (outside the print area). Truly blank cells keep the series apart.
    ymax = math.ceil(max(actuals[REV].max(), fc[F_REV].max()) * 1.15 / 1000) * 1000
    put(ws, "R8", "CHART DATA (INR crore)", bold=True, color=NAVY)
    for col, head in zip("RSTU", ["Period", "Actual revenue", "Forecast revenue",
                                  "Forecast period"]):
        put(ws, f"{col}9", head, bold=True, color=WHITE, bg=SLATE, h="center")
    quarters = list(actuals["Quarter"]) + list(fc["Quarter"])
    for i, quarter in enumerate(quarters):
        r = 10 + i
        put(ws, f"R{r}", short_label(str(quarter)))
        if i < len(actuals):
            put(ws, f"S{r}", f"={ha}!C{5 + i}", fmt="#,##0")
        else:
            put(ws, f"T{r}", f"='Base Forecast'!E{5 + i - len(actuals)}", fmt="#,##0")
            put(ws, f"U{r}", ymax, fmt="#,##0", color="808080")
    revenue_chart(ws, ymax)

    section(ws, 29, "HISTORICAL PERFORMANCE (ACTUALS)", "B", "G")
    section(ws, 29, "BASE FORECAST (ANALYST ESTIMATE)", "I", "P")
    hist = [(c, c) for c in "BCDEFG"]
    table_row(ws, 30, hist, ["Quarter", "Revenue", "EBITDA", "Group Net Profit",
              "EBITDA Margin", "Net Profit Margin"], [None] * 6, header=True)
    for i in range(len(actuals)):
        s = 5 + i
        table_row(ws, 31 + i, hist, [f"={ha}!{c}{s}" for c in "ACDEFG"],
                  [None, MONEY_CR, MONEY_CR, MONEY_CR, PCT, PCT])
    ahead = [("I", "J"), ("K", "L"), ("M", "N"), ("O", "P")]
    table_row(ws, 30, ahead, ["Quarter", "Revenue", "EBITDA", "Group Net Profit"],
              [None] * 4, header=True)
    for i in range(len(fc)):
        s = 5 + i
        table_row(ws, 31 + i, ahead, [f"='Base Forecast'!{c}{s}" for c in "AEFG"],
                  [None, MONEY_CR, MONEY_CR, MONEY_CR])
    table_row(ws, 35, ahead, ["Four-quarter total", "=SUM(K31:K34)", "=SUM(M31:M34)",
              "=SUM(O31:O34)"], [None, MONEY_CR, MONEY_CR, MONEY_CR])
    for col in "IKMO":
        ws[f"{col}35"].font = Font(name=FONT, size=10, bold=True)
    ws.row_dimensions[30].height = 28

    section(ws, 41, "SCENARIO COMPARISON: FOUR-QUARTER TOTALS (ILLUSTRATIVE ANALYST ASSUMPTIONS)")
    spans = [("B", "D"), ("E", "G"), ("H", "J"), ("K", "M"), ("N", "P")]
    table_row(ws, 42, spans, ["Scenario", "Revenue", "EBITDA", "Group Net Profit",
              "Revenue vs Base"], [None] * 5, header=True)
    for r, name in enumerate(SCENARIOS, 43):
        sums = [f"=SUMIFS('Scenario Analysis'!${c}$5:${c}$16,"
                f"'Scenario Analysis'!$B$5:$B$16,$B{r})" for c in "FGH"]
        table_row(ws, r, spans, [name] + sums + [f"=IFERROR(E{r}/$E$44-1,0)"],
                  [None, MONEY_CR, MONEY_CR, MONEY_CR, '+0.00%;-0.00%;0.00%'])
    scenario_chart(ws, "Four-Quarter Revenue", 5, 1, 6)
    scenario_chart(ws, "Four-Quarter EBITDA", 8, 6, 11)
    scenario_chart(ws, "Four-Quarter Group Net Profit", 11, 11, 16)

    section(ws, 64, "MANAGEMENT INSIGHTS")
    pct = '"+0.00%;-0.00%;0.00%"'
    money = '"+#,##0;-#,##0;0"'

    def growth(label, reported_col, value_col):
        if reported_col:
            return (f'="{label} YoY growth (company-reported), "&{ha}!A{last}&": "'
                    f'&TEXT({ha}!{reported_col}{last},{pct})')
        return (f'="{label} YoY growth (calculated vs same quarter last year), "&{ha}!A{last}'
                f'&": "&TEXT({ha}!{value_col}{last}/{ha}!{value_col}{last - 4}-1,{pct})')

    def versus(name, r):
        parts = [f'&"{label} "&TEXT({c}{r}-{c}44,{money})&" Cr ("&TEXT({c}{r}/{c}44-1,{pct})&")"'
                 for label, c in [("revenue", "E"), ("; EBITDA", "H"), ("; net profit", "K")]]
        return f'="{name} vs Base, four quarters: "' + "".join(parts)

    ebitda_reported = "I" if pd.notna(actuals.get(EBITDA_YOY, pd.Series([None])).iloc[-1]) else None
    insights = [growth("Revenue", "H", "C"), growth("EBITDA", ebitda_reported, "D"),
                growth("Group net profit", "J" if np_col else None, "E"),
                f'="EBITDA margin, "&{ha}!A{last}&": "&TEXT({ha}!F{last},"0.00%")',
                versus("Optimistic upside", 43), versus("Pessimistic downside", 45)]
    for r, formula in enumerate(insights, 65):
        put(ws, f"B{r}", formula, size=11, wrap=True, bg=PALE if r % 2 else None,
            merge=f"P{r}")
        ws.row_dimensions[r].height = 19
    put(ws, "B72", "Forecasts and scenarios are independent, illustrative analyst estimates. "
        "They are not Tata Consumer Products guidance or budgets.", italic=True, size=9,
        color=GREY, merge="P72")

    ws.freeze_panes = "A8"
    ws.print_area = "A1:P72"
    for row in (28, 63):
        ws.row_breaks.append(Break(id=row))


# ------------------------------------------------------------ build
def build(source, actuals, fc, sc):
    wb = Workbook()

    # openpyxl writes formulas but does not calculate them. These settings
    # instruct Microsoft Excel to recalculate formulas when the workbook
    # is opened and whenever it is saved.
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcOnSave = True

    wb.active.title = SHEETS[0]
    ws = {SHEETS[0]: wb.active}
    ws.update({name: wb.create_sheet(name) for name in SHEETS[1:]})
    np_col = profit_yoy_column(actuals)
    build_historical(ws["Historical Actuals"], actuals, np_col)
    build_forecast(ws["Base Forecast"], fc)
    build_scenarios(ws["Scenario Analysis"], sc)
    build_assumptions(ws["Assumptions"], sc)
    build_sources(ws["Sources"], source)
    build_dashboard(ws[SHEETS[0]], actuals, fc, np_col)
    for sheet in wb.worksheets:
        sheet.sheet_view.showGridLines = sheet.title != SHEETS[0]
        page_setup(sheet)
    OUTPUT_DIR.mkdir(exist_ok=True)
    try:
        wb.save(OUTPUT_FILE)
    except PermissionError:
        raise PermissionError(f"Close {OUTPUT_FILE.name} in Excel and run again.")


# ------------------------------------------------------------ tests
def close(a, b):
    return math.isclose(float(a), float(b), rel_tol=1e-9, abs_tol=1e-6)


def rectangle(chart):
    a, b = chart.anchor._from, chart.anchor.to
    return a.col, a.row, b.col, b.row


def overlaps(p, q):
    return p[0] < q[2] and q[0] < p[2] and p[1] < q[3] and q[1] < p[3]


def run_tests(source, actuals, fc, sc, hashes):
    results = []

    def test(name, check):
        try:
            detail = check()
            results.append((name, True, detail or ""))
        except Exception as error:  # report every failure, do not stop at the first
            results.append((name, False, f"{type(error).__name__}: {error}"))

    def expect(condition, message):
        if not condition:
            raise AssertionError(message)

    wb = load_workbook(OUTPUT_FILE)
    dash, hist, base, scen = (wb[n] for n in SHEETS[:4])

    def t1():
        expect(OUTPUT_FILE.exists(), "output missing")

    def t2():
        expect(wb.sheetnames == SHEETS, f"sheets are {wb.sheetnames}")

    def t3():
        fresh = read_actuals(source)
        for i, a in fresh.iterrows():
            r = i + 5
            expect(hist[f"A{r}"].value == str(a["Quarter"]), f"quarter mismatch row {r}")
            for col, name in zip("CDE", [REV, EBITDA, PROFIT]):
                expect(close(hist[f"{col}{r}"].value, a[name]), f"value mismatch {col}{r}")
        return "8 quarters match the source workbook"

    def t4():
        dates = list(actuals["Quarter_End"]) + list(fc["Quarter_End"])
        months = [d.year * 12 + d.month for d in dates]
        expect(all(b - a == 3 for a, b in zip(months, months[1:])),
               "quarter ends are not twelve consecutive quarters")
        for i in range(12):
            r = 10 + i
            expect((dash[f"S{r}"].value is not None) == (i < 8), f"actual series wrong at S{r}")
            expect((dash[f"T{r}"].value is not None) == (i >= 8), f"forecast series wrong at T{r}")
        for i, f in fc.iterrows():
            expect(close(base[f"E{i + 5}"].value, f[F_REV]), "forecast value altered")
        return "8 actual then 4 forecast, no overlap"

    def t5():
        rows = [(scen[f"A{r}"].value, scen[f"B{r}"].value) for r in range(5, 17)]
        expect(len(set(rows)) == 12, "duplicate or missing scenario rows")
        for name in SCENARIOS:
            expect(sum(s == name for _, s in rows) == 4, f"{name} lacks four quarters")

    def t6():
        charts = dash._charts
        expect(len(charts) == 4, f"expected 4 charts, found {len(charts)}")
        xml_refs = []
        for chart in charts:
            parts = [chart] + [c for c in chart._charts if c is not chart]
            xml_refs.append([s.val.numRef.f for p in parts for s in p.series])
        flat = " ".join(ref for refs in xml_refs for ref in refs)
        for wanted in ["$S$10:$S$21", "$T$10:$T$21", "$E$43:$E$45",
                       "$H$43:$H$45", "$K$43:$K$45"]:
            expect(wanted in flat, f"no chart uses {wanted}")
        boxes = [rectangle(c) for c in charts]
        for i, box in enumerate(boxes):
            expect(not any(overlaps(box, other) for other in boxes[i + 1:]), "charts overlap")
        tables = [(1, 29, 16, 39), (1, 41, 16, 45), (17, 7, 21, 21), (1, 63, 16, 72)]
        expect(not any(overlaps(b, t) for b in boxes for t in tables), "chart covers a table")
        return "4 charts, separate actual/forecast series, no overlap"

    def t7():
        for path, digest in hashes.items():
            expect(sha256(path) == digest, f"input file changed: {path.name}")
        window = actuals.tail(4)
        growth = fc["Assumed_Revenue_Growth_Pct"].iloc[0]
        em = fc["Assumed_EBITDA_Margin_Pct"].iloc[0]
        pm = fc["Assumed_Group_Net_Profit_Margin_Pct"].iloc[0]
        expect(close(growth, window[REV_YOY].mean()), "growth differs from reported 4Q average")
        expect(close(em, (window[EBITDA] / window[REV] * 100).mean()), "EBITDA margin differs")
        expect(close(pm, (window[PROFIT] / window[REV] * 100).mean()), "profit margin differs")
        by_quarter = actuals.set_index("Quarter")[REV]
        for _, f in fc.iterrows():
            comparable = by_quarter[f["Comparable_Actual_Quarter"]]
            expect(close(comparable, f["Comparable_Actual_Revenue_INR_Cr"]),
                   "comparable revenue does not match actuals")
            expect(close(f[F_REV], comparable * (1 + growth / 100)), "forecast revenue differs")
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    expect(not (isinstance(cell.value, str) and "#REF!" in cell.value),
                           f"broken reference {ws.title}!{cell.coordinate}")
        return "inputs unchanged, methodology reproduces the CSV"

    def t8():
        calc = wb.calculation
        expect(calc.calcMode == "auto", "Excel calculation mode is not automatic")
        expect(calc.fullCalcOnLoad is True, "fullCalcOnLoad is not enabled")
        expect(calc.forceFullCalc is True, "forceFullCalc is not enabled")
        expect(calc.calcOnSave is True, "calcOnSave is not enabled")
        return "Excel is instructed to recalculate formulas on open and save"

    for name, check in [("1 Workbook creation", t1), ("2 Worksheets", t2),
                        ("3 Historical actuals", t3), ("4 Forecast and transition", t4),
                        ("5 Scenarios", t5), ("6 Charts", t6), ("7 Financial integrity", t7),
                        ("8 Excel formula recalculation", t8)]:
        test(name, check)
    wb.close()
    return results


def main():
    source, actuals, fc, sc = load_inputs()
    hashes = {p: sha256(p) for p in (source, BASE_CSV, SCENARIO_CSV)}
    build(source, actuals, fc, sc)
    results = run_tests(source, actuals, fc, sc, hashes)
    lines = [f"Source workbook: {source.name}", f"Python: {sys.version.split()[0]}"]
    lines += [f"{'PASS' if ok else 'FAIL'}  Test {name}  {detail}".rstrip()
              for name, ok, detail in results]
    failed = sum(not ok for _, ok, _ in results)
    lines.append(f"OVERALL: {'FAIL' if failed else 'PASS'} ({len(results) - failed}/{len(results)})")
    report = "\n".join(lines)
    REPORT_FILE.write_text(report + "\n", encoding="utf-8")
    print(report)
    print(f"Output: {OUTPUT_FILE}")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
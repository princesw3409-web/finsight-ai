"use client";

import { useEffect, useRef, useState } from "react";
import * as XLSX from "xlsx";

type SheetInspection = {
  headers: string[];
  rows: Record<string, unknown>[];
  totalRows: number;
  blankCells: number;
  duplicateRows: number;
  emptyRows: number;
};

type WorkbookData = {
  fileName: string;
  fileSize: number;
  sheetNames: string[];
  activeSheet: string;
  sheets: Record<string, SheetInspection>;
};

const navItems = [
  { icon: "◫", label: "Overview" },
  { icon: "⇧", label: "Upload Data" },
  { icon: "▤", label: "Data Quality" },
  { icon: "⌁", label: "Financial Analysis" },
  { icon: "↗", label: "Forecasting" },
  { icon: "◉", label: "Scenario Planning" },
  { icon: "▧", label: "Reports & Exports" },
  { icon: "✧", label: "AI Analyst" },
];

type DashboardMetric = "Revenue" | "EBITDA" | "Group Net Profit" | "EBITDA Margin" | "Net Profit Margin";

type DashboardRow = {
  period: string;
  revenue: number;
  ebitda: number;
  netProfit: number;
  ebitdaMargin: number;
  netProfitMargin: number;
  revenueYoY: number | null;
  ebitdaYoY: number | null;
  netProfitYoY: number | null;
};

function findGrowthColumn(headers: string[], measure: "revenue" | "ebitda" | "profit") {
  const candidates = headers.filter((header) => /yoy|year.?on.?year/i.test(header));
  if (measure === "revenue") return candidates.find((h) => /revenue/i.test(h)) ?? null;
  if (measure === "ebitda") return candidates.find((h) => /ebitda/i.test(h)) ?? null;
  return candidates.find((h) => /net.?profit|profit/i.test(h)) ?? null;
}

function toGrowth(value: unknown): number | null {
  const parsed = toNumber(value);
  return parsed === null ? null : parsed > 1 ? parsed : parsed * 100;
}

function DashboardWorkspace({
  workbookData,
  onNavigate,
}: {
  workbookData: WorkbookData | null;
  onNavigate: (page: string) => void;
}) {
  const candidates = workbookData
    ? workbookData.sheetNames
        .map((name) => ({ name, data: workbookData.sheets[name], map: detectFinancialColumns(workbookData.sheets[name].headers) }))
        .filter((item) => item.map.revenue && item.map.ebitda && item.map.netProfit && item.data.rows.length > 0)
        .sort((a, b) => {
          const score = (name: string) => /quarterly.?actuals/i.test(name) ? 3 : /annual.?highlights/i.test(name) ? 2 : 1;
          return score(b.name) - score(a.name);
        })
    : [];
  const [selectedSheet, setSelectedSheet] = useState("");
  const [selectedMetric, setSelectedMetric] = useState<DashboardMetric>("Revenue");
  const active = candidates.find((item) => item.name === selectedSheet) ?? candidates[0] ?? null;

  const rows: DashboardRow[] = active ? active.data.rows.map((row) => {
    const revenue = toNumber(row[active.map.revenue!]);
    const ebitda = toNumber(row[active.map.ebitda!]);
    const netProfit = toNumber(row[active.map.netProfit!]);
    if (revenue === null || ebitda === null || netProfit === null || revenue === 0) return null;
    const headers = active.data.headers;
    const revenueGrowthCol = findGrowthColumn(headers, "revenue");
    const ebitdaGrowthCol = findGrowthColumn(headers, "ebitda");
    const profitGrowthCol = findGrowthColumn(headers, "profit");
    return {
      period: active.map.period ? String(row[active.map.period] ?? "Unlabelled period") : `Period ${active.data.rows.indexOf(row) + 1}`,
      revenue, ebitda, netProfit,
      ebitdaMargin: ebitda / revenue * 100,
      netProfitMargin: netProfit / revenue * 100,
      revenueYoY: revenueGrowthCol ? toGrowth(row[revenueGrowthCol]) : null,
      ebitdaYoY: ebitdaGrowthCol ? toGrowth(row[ebitdaGrowthCol]) : null,
      netProfitYoY: profitGrowthCol ? toGrowth(row[profitGrowthCol]) : null,
    };
  }).filter((row): row is DashboardRow => row !== null) : [];

  const latest = rows.length ? rows[rows.length - 1] : null;
  const previous = rows.length > 1 ? rows[rows.length - 2] : null;
  const metricValue = (row: DashboardRow, metric: DashboardMetric) => {
    if (metric === "Revenue") return row.revenue;
    if (metric === "EBITDA") return row.ebitda;
    if (metric === "Group Net Profit") return row.netProfit;
    if (metric === "EBITDA Margin") return row.ebitdaMargin;
    return row.netProfitMargin;
  };
  const formatValue = (value: number | null, isPercent = false) => value === null ? "—" : isPercent ? `${value.toFixed(2)}%` : `₹${value.toLocaleString("en-IN", { maximumFractionDigits: 2 })} Cr`;
  const changePct = (current: number, prior: number | null | undefined) => prior === null || prior === undefined || prior === 0 ? null : (current / prior - 1) * 100;
  const marginChange = latest && previous ? latest.ebitdaMargin - previous.ebitdaMargin : null;
  const growthLabel = (value: number | null) => value === null ? "—" : `${value >= 0 ? "+" : ""}${value.toFixed(1)}%`;
  const kpis = latest ? [
    { label: "TOTAL REVENUE", value: formatValue(latest.revenue), change: latest.revenueYoY !== null ? growthLabel(latest.revenueYoY) : growthLabel(changePct(latest.revenue, previous?.revenue)), icon: "↗" },
    { label: "EBITDA", value: formatValue(latest.ebitda), change: latest.ebitdaYoY !== null ? growthLabel(latest.ebitdaYoY) : growthLabel(changePct(latest.ebitda, previous?.ebitda)), icon: "◈" },
    { label: "NET PROFIT", value: formatValue(latest.netProfit), change: latest.netProfitYoY !== null ? growthLabel(latest.netProfitYoY) : growthLabel(changePct(latest.netProfit, previous?.netProfit)), icon: "◉" },
    { label: "EBITDA MARGIN", value: formatValue(latest.ebitdaMargin, true), change: marginChange === null ? "—" : `${marginChange >= 0 ? "+" : ""}${marginChange.toFixed(2)} pp`, icon: "⌁" },
  ] : [];

  const values = rows.map((row) => metricValue(row, selectedMetric));
  const isPercent = selectedMetric.includes("Margin");
  const width = 800;
  const height = 230;
  const min = values.length ? Math.min(...values) : 0;
  const max = values.length ? Math.max(...values) : 1;
  const range = max - min || Math.max(Math.abs(max) * 0.1, 1);
  const points = values.map((value, index) => ({
    x: values.length <= 1 ? width / 2 : 12 + index / (values.length - 1) * (width - 24),
    y: height - 18 - ((value - min + range * 0.08) / (range * 1.16)) * (height - 36),
    value,
  }));
  const line = points.map((point) => `${point.x},${point.y}`).join(" ");
  const area = points.length ? `12,${height} ${line} ${width - 12},${height}` : "";
  const latestMetric = latest ? metricValue(latest, selectedMetric) : null;
  const priorMetric = previous ? metricValue(previous, selectedMetric) : null;
  const selectedChange = latestMetric === null ? null : changePct(latestMetric, priorMetric);

  return (
    <>
      <div className="mb-6 grid grid-cols-1 gap-4 sm:grid-cols-2 xl:grid-cols-4">
        {kpis.length ? kpis.map((metric) => (
          <div key={metric.label} className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5 shadow-lg shadow-black/10">
            <div className="flex items-center justify-between"><p className="text-[10px] font-semibold tracking-[1.5px] text-slate-400">{metric.label}</p><span className="text-xl text-emerald-400">{metric.icon}</span></div>
            <p className="mt-5 text-2xl font-bold tracking-tight">{metric.value}</p>
            <p className="mt-2 text-xs text-emerald-400">{metric.change} <span className="text-slate-500">{latest?.revenueYoY !== null && latest?.revenueYoY !== undefined ? "company-reported YoY where available" : "vs previous period"}</span></p>
          </div>
        )) : ["TOTAL REVENUE", "EBITDA", "NET PROFIT", "EBITDA MARGIN"].map((label) => (
          <div key={label} className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5"><p className="text-[10px] font-semibold tracking-[1.5px] text-slate-400">{label}</p><p className="mt-5 text-2xl font-bold">—</p><p className="mt-2 text-xs text-slate-500">Upload a workbook to calculate</p></div>
        ))}
      </div>

      <div className="grid grid-cols-1 gap-5 xl:grid-cols-3">
        <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5 xl:col-span-2">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div><h3 className="font-semibold">Interactive financial trends</h3><p className="mt-1 text-xs text-slate-500">{active ? `${active.name} · ${rows.length} valid periods` : "Upload a workbook to explore historical financial trends"}</p></div>
            {active && candidates.length > 1 && <select value={active.name} onChange={(event) => setSelectedSheet(event.target.value)} className="rounded-lg border border-white/10 bg-[#091520] px-3 py-2 text-xs text-slate-200">{candidates.map((item) => <option key={item.name} value={item.name}>{item.name}</option>)}</select>}
            <select aria-label="Financial metric" value={selectedMetric} onChange={(event) => setSelectedMetric(event.target.value as DashboardMetric)} className="rounded-lg border border-emerald-400/20 bg-[#091520] px-3 py-2 text-xs text-slate-200">
              {(["Revenue", "EBITDA", "Group Net Profit", "EBITDA Margin", "Net Profit Margin"] as DashboardMetric[]).map((metric) => <option key={metric} value={metric}>{metric}</option>)}
            </select>
          </div>
          {latest && points.length ? (
            <>
              <div className="mt-6 flex flex-wrap items-end justify-between gap-3"><div><p className="text-xs text-slate-500">Latest {selectedMetric}</p><p className="mt-1 text-2xl font-bold text-emerald-300">{formatValue(latestMetric, isPercent)}</p></div><p className={`text-xs ${selectedChange !== null && selectedChange < 0 ? "text-amber-300" : "text-emerald-300"}`}>{selectedChange === null ? "No prior period comparison" : `${selectedChange >= 0 ? "+" : ""}${selectedChange.toFixed(2)}% vs previous period`}</p></div>
              <div className="mt-5 h-56 w-full"><svg viewBox={`0 0 ${width} ${height}`} preserveAspectRatio="none" className="h-full w-full overflow-visible" role="img" aria-label={`${selectedMetric} trend across uploaded periods`}>
                <defs><linearGradient id="dashboardMetricFill" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor="#10b981" stopOpacity="0.32"/><stop offset="100%" stopColor="#10b981" stopOpacity="0.01"/></linearGradient></defs>
                {[0, 0.25, 0.5, 0.75, 1].map((fraction) => { const y = 12 + fraction * (height - 24); return <line key={fraction} x1="0" y1={y} x2={width} y2={y} stroke="#243746" strokeDasharray="5 6"/>; })}
                <polygon points={area} fill="url(#dashboardMetricFill)"/><polyline points={line} fill="none" stroke="#34d399" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round"/>
                {points.map((point, index) => <circle key={`${rows[index].period}-${index}`} cx={point.x} cy={point.y} r="5" fill="#34d399" stroke="#061019" strokeWidth="2"><title>{`${rows[index].period}: ${formatValue(point.value, isPercent)}`}</title></circle>)}
              </svg></div>
              <div className="mt-3 grid gap-1 text-center text-[9px] text-slate-500" style={{ gridTemplateColumns: `repeat(${rows.length}, minmax(0, 1fr))` }}>{rows.map((row, index) => <span key={`${row.period}-${index}`} className="truncate" title={row.period}>{row.period}</span>)}</div>
              <div className="mt-4 flex justify-between text-xs text-slate-400"><span>{selectedMetric} · uploaded workbook values</span><span className="text-emerald-400">{isPercent ? "%" : "₹ Crore"}</span></div>
            </>
          ) : <div className="mt-6 flex min-h-64 flex-col items-center justify-center rounded-xl border border-dashed border-white/10 p-6 text-center"><p className="font-semibold">No financial history available yet</p><p className="mt-2 max-w-md text-sm leading-6 text-slate-500">Upload a workbook containing identifiable Revenue, EBITDA and Net Profit columns. The dashboard will calculate its KPIs from the uploaded worksheet.</p><button onClick={() => onNavigate("Upload Data")} className="mt-4 rounded-lg bg-emerald-400 px-4 py-2 text-sm font-semibold text-[#061019]">Upload workbook</button></div>}
        </div>

        <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
          <h3 className="font-semibold">Profitability overview</h3><p className="mt-1 text-xs text-slate-500">{latest ? `Latest period · ${latest.period}` : "Waiting for uploaded data"}</p>
          <div className="mt-8 flex items-center justify-center"><div className="flex h-40 w-40 items-center justify-center rounded-full border-[14px] border-emerald-400/70 shadow-[0_0_35px_rgba(52,211,153,0.12)]"><div className="text-center"><p className="text-3xl font-bold">{latest ? `${latest.ebitdaMargin.toFixed(2)}%` : "—"}</p><p className="text-[10px] text-slate-400">EBITDA margin</p></div></div></div>
          <div className="mt-7 space-y-3 text-sm"><div className="flex justify-between"><span className="text-slate-400">Net profit margin</span><span>{latest ? `${latest.netProfitMargin.toFixed(2)}%` : "—"}</span></div><div className="flex justify-between"><span className="text-slate-400">Revenue growth</span><span className="text-emerald-400">{latest?.revenueYoY !== null && latest?.revenueYoY !== undefined ? `${latest.revenueYoY.toFixed(2)}%` : growthLabel(changePct(latest?.revenue ?? 0, previous?.revenue))}</span></div></div>
        </div>

        <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5 xl:col-span-2"><h3 className="font-semibold">Financial intelligence</h3><p className="mt-1 text-xs text-slate-500">Calculated observations from the selected workbook</p><div className="mt-5 space-y-3"><div className="rounded-xl border border-emerald-400/10 bg-emerald-400/5 p-4"><p className="text-sm font-medium text-emerald-300">{latest && previous && latest.ebitdaMargin > previous.ebitdaMargin ? "EBITDA margin improved" : "Profitability monitoring"}</p><p className="mt-1 text-xs leading-5 text-slate-400">{latest && previous ? `EBITDA margin ${latest.ebitdaMargin > previous.ebitdaMargin ? "increased" : "decreased or remained flat"} from ${previous.ebitdaMargin.toFixed(2)}% to ${latest.ebitdaMargin.toFixed(2)}%. This is a calculated comparison, not a causal explanation.` : "Upload at least two comparable periods to calculate margin movement."}</p></div><div className="rounded-xl border border-white/5 bg-white/[0.02] p-4"><p className="text-sm font-medium">Forecast and scenario planning</p><p className="mt-1 text-xs leading-5 text-slate-400">Compare baseline expectations with alternative analyst assumptions.</p><button onClick={() => onNavigate("Forecasting")} className="mt-3 text-xs text-emerald-300 hover:text-emerald-200">Open forecasting →</button></div></div></div>
        <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5"><h3 className="font-semibold">Data workspace</h3><p className="mt-1 text-xs text-slate-500">{workbookData ? workbookData.fileName : "Your next step"}</p><div className="mt-6 flex h-24 items-center justify-center rounded-xl border border-dashed border-emerald-400/30 bg-emerald-400/[0.03] text-3xl text-emerald-300">⇧</div><p className="mt-4 text-center text-sm">{workbookData ? `${workbookData.sheetNames.length} worksheets inspected` : "Upload your financial workbook"}</p><button onClick={() => onNavigate("Upload Data")} className="mt-4 w-full rounded-xl border border-emerald-400/30 py-2.5 text-sm text-emerald-300 hover:bg-emerald-400/10">{workbookData ? "Change workbook" : "Get started"}</button></div>
      </div>
    </>
  );
}

function formatBytes(bytes: number) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function inspectSheet(workbook: XLSX.WorkBook, sheetName: string) {
  const worksheet = workbook.Sheets[sheetName];
  const matrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null, raw: false, blankrows: true }) as unknown[][];
  const nonEmpty = matrix.filter((row) => row.some((cell) => cell !== null && String(cell).trim() !== ""));
  if (!nonEmpty.length) return { headers: [] as string[], rows: [] as Record<string, unknown>[], totalRows: 0, blankCells: 0, duplicateRows: 0, emptyRows: matrix.length };

  const rawHeaders = nonEmpty[0];
  const used = new Map<string, number>();
  const headers = rawHeaders.map((cell, i) => {
    const base = cell === null || String(cell).trim() === "" ? `Column ${i + 1}` : String(cell).trim();
    const count = (used.get(base) ?? 0) + 1;
    used.set(base, count);
    return count === 1 ? base : `${base} (${count})`;
  });

  const rows = nonEmpty.slice(1).map((row) => {
    const record: Record<string, unknown> = {};
    headers.forEach((header, index) => { record[header] = row[index] ?? null; });
    return record;
  });

  let blankCells = 0;
  rows.forEach((row) => headers.forEach((header) => {
    const value = row[header];
    if (value === null || value === undefined || String(value).trim() === "") blankCells++;
  }));
  const signatures = rows.map((row) => JSON.stringify(headers.map((header) => row[header] ?? null)));
  return {
    headers, rows, totalRows: rows.length, blankCells,
    duplicateRows: signatures.length - new Set(signatures).size,
    emptyRows: matrix.length - nonEmpty.length,
  };
}

function UploadWorkspace({
  workbookData,
  onWorkbookLoaded,
  onSheetChange,
}: {
  workbookData: WorkbookData | null;
  onWorkbookLoaded: (data: WorkbookData) => void;
  onSheetChange: (sheetName: string) => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const sheetData = workbookData?.sheets[workbookData.activeSheet] ?? null;

  async function handleFile(file?: File) {
    if (!file) return;
    setError("");
    const extension = file.name.split(".").pop()?.toLowerCase();

    if (!["xlsx", "xls"].includes(extension ?? "")) {
      setError("Please select an Excel workbook (.xlsx or .xls).");
      return;
    }
    if (file.size > 20 * 1024 * 1024) {
      setError("Maximum file size is 20 MB for this prototype.");
      return;
    }
    if (!file.size) {
      setError("The selected file is empty.");
      return;
    }

    setLoading(true);
    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
      if (!workbook.SheetNames.length) throw new Error("No worksheets were found.");

      // Inspect every worksheet once and retain its results in memory.
      const sheets: Record<string, SheetInspection> = {};
      workbook.SheetNames.forEach((sheetName) => {
        sheets[sheetName] = inspectSheet(workbook, sheetName);
      });

      onWorkbookLoaded({
        fileName: file.name,
        fileSize: file.size,
        sheetNames: workbook.SheetNames,
        activeSheet: workbook.SheetNames[0],
        sheets,
      });
    } catch (err) {
      setError(`Unable to read workbook: ${err instanceof Error ? err.message : "Unknown file error"}`);
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="space-y-6">
      <div>
        <p className="text-xs font-semibold uppercase tracking-[2px] text-emerald-400">DATA INGESTION</p>
        <h3 className="mt-2 text-xl font-semibold">Upload your financial workbook</h3>
        <p className="mt-1 max-w-2xl text-sm text-slate-400">
          Upload an Excel file. FinSight AI inspects every worksheet and lets you switch between previews and data-quality checks.
        </p>
      </div>

      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xls"
        className="hidden"
        onChange={(event) => handleFile(event.target.files?.[0])}
      />

      <div
        onDragOver={(event) => { event.preventDefault(); setDragging(true); }}
        onDragLeave={() => setDragging(false)}
        onDrop={(event) => {
          event.preventDefault();
          setDragging(false);
          handleFile(event.dataTransfer.files?.[0]);
        }}
        className={`flex min-h-64 flex-col items-center justify-center rounded-2xl border border-dashed p-8 text-center transition ${
          dragging ? "border-emerald-300 bg-emerald-400/10" : "border-emerald-400/30 bg-emerald-400/[0.03]"
        }`}
      >
        <span className="mb-4 flex h-16 w-16 items-center justify-center rounded-2xl border border-emerald-400/20 bg-emerald-400/10 text-3xl text-emerald-300">⇧</span>
        <p className="text-lg font-semibold">{loading ? "Inspecting all worksheets…" : "Drag and drop your Excel file here"}</p>
        <p className="mt-2 text-sm text-slate-400">or browse your computer</p>
        <button
          type="button"
          onClick={() => inputRef.current?.click()}
          disabled={loading}
          className="mt-4 rounded-lg bg-emerald-400 px-5 py-2.5 text-sm font-semibold text-[#061019] hover:bg-emerald-300 disabled:opacity-50"
        >
          {loading ? "Please wait…" : "Choose Excel file"}
        </button>
        <p className="mt-4 text-xs text-slate-500">Supported: .xlsx, .xls · Maximum: 20 MB</p>
      </div>

      {error && <div role="alert" className="rounded-xl border border-red-400/20 bg-red-400/10 p-4 text-sm text-red-200">{error}</div>}

      {workbookData && (
        <div className="space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-emerald-400/20 bg-emerald-400/5 p-4">
            <div>
              <p className="text-sm font-semibold text-emerald-300">Workbook loaded successfully</p>
              <p className="mt-1 text-sm text-slate-300">{workbookData.fileName} · {formatBytes(workbookData.fileSize)}</p>
            </div>
            <span className="rounded-lg border border-emerald-400/20 px-3 py-1.5 text-xs text-emerald-300">
              {workbookData.sheetNames.length} worksheet(s) inspected
            </span>
          </div>

          <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
            <label htmlFor="worksheet-select" className="mb-2 block text-sm font-semibold">Choose worksheet</label>
            <select
              id="worksheet-select"
              value={workbookData.activeSheet}
              onChange={(event) => onSheetChange(event.target.value)}
              className="w-full rounded-xl border border-white/10 bg-[#091520] px-4 py-3 text-sm text-slate-100 outline-none focus:border-emerald-400/50 sm:max-w-md"
            >
              {workbookData.sheetNames.map((sheetName) => (
                <option key={sheetName} value={sheetName}>{sheetName}</option>
              ))}
            </select>
            <p className="mt-2 text-xs text-slate-500">
              All worksheets are retained from this upload. Select a sheet to view its data and quality checks.
            </p>
          </div>

          {sheetData && (
            <>
              <div className="grid grid-cols-2 gap-3 xl:grid-cols-4">
                {[
                  ["Data rows", sheetData.totalRows],
                  ["Columns", sheetData.headers.length],
                  ["Blank cells", sheetData.blankCells],
                  ["Duplicate rows", sheetData.duplicateRows],
                ].map(([label, value]) => (
                  <div key={label} className="rounded-xl border border-white/10 bg-[#0c1b28] p-4">
                    <p className="text-xs text-slate-400">{label}</p>
                    <p className="mt-2 text-2xl font-bold">{value}</p>
                  </div>
                ))}
              </div>

              <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h4 className="font-semibold">Worksheet preview</h4>
                    <p className="mt-1 text-xs text-slate-400">First 10 data rows</p>
                  </div>
                  <p className="text-xs text-slate-400">Sheet: <span className="text-emerald-300">{workbookData.activeSheet}</span></p>
                </div>

                {sheetData.headers.length === 0 ? (
                  <p className="mt-5 text-sm text-amber-300">This worksheet is empty or has no readable header row.</p>
                ) : (
                  <div className="mt-4 overflow-x-auto rounded-xl border border-white/10">
                    <table className="min-w-full text-left text-xs">
                      <thead className="bg-white/5 text-slate-300">
                        <tr>{sheetData.headers.map((header) => <th key={header} className="whitespace-nowrap px-4 py-3 font-semibold">{header}</th>)}</tr>
                      </thead>
                      <tbody>
                        {sheetData.rows.slice(0, 10).map((row, index) => (
                          <tr key={index} className="border-t border-white/[0.06] text-slate-400">
                            {sheetData.headers.map((header) => (
                              <td key={header} className="max-w-64 whitespace-nowrap px-4 py-3">
                                {row[header] === null || row[header] === undefined || row[header] === ""
                                  ? <span className="text-amber-300">Blank</span>
                                  : String(row[header])}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>

              <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
                <h4 className="font-semibold">Data-quality checks · {workbookData.activeSheet}</h4>
                <div className="mt-4 space-y-3 text-sm">
                  <div className="flex justify-between gap-3">
                    <span className="text-slate-400">Blank cells</span>
                    <span className={sheetData.blankCells ? "text-amber-300" : "text-emerald-300"}>
                      {sheetData.blankCells ? `${sheetData.blankCells} found` : "None detected"}
                    </span>
                  </div>
                  <div className="flex justify-between gap-3">
                    <span className="text-slate-400">Duplicate rows</span>
                    <span className={sheetData.duplicateRows ? "text-amber-300" : "text-emerald-300"}>
                      {sheetData.duplicateRows ? `${sheetData.duplicateRows} found` : "None detected"}
                    </span>
                  </div>
                  <div className="flex justify-between gap-3">
                    <span className="text-slate-400">Empty rows excluded from analysis</span>
                    <span className="text-slate-300">{sheetData.emptyRows}</span>
                  </div>
                  <p className="border-t border-white/10 pt-3 text-xs leading-5 text-slate-500">
                    Preliminary structural checks only. FinSight AI has not modified, removed, or overwritten uploaded data.
                  </p>
                </div>
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
}


type FinancialColumnMap = {
  period: string | null;
  revenue: string | null;
  ebitda: string | null;
  netProfit: string | null;
};

function detectFinancialColumns(headers: string[]): FinancialColumnMap {
  const find = (patterns: RegExp[]) =>
    headers.find((header) => patterns.some((pattern) => pattern.test(header))) ?? null;

  return {
    period: find([/quarter/i, /financial.?year/i, /period/i, /date/i, /^year$/i]),
    revenue: find([/revenue.*operations/i, /revenue/i, /turnover/i, /sales/i]),
    ebitda: find([/ebitda/i]),
    netProfit: find([/group.?net.?profit/i, /net.?profit/i, /\bpat\b/i, /profit.?after.?tax/i]),
  };
}

function toNumber(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (value === null || value === undefined || value === "") return null;
  const cleaned = String(value).replace(/[₹,\s]/g, "").replace(/%$/, "");
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : null;
}

function formatCr(value: number | null) {
  return value === null ? "—" : `₹${value.toLocaleString("en-IN", { maximumFractionDigits: 2 })} Cr`;
}

function FinancialAnalysisWorkspace({ workbookData }: { workbookData: WorkbookData | null }) {
  const candidateSheets = workbookData
    ? workbookData.sheetNames
        .map((name) => ({ name, data: workbookData.sheets[name], map: detectFinancialColumns(workbookData.sheets[name].headers) }))
        .filter((item) => item.map.revenue && item.map.ebitda && item.map.netProfit && item.data.rows.length > 0)
    : [];

  const [selectedSheet, setSelectedSheet] = useState("");
  const activeCandidate = candidateSheets.find((item) => item.name === selectedSheet) ?? candidateSheets[0] ?? null;

  if (!workbookData) {
    return (
      <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-8">
        <h3 className="text-lg font-semibold">Financial analysis needs a workbook</h3>
        <p className="mt-2 text-sm text-slate-400">Upload an Excel workbook first. FinSight AI will identify revenue, EBITDA and net profit columns from the worksheet headers.</p>
      </div>
    );
  }

  if (!activeCandidate) {
    return (
      <div className="rounded-2xl border border-amber-400/20 bg-amber-400/5 p-6">
        <h3 className="font-semibold text-amber-200">No complete financial table detected</h3>
        <p className="mt-2 text-sm leading-6 text-slate-400">A worksheet needs identifiable Revenue, EBITDA and Net Profit columns. Check that the uploaded workbook has a header row and numeric financial values.</p>
        <p className="mt-3 text-xs text-slate-500">Worksheets inspected: {workbookData.sheetNames.join(", ")}</p>
      </div>
    );
  }

  const { data, map } = activeCandidate;
  const validRows = data.rows.map((row) => ({
    period: map.period ? String(row[map.period] ?? "Unlabelled period") : "Unlabelled period",
    revenue: toNumber(row[map.revenue!]),
    ebitda: toNumber(row[map.ebitda!]),
    netProfit: toNumber(row[map.netProfit!]),
  })).filter((row) => row.revenue !== null && row.ebitda !== null && row.netProfit !== null);

  const latest = validRows[validRows.length - 1] ?? null;
  const ebitdaMargin = latest && latest.revenue !== 0 ? (latest.ebitda! / latest.revenue!) * 100 : null;
  const netProfitMargin = latest && latest.revenue !== 0 ? (latest.netProfit! / latest.revenue!) * 100 : null;

  return (
    <div className="space-y-6">
      <div>
        <p className="text-xs font-semibold uppercase tracking-[2px] text-emerald-400">AUTOMATED FINANCIAL ANALYSIS</p>
        <h3 className="mt-2 text-xl font-semibold">Financial column recognition</h3>
        <p className="mt-1 text-sm text-slate-400">FinSight AI matches column names to common financial concepts, then calculates basic profitability KPIs.</p>
      </div>

      <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
        <label htmlFor="financial-sheet-select" className="mb-2 block text-sm font-semibold">Financial worksheet</label>
        <select
          id="financial-sheet-select"
          value={activeCandidate.name}
          onChange={(event) => setSelectedSheet(event.target.value)}
          className="w-full rounded-xl border border-white/10 bg-[#091520] px-4 py-3 text-sm text-slate-100 outline-none focus:border-emerald-400/50 sm:max-w-md"
        >
          {candidateSheets.map((item) => <option key={item.name} value={item.name}>{item.name}</option>)}
        </select>
        <div className="mt-4 grid gap-3 sm:grid-cols-2 xl:grid-cols-4">
          {[
            ["Period", map.period],
            ["Revenue", map.revenue],
            ["EBITDA", map.ebitda],
            ["Net profit", map.netProfit],
          ].map(([label, value]) => (
            <div key={label} className="rounded-xl border border-emerald-400/15 bg-emerald-400/[0.04] p-3">
              <p className="text-xs text-slate-500">{label} column</p>
              <p className="mt-1 break-words text-sm font-medium text-emerald-200">{value ?? "Not detected"}</p>
            </div>
          ))}
        </div>
        <p className="mt-4 text-xs text-slate-500">Column matching is heuristic. Review the detected labels before relying on the results.</p>
      </div>

      {latest ? (
        <>
          <div className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
            {[
              ["Latest period", latest.period],
              ["Revenue", formatCr(latest.revenue)],
              ["EBITDA", formatCr(latest.ebitda)],
              ["Group net profit", formatCr(latest.netProfit)],
            ].map(([label, value]) => (
              <div key={label} className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
                <p className="text-xs text-slate-400">{label}</p>
                <p className="mt-3 break-words text-xl font-bold">{value}</p>
              </div>
            ))}
          </div>

          <div className="grid gap-4 sm:grid-cols-2">
            <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
              <p className="text-sm text-slate-400">EBITDA margin</p>
              <p className="mt-2 text-3xl font-bold text-emerald-300">{ebitdaMargin === null ? "—" : `${ebitdaMargin.toFixed(2)}%`}</p>
              <p className="mt-2 text-xs text-slate-500">Calculated as EBITDA ÷ Revenue × 100</p>
            </div>
            <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
              <p className="text-sm text-slate-400">Net profit margin</p>
              <p className="mt-2 text-3xl font-bold text-emerald-300">{netProfitMargin === null ? "—" : `${netProfitMargin.toFixed(2)}%`}</p>
              <p className="mt-2 text-xs text-slate-500">Calculated as Net profit ÷ Revenue × 100</p>
            </div>
          </div>

          <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-5">
            <h4 className="font-semibold">Detected financial history</h4>
            <p className="mt-1 text-xs text-slate-500">{validRows.length} rows with numeric values across all three financial measures</p>
            <div className="mt-4 overflow-x-auto rounded-xl border border-white/10">
              <table className="min-w-full text-left text-xs">
                <thead className="bg-white/5 text-slate-300"><tr>
                  <th className="whitespace-nowrap px-4 py-3">Period</th>
                  <th className="whitespace-nowrap px-4 py-3">Revenue (₹ Cr)</th>
                  <th className="whitespace-nowrap px-4 py-3">EBITDA (₹ Cr)</th>
                  <th className="whitespace-nowrap px-4 py-3">Net profit (₹ Cr)</th>
                  <th className="whitespace-nowrap px-4 py-3">EBITDA margin</th>
                  <th className="whitespace-nowrap px-4 py-3">Net profit margin</th>
                </tr></thead>
                <tbody>{validRows.map((row, index) => (
                  <tr key={`${row.period}-${index}`} className="border-t border-white/[0.06] text-slate-300">
                    <td className="whitespace-nowrap px-4 py-3">{row.period}</td>
                    <td className="whitespace-nowrap px-4 py-3">{row.revenue!.toLocaleString("en-IN")}</td>
                    <td className="whitespace-nowrap px-4 py-3">{row.ebitda!.toLocaleString("en-IN")}</td>
                    <td className="whitespace-nowrap px-4 py-3">{row.netProfit!.toLocaleString("en-IN")}</td>
                    <td className="whitespace-nowrap px-4 py-3">{row.revenue ? `${((row.ebitda! / row.revenue!) * 100).toFixed(2)}%` : "—"}</td>
                    <td className="whitespace-nowrap px-4 py-3">{row.revenue ? `${((row.netProfit! / row.revenue!) * 100).toFixed(2)}%` : "—"}</td>
                  </tr>
                ))}</tbody>
              </table>
            </div>
          </div>
        </>
      ) : (
        <div className="rounded-xl border border-amber-400/20 bg-amber-400/5 p-4 text-sm text-amber-200">The detected columns exist, but no rows contain numeric values in all three financial measures.</div>
      )}
    </div>
  );
}

/* ───────────────────────── Stage 4.1 · Forecasting module ───────────────────────── */

type ForecastRow = {
  quarter: string;
  quarterEnd: string;
  comparableQuarter: string;
  comparableActualRevenue: number;
  forecastRevenue: number;
  forecastEbitda: number;
  forecastNetProfit: number;
  revenueGrowthPct: number;
  ebitdaMarginPct: number;
  netProfitMarginPct: number;
  forecastType: string;
};

type ForecastData = {
  fileName: string;
  fileSize: number;
  rows: ForecastRow[];
};

const FORECAST_COLUMNS = [
  "Quarter",
  "Quarter_End",
  "Comparable_Actual_Quarter",
  "Comparable_Actual_Revenue_INR_Cr",
  "Forecast_Revenue_INR_Cr",
  "Forecast_EBITDA_INR_Cr",
  "Forecast_Group_Net_Profit_INR_Cr",
  "Assumed_Revenue_Growth_Pct",
  "Assumed_EBITDA_Margin_Pct",
  "Assumed_Group_Net_Profit_Margin_Pct",
  "Forecast_Type",
] as const;

type ForecastColumn = (typeof FORECAST_COLUMNS)[number];

const FORECAST_NUMERIC_COLUMNS: ForecastColumn[] = [
  "Comparable_Actual_Revenue_INR_Cr",
  "Forecast_Revenue_INR_Cr",
  "Forecast_EBITDA_INR_Cr",
  "Forecast_Group_Net_Profit_INR_Cr",
  "Assumed_Revenue_Growth_Pct",
  "Assumed_EBITDA_Margin_Pct",
  "Assumed_Group_Net_Profit_Margin_Pct",
];

function parseForecastCsv(text: string): { rows: ForecastRow[]; errors: string[] } {
  let matrix: unknown[][];
  try {
    // raw: true keeps every cell as the original string, so nothing is silently converted to a date or number.
    const workbook = XLSX.read(text.replace(/^\uFEFF/, ""), { type: "string", raw: true });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    if (!sheet) return { rows: [], errors: ["The file does not contain any readable data."] };
    matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true, blankrows: false }) as unknown[][];
  } catch (err) {
    return { rows: [], errors: [`The file could not be parsed as CSV: ${err instanceof Error ? err.message : "unknown error"}`] };
  }
  if (!matrix.length) return { rows: [], errors: ["The file is empty."] };

  const headerCells = matrix[0].map((cell) => String(cell ?? "").trim().toLowerCase());
  const index = {} as Record<ForecastColumn, number>;
  const missing: string[] = [];
  FORECAST_COLUMNS.forEach((column) => {
    const position = headerCells.indexOf(column.toLowerCase());
    if (position < 0) missing.push(column);
    else index[column] = position;
  });
  if (missing.length) return { rows: [], errors: [`Missing required column(s): ${missing.join(", ")}.`] };

  const errors: string[] = [];
  const rows: ForecastRow[] = [];
  const seenQuarters = new Set<string>();

  matrix.slice(1).forEach((cells, i) => {
    const line = i + 2; // line number in the file, header = line 1
    if (!cells.some((cell) => cell !== null && String(cell).trim() !== "")) return;
    const str = (column: ForecastColumn) => String(cells[index[column]] ?? "").trim();
    const values = {} as Record<ForecastColumn, number | null>;
    let rowOk = true;

    FORECAST_NUMERIC_COLUMNS.forEach((column) => {
      const parsed = toNumber(cells[index[column]]);
      values[column] = parsed;
      if (parsed === null) {
        rowOk = false;
        errors.push(`Row ${line}: "${column}" must be numeric (found ${str(column) ? `"${str(column)}"` : "a blank cell"}).`);
      }
    });
    (["Quarter", "Comparable_Actual_Quarter"] as ForecastColumn[]).forEach((column) => {
      if (!str(column)) { rowOk = false; errors.push(`Row ${line}: "${column}" is blank.`); }
    });
    if (str("Quarter")) {
      const key = str("Quarter").toLowerCase();
      if (seenQuarters.has(key)) { rowOk = false; errors.push(`Row ${line}: duplicate quarter "${str("Quarter")}".`); }
      seenQuarters.add(key);
    }
    if (!rowOk) return;

    rows.push({
      quarter: str("Quarter"),
      quarterEnd: str("Quarter_End") || "—",
      comparableQuarter: str("Comparable_Actual_Quarter"),
      comparableActualRevenue: values.Comparable_Actual_Revenue_INR_Cr!,
      forecastRevenue: values.Forecast_Revenue_INR_Cr!,
      forecastEbitda: values.Forecast_EBITDA_INR_Cr!,
      forecastNetProfit: values.Forecast_Group_Net_Profit_INR_Cr!,
      revenueGrowthPct: values.Assumed_Revenue_Growth_Pct!,
      ebitdaMarginPct: values.Assumed_EBITDA_Margin_Pct!,
      netProfitMarginPct: values.Assumed_Group_Net_Profit_Margin_Pct!,
      forecastType: str("Forecast_Type") || "—",
    });
  });

  if (!errors.length && !rows.length) errors.push("The file has a header row but no forecast data rows.");
  return { rows, errors };
}

const normalisePeriod = (value: string) => value.toLowerCase().replace(/[^a-z0-9]/g, "");

function getHistoricalActuals(workbookData: WorkbookData | null) {
  if (!workbookData) return null;
  const candidates = workbookData.sheetNames
    .map((name) => ({ name, data: workbookData.sheets[name], map: detectFinancialColumns(workbookData.sheets[name].headers) }))
    .filter((item) => item.map.revenue && item.map.ebitda && item.map.netProfit && item.data.rows.length > 0)
    .sort((a, b) => {
      const score = (name: string) => (/quarterly.?actuals/i.test(name) ? 3 : /annual.?highlights/i.test(name) ? 2 : 1);
      return score(b.name) - score(a.name);
    });
  const chosen = candidates[0];
  if (!chosen) return null;
  const rows = chosen.data.rows
    .map((row, i) => {
      const revenue = toNumber(row[chosen.map.revenue!]);
      if (revenue === null) return null;
      const label = chosen.map.period ? String(row[chosen.map.period] ?? "").trim() : "";
      return { period: label || `Period ${i + 1}`, revenue };
    })
    .filter((row): row is { period: string; revenue: number } => row !== null);
  return rows.length ? { sheetName: chosen.name, rows } : null;
}

type ChartSeries = { name: string; color: string; values: (number | null)[]; dashed?: boolean };

function GroupedBarChart({
  title, subtitle, categories, series, unit = "₹ Cr", ariaLabel,
}: {
  title: string; subtitle?: string; categories: string[]; series: ChartSeries[]; unit?: string; ariaLabel: string;
}) {
  const [hover, setHover] = useState<{ c: number; s: number } | null>(null);
  const W = 720, H = 290, padL = 60, padR = 12, padT = 18, padB = 46;
  const all = series.flatMap((s) => s.values).filter((v): v is number => v !== null);
  const top = Math.max(0, ...all) > 0 ? Math.max(...all) * 1.12 : 1;
  const bottom = Math.min(0, ...all) < 0 ? Math.min(...all) * 1.12 : 0;
  const y = (v: number) => padT + ((top - v) / (top - bottom || 1)) * (H - padT - padB);
  const groupW = (W - padL - padR) / Math.max(categories.length, 1);
  const barW = Math.min(52, (groupW * 0.72) / series.length);
  const fmt = (v: number) => v.toLocaleString("en-IN", { maximumFractionDigits: 2 });
  const hovered = hover ? series[hover.s].values[hover.c] : null;

  return (
    <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div>
          <h4 className="font-semibold">{title}</h4>
          {subtitle && <p className="mt-1 text-xs text-slate-500">{subtitle}</p>}
        </div>
        <div className="flex flex-wrap gap-3 text-[11px] text-slate-300">
          {series.map((s) => (
            <span key={s.name} className="flex items-center gap-1.5">
              <span className="inline-block h-2.5 w-2.5 rounded-sm" style={{ background: s.color, opacity: s.dashed ? 0.6 : 1, outline: s.dashed ? `1px dashed ${s.color}` : undefined }} />
              {s.name}
            </span>
          ))}
        </div>
      </div>
      <p className="mt-3 h-5 text-xs text-emerald-300" aria-live="polite">
        {hover && hovered !== null && hovered !== undefined ? `${categories[hover.c]} · ${series[hover.s].name}: ₹${fmt(hovered)} Cr` : <span className="text-slate-500">Hover over a bar to see its exact value ({unit})</span>}
      </p>
      <svg viewBox={`0 0 ${W} ${H}`} className="mt-2 h-auto w-full" role="img" aria-label={ariaLabel}>
        {[0, 0.25, 0.5, 0.75, 1].map((f) => {
          const value = bottom + (top - bottom) * f;
          return (
            <g key={f}>
              <line x1={padL} x2={W - padR} y1={y(value)} y2={y(value)} stroke="#243746" strokeDasharray="5 6" />
              <text x={padL - 8} y={y(value) + 3} textAnchor="end" fontSize="10" fill="#64748b">{value.toLocaleString("en-IN", { maximumFractionDigits: 0 })}</text>
            </g>
          );
        })}
        <text x={12} y={padT - 6} fontSize="10" fill="#64748b">{unit}</text>
        {categories.map((category, c) => {
          const groupX = padL + c * groupW + (groupW - barW * series.length) / 2;
          return (
            <g key={`${category}-${c}`}>
              {series.map((s, si) => {
                const v = s.values[c];
                if (v === null || v === undefined) return null;
                const x = groupX + si * barW;
                const barTop = Math.min(y(v), y(0));
                const h = Math.abs(y(v) - y(0));
                const active = hover?.c === c && hover?.s === si;
                return (
                  <g key={s.name} onMouseEnter={() => setHover({ c, s: si })} onMouseLeave={() => setHover(null)} onFocus={() => setHover({ c, s: si })} onBlur={() => setHover(null)} tabIndex={0}>
                    <rect x={x} y={barTop} width={Math.max(barW - 3, 2)} height={Math.max(h, 1)} rx="3" fill={s.color} fillOpacity={s.dashed ? 0.55 : active ? 1 : 0.85} stroke={s.color} strokeWidth={s.dashed ? 1.5 : 0} strokeDasharray={s.dashed ? "4 3" : undefined}>
                      <title>{`${category} · ${s.name}: ₹${fmt(v)} Cr`}</title>
                    </rect>
                    <text x={x + (barW - 3) / 2} y={barTop - 5} textAnchor="middle" fontSize="10" fill="#cbd5e1">{v.toLocaleString("en-IN", { maximumFractionDigits: 0 })}</text>
                  </g>
                );
              })}
              <text x={padL + c * groupW + groupW / 2} y={H - 18} textAnchor="middle" fontSize="10" fill="#94a3b8">{category}</text>
            </g>
          );
        })}
        <line x1={padL} x2={W - padR} y1={y(0)} y2={y(0)} stroke="#475569" />
      </svg>
    </div>
  );
}

function ForecastingWorkspace({
  workbookData, forecastData, onForecastLoaded, onNavigate,
}: {
  workbookData: WorkbookData | null;
  forecastData: ForecastData | null;
  onForecastLoaded: (data: ForecastData) => void;
  onNavigate: (page: string) => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [errors, setErrors] = useState<string[]>([]);

  async function handleFile(file?: File) {
    if (!file) return;
    setErrors([]);
    if (!file.name.toLowerCase().endsWith(".csv")) { setErrors(["Please select a .csv file."]); return; }
    if (!file.size) { setErrors(["The selected file is empty."]); return; }
    if (file.size > 2 * 1024 * 1024) { setErrors(["Forecast CSV files are limited to 2 MB."]); return; }
    setLoading(true);
    try {
      const { rows, errors: problems } = parseForecastCsv(await file.text());
      if (problems.length) {
        const shown = problems.slice(0, 8);
        if (problems.length > 8) shown.push(`…and ${problems.length - 8} more problem(s).`);
        if (forecastData) shown.push(`The previously loaded forecast (${forecastData.fileName}) has been kept.`);
        setErrors(shown);
        return;
      }
      onForecastLoaded({ fileName: file.name, fileSize: file.size, rows });
    } catch (err) {
      setErrors([`Unable to read the file: ${err instanceof Error ? err.message : "unknown error"}`]);
    } finally {
      setLoading(false);
      if (inputRef.current) inputRef.current.value = ""; // allows re-selecting the same file name
    }
  }

  const rows = forecastData?.rows ?? [];
  const history = getHistoricalActuals(workbookData);
  const forecastQuarterKeys = new Set(rows.map((r) => normalisePeriod(r.quarter)));
  // Guard: never treat a period that is also a forecast quarter as a historical actual.
  const historyRows = history ? history.rows.filter((r) => !forecastQuarterKeys.has(normalisePeriod(r.period))) : [];
  const recentHistory = historyRows.slice(-4);

  const totalRevenue = rows.reduce((s, r) => s + r.forecastRevenue, 0);
  const totalEbitda = rows.reduce((s, r) => s + r.forecastEbitda, 0);
  const totalProfit = rows.reduce((s, r) => s + r.forecastNetProfit, 0);
  const avgEbitdaMargin = rows.length ? rows.reduce((s, r) => s + r.ebitdaMarginPct, 0) / rows.length : 0;
  const avgProfitMargin = rows.length ? rows.reduce((s, r) => s + r.netProfitMarginPct, 0) / rows.length : 0;
  const weightedEbitda = totalRevenue ? (totalEbitda / totalRevenue) * 100 : 0;
  const weightedProfit = totalRevenue ? (totalProfit / totalRevenue) * 100 : 0;
  const pct = (v: number) => `${v.toFixed(2)}%`;

  const quarters = rows.map((r) => r.quarter);
  const FORECAST_COLOR = "#fbbf24";
  const kpis = [
    { label: "TOTAL FORECAST REVENUE", value: formatCr(totalRevenue), note: `${rows.length} forecast quarters` },
    { label: "TOTAL FORECAST EBITDA", value: formatCr(totalEbitda), note: `Aggregate margin ${pct(weightedEbitda)}` },
    { label: "TOTAL FORECAST GROUP NET PROFIT", value: formatCr(totalProfit), note: `Aggregate margin ${pct(weightedProfit)}` },
    { label: "AVG FORECAST EBITDA MARGIN", value: pct(avgEbitdaMargin), note: "Simple average of quarterly assumptions" },
    { label: "AVG FORECAST NET PROFIT MARGIN", value: pct(avgProfitMargin), note: "Simple average of quarterly assumptions" },
  ];

  const comparison = rows.map((r) => {
    const workbookMatch = historyRows.find((h) => normalisePeriod(h.period) === normalisePeriod(r.comparableQuarter)) ?? null;
    const diffVsWorkbook = workbookMatch && workbookMatch.revenue !== 0 ? Math.abs(workbookMatch.revenue - r.comparableActualRevenue) / Math.abs(workbookMatch.revenue) : null;
    return {
      row: r,
      workbookRevenue: workbookMatch ? workbookMatch.revenue : null,
      workbookMismatch: diffVsWorkbook !== null && diffVsWorkbook > 0.005,
      change: r.forecastRevenue - r.comparableActualRevenue,
      impliedGrowth: r.comparableActualRevenue ? (r.forecastRevenue / r.comparableActualRevenue - 1) * 100 : null,
    };
  });

  // Methodology cross-check: do the CSV values follow the stated formulas (0.5% tolerance for rounding)?
  const offFormula = rows.filter((r) => {
    const close = (actual: number, expected: number) => Math.abs(actual - expected) <= Math.max(Math.abs(expected) * 0.005, 0.01);
    const expectedRevenue = r.comparableActualRevenue * (1 + r.revenueGrowthPct / 100);
    return !close(r.forecastRevenue, expectedRevenue) || !close(r.forecastEbitda, r.forecastRevenue * r.ebitdaMarginPct / 100) || !close(r.forecastNetProfit, r.forecastRevenue * r.netProfitMarginPct / 100);
  }).map((r) => r.quarter);

  const mismatches = comparison.filter((c) => c.workbookMismatch).map((c) => c.row.comparableQuarter);

  return (
    <div className="space-y-6">
      <div>
        <p className="text-xs font-semibold uppercase tracking-[2px] text-emerald-400">ANALYST FORECAST</p>
        <h3 className="mt-2 text-xl font-semibold">Forecasting workspace</h3>
        <p className="mt-1 max-w-3xl text-sm text-slate-400">
          Upload the base-case forecast CSV exported from the FP&amp;A project. All figures below are calculated from that file. These are analyst estimates, not official Tata Consumer Products guidance.
        </p>
      </div>

      <input ref={inputRef} type="file" accept=".csv,text/csv" className="hidden" onChange={(event) => handleFile(event.target.files?.[0])} />

      {!forecastData ? (
        <div
          onDragOver={(event) => { event.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}
          onDrop={(event) => { event.preventDefault(); setDragging(false); handleFile(event.dataTransfer.files?.[0]); }}
          className={`flex min-h-56 flex-col items-center justify-center rounded-2xl border border-dashed p-8 text-center transition ${dragging ? "border-emerald-300 bg-emerald-400/10" : "border-emerald-400/30 bg-emerald-400/[0.03]"}`}
        >
          <span className="mb-4 flex h-14 w-14 items-center justify-center rounded-2xl border border-emerald-400/20 bg-emerald-400/10 text-2xl text-emerald-300">↗</span>
          <p className="text-lg font-semibold">{loading ? "Validating forecast file…" : "Drag and drop base_case_forecast.csv here"}</p>
          <p className="mt-2 text-sm text-slate-400">or browse your computer</p>
          <button type="button" onClick={() => inputRef.current?.click()} disabled={loading} className="mt-4 rounded-lg bg-emerald-400 px-5 py-2.5 text-sm font-semibold text-[#061019] hover:bg-emerald-300 disabled:opacity-50">{loading ? "Please wait…" : "Choose forecast CSV"}</button>
          <p className="mt-4 text-xs text-slate-500">Supported: .csv · Maximum: 2 MB · {FORECAST_COLUMNS.length} required columns</p>
        </div>
      ) : (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-emerald-400/20 bg-emerald-400/5 p-4">
          <div>
            <p className="text-sm font-semibold text-emerald-300">Forecast file loaded and validated</p>
            <p className="mt-1 text-sm text-slate-300">{forecastData.fileName} · {formatBytes(forecastData.fileSize)} · {forecastData.rows.length} forecast period(s)</p>
          </div>
          <button type="button" onClick={() => inputRef.current?.click()} disabled={loading} className="rounded-lg border border-emerald-400/30 px-4 py-2 text-sm text-emerald-300 hover:bg-emerald-400/10 disabled:opacity-50">{loading ? "Validating…" : "Replace forecast file"}</button>
        </div>
      )}

      {errors.length > 0 && (
        <div role="alert" className="rounded-xl border border-red-400/20 bg-red-400/10 p-4 text-sm text-red-200">
          <p className="font-semibold">This forecast file was rejected.</p>
          <ul className="mt-2 list-disc space-y-1 pl-5 text-xs leading-5">{errors.map((message, i) => <li key={i}>{message}</li>)}</ul>
        </div>
      )}

      {!forecastData ? (
        <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-6">
          <h4 className="font-semibold">Required CSV columns</h4>
          <p className="mt-2 break-words text-xs leading-6 text-slate-400">{FORECAST_COLUMNS.join(" · ")}</p>
          <p className="mt-3 text-xs text-slate-500">KPIs, charts, the actual-versus-forecast comparison and the assumptions table appear once a valid file is uploaded.</p>
        </div>
      ) : (
        <>
          {offFormula.length > 0 && (
            <div role="status" className="rounded-xl border border-amber-400/20 bg-amber-400/5 p-4 text-xs leading-5 text-amber-200">
              Methodology check: the values for {offFormula.join(", ")} differ from the stated formulas by more than 0.5%. The CSV values are displayed unchanged.
            </div>
          )}

          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 xl:grid-cols-5">
            {kpis.map((kpi) => (
              <div key={kpi.label} className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5 shadow-lg shadow-black/10">
                <p className="text-[10px] font-semibold leading-4 tracking-[1.5px] text-slate-400">{kpi.label}</p>
                <p className="mt-4 break-words text-xl font-bold tracking-tight">{kpi.value}</p>
                <p className="mt-2 text-xs text-amber-300">Forecast <span className="text-slate-500">· {kpi.note}</span></p>
              </div>
            ))}
          </div>

          <div className="grid grid-cols-1 gap-5 xl:grid-cols-2">
            <GroupedBarChart title="Quarterly forecast revenue" subtitle="Forecast estimate · ₹ crore" categories={quarters} series={[{ name: "Forecast revenue", color: FORECAST_COLOR, dashed: true, values: rows.map((r) => r.forecastRevenue) }]} ariaLabel="Bar chart of quarterly forecast revenue in rupees crore" />
            <GroupedBarChart title="Quarterly forecast EBITDA" subtitle="Forecast estimate · ₹ crore" categories={quarters} series={[{ name: "Forecast EBITDA", color: FORECAST_COLOR, dashed: true, values: rows.map((r) => r.forecastEbitda) }]} ariaLabel="Bar chart of quarterly forecast EBITDA in rupees crore" />
            <div className="xl:col-span-2">
              <GroupedBarChart title="Quarterly forecast group net profit" subtitle="Forecast estimate · ₹ crore" categories={quarters} series={[{ name: "Forecast group net profit", color: FORECAST_COLOR, dashed: true, values: rows.map((r) => r.forecastNetProfit) }]} ariaLabel="Bar chart of quarterly forecast group net profit in rupees crore" />
            </div>
          </div>

          <div className="space-y-5">
            <div>
              <h4 className="font-semibold">Actual versus forecast revenue</h4>
              <p className="mt-1 text-xs text-slate-500">Solid bars are actuals. Dashed amber bars are forecast estimates and are never actual results.</p>
            </div>
            <GroupedBarChart
              title="Comparable prior-year actual vs forecast revenue"
              subtitle="Each forecast quarter against the actual revenue of the same quarter a year earlier (from the CSV)"
              categories={quarters}
              series={[
                { name: "Comparable prior-year actual", color: "#38bdf8", values: rows.map((r) => r.comparableActualRevenue) },
                { name: "Forecast estimate", color: FORECAST_COLOR, dashed: true, values: rows.map((r) => r.forecastRevenue) },
              ]}
              ariaLabel="Grouped bar chart comparing comparable prior-year actual revenue with forecast revenue"
            />
            {recentHistory.length > 0 ? (
              <GroupedBarChart
                title="Historical actuals leading into the forecast"
                subtitle={`Latest ${recentHistory.length} actual period(s) from the uploaded workbook (${history!.sheetName}), then forecast quarters`}
                categories={[...recentHistory.map((h) => h.period), ...quarters]}
                series={[
                  { name: "Historical actual (workbook)", color: "#34d399", values: [...recentHistory.map((h) => h.revenue), ...rows.map(() => null)] },
                  { name: "Forecast estimate", color: FORECAST_COLOR, dashed: true, values: [...recentHistory.map(() => null), ...rows.map((r) => r.forecastRevenue)] },
                ]}
                ariaLabel="Bar chart of historical actual revenue followed by forecast revenue"
              />
            ) : (
              <div className="rounded-2xl border border-dashed border-white/10 bg-[#0c1b28] p-5 text-sm text-slate-400">
                {workbookData ? "No historical revenue could be read from the uploaded workbook, so historical actuals are not shown." : "Upload your financial workbook to add historical actuals alongside the forecast."}
                {!workbookData && <button onClick={() => onNavigate("Upload Data")} className="ml-3 rounded-lg bg-emerald-400 px-3 py-1.5 text-xs font-semibold text-[#061019]">Upload workbook</button>}
              </div>
            )}

            {mismatches.length > 0 && (
              <div role="status" className="rounded-xl border border-amber-400/20 bg-amber-400/5 p-4 text-xs leading-5 text-amber-200">
                The comparable actual revenue in the CSV differs by more than 0.5% from the uploaded workbook for: {mismatches.join(", ")}.
              </div>
            )}

            <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
              <h4 className="font-semibold">Revenue comparison table</h4>
              <div className="mt-4 overflow-x-auto rounded-xl border border-white/10">
                <table className="min-w-full text-left text-xs">
                  <thead className="bg-white/5 text-slate-300"><tr>
                    {["Forecast quarter", "Comparable prior-year quarter", "Comparable actual (₹ Cr)", "Workbook actual (₹ Cr)", "Forecast estimate (₹ Cr)", "Change (₹ Cr)", "Implied growth"].map((h) => <th key={h} className="whitespace-nowrap px-4 py-3 font-semibold">{h}</th>)}
                  </tr></thead>
                  <tbody>{comparison.map(({ row, workbookRevenue, change, impliedGrowth, workbookMismatch }) => (
                    <tr key={row.quarter} className="border-t border-white/[0.06] text-slate-300">
                      <td className="whitespace-nowrap px-4 py-3">{row.quarter} <span className="ml-1 rounded bg-amber-400/10 px-1.5 py-0.5 text-[10px] text-amber-300">Forecast</span></td>
                      <td className="whitespace-nowrap px-4 py-3">{row.comparableQuarter} <span className="ml-1 rounded bg-sky-400/10 px-1.5 py-0.5 text-[10px] text-sky-300">Prior-year actual</span></td>
                      <td className="whitespace-nowrap px-4 py-3">{row.comparableActualRevenue.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td>
                      <td className={`whitespace-nowrap px-4 py-3 ${workbookMismatch ? "text-amber-300" : ""}`}>{workbookRevenue === null ? <span className="text-slate-500">Not found in workbook</span> : workbookRevenue.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td>
                      <td className="whitespace-nowrap px-4 py-3 text-amber-200">{row.forecastRevenue.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td>
                      <td className="whitespace-nowrap px-4 py-3">{change >= 0 ? "+" : ""}{change.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td>
                      <td className="whitespace-nowrap px-4 py-3">{impliedGrowth === null ? "—" : `${impliedGrowth >= 0 ? "+" : ""}${impliedGrowth.toFixed(2)}%`}</td>
                    </tr>
                  ))}</tbody>
                </table>
              </div>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-5 xl:grid-cols-3">
            <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5 xl:col-span-2">
              <h4 className="font-semibold">Forecast assumptions</h4>
              <p className="mt-1 text-xs text-slate-500">Read directly from the uploaded CSV</p>
              <div className="mt-4 overflow-x-auto rounded-xl border border-white/10">
                <table className="min-w-full text-left text-xs">
                  <thead className="bg-white/5 text-slate-300"><tr>
                    {["Quarter", "Quarter end", "Revenue growth", "EBITDA margin", "Group net profit margin", "Forecast type"].map((h) => <th key={h} className="whitespace-nowrap px-4 py-3 font-semibold">{h}</th>)}
                  </tr></thead>
                  <tbody>{rows.map((r) => (
                    <tr key={r.quarter} className="border-t border-white/[0.06] text-slate-300">
                      <td className="whitespace-nowrap px-4 py-3">{r.quarter}</td>
                      <td className="whitespace-nowrap px-4 py-3">{r.quarterEnd}</td>
                      <td className="whitespace-nowrap px-4 py-3">{pct(r.revenueGrowthPct)}</td>
                      <td className="whitespace-nowrap px-4 py-3">{pct(r.ebitdaMarginPct)}</td>
                      <td className="whitespace-nowrap px-4 py-3">{pct(r.netProfitMarginPct)}</td>
                      <td className="whitespace-nowrap px-4 py-3"><span className="rounded bg-amber-400/10 px-1.5 py-0.5 text-amber-300">{r.forecastType}</span></td>
                    </tr>
                  ))}</tbody>
                </table>
              </div>
            </div>
            <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
              <h4 className="font-semibold">Methodology</h4>
              <div className="mt-4 space-y-3 text-xs leading-5 text-slate-300">
                <p className="rounded-xl border border-emerald-400/10 bg-emerald-400/5 p-3"><span className="font-semibold text-emerald-300">Revenue forecast</span> = comparable prior-year revenue × (1 + assumed revenue growth)</p>
                <p className="rounded-xl border border-emerald-400/10 bg-emerald-400/5 p-3"><span className="font-semibold text-emerald-300">EBITDA forecast</span> = forecast revenue × assumed EBITDA margin</p>
                <p className="rounded-xl border border-emerald-400/10 bg-emerald-400/5 p-3"><span className="font-semibold text-emerald-300">Group net profit forecast</span> = forecast revenue × assumed group net profit margin</p>
                <p className="text-slate-500">Assumptions are analyst estimates, not official Tata Consumer Products guidance.</p>
              </div>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

/* ───────────────────────── Stage 4.2 · Scenario Planning module ───────────────────────── */

const SCENARIOS = ["Optimistic", "Base", "Pessimistic"] as const;
type ScenarioName = (typeof SCENARIOS)[number];

const SCENARIO_COLORS: Record<ScenarioName, string> = {
  Optimistic: "#34d399",
  Base: "#38bdf8",
  Pessimistic: "#fb7185",
};

type ScenarioMetricKey = "revenue" | "ebitda" | "netProfit";
const SCENARIO_METRICS: { key: ScenarioMetricKey; label: string }[] = [
  { key: "revenue", label: "Revenue" },
  { key: "ebitda", label: "EBITDA" },
  { key: "netProfit", label: "Group net profit" },
];

type ScenarioRow = {
  quarter: string;
  scenario: ScenarioName;
  revenue: number;
  ebitda: number;
  netProfit: number;
  revenueGrowthPct: number | null;
  ebitdaMarginPct: number | null;
  netProfitMarginPct: number | null;
};

type ScenarioColumnMapping = {
  quarter: string | null;
  scenario: string | null;
  revenue: string | null;
  ebitda: string | null;
  netProfit: string | null;
  revenueGrowth: string | null;
  ebitdaMargin: string | null;
  netProfitMargin: string | null;
};

type ScenarioData = {
  fileName: string;
  fileSize: number;
  quarters: string[];
  rows: ScenarioRow[];
  mapping: ScenarioColumnMapping;
  notes: string[];
};

const normaliseHeader = (value: unknown) => String(value ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");

function detectScenarioColumns(headers: string[]): ScenarioColumnMapping {
  const pick = (test: (norm: string) => boolean) => {
    const found = headers.findIndex((h) => h.trim() !== "" && test(normaliseHeader(h)));
    return found >= 0 ? headers[found] : null;
  };
  const isRate = (n: string) => n.includes("growth") || n.includes("margin") || n.includes("yoy");
  return {
    quarter: pick((n) => n === "quarter" || n === "forecastquarter" || n === "quarterlabel" || n === "period"),
    scenario: pick((n) => n === "scenario" || n === "scenarioname"),
    revenue: pick((n) => n.includes("revenue") && !isRate(n) && !n.includes("comparable")),
    ebitda: pick((n) => n.includes("ebitda") && !isRate(n)),
    netProfit: pick((n) => n.includes("profit") && !n.includes("ebitda") && !isRate(n)),
    revenueGrowth: pick((n) => n.includes("growth")),
    ebitdaMargin: pick((n) => n.includes("ebitda") && n.includes("margin")),
    netProfitMargin: pick((n) => n.includes("profit") && n.includes("margin") && !n.includes("ebitda")),
  };
}

function canonicalScenario(value: string): ScenarioName | null {
  const n = value.toLowerCase().replace(/[^a-z]/g, "");
  if (n === "optimistic") return "Optimistic";
  if (n === "base" || n === "basecase") return "Base";
  if (n === "pessimistic") return "Pessimistic";
  return null;
}

// "Q3 FY2026-27" → sortable number (fiscal year start × 4 + quarter). Returns null when unparseable.
function quarterSortKey(label: string): number | null {
  const m = label.match(/Q\s*([1-4]).*?(\d{4})/i);
  return m ? Number(m[2]) * 4 + Number(m[1]) : null;
}

function parseScenarioCsv(text: string): { data: Omit<ScenarioData, "fileName" | "fileSize"> | null; errors: string[] } {
  let matrix: unknown[][];
  try {
    const workbook = XLSX.read(text.replace(/^\uFEFF/, ""), { type: "string", raw: true });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    if (!sheet) return { data: null, errors: ["The file does not contain any readable data."] };
    matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true, blankrows: false }) as unknown[][];
  } catch (err) {
    return { data: null, errors: [`The file could not be parsed as CSV: ${err instanceof Error ? err.message : "unknown error"}`] };
  }
  if (!matrix.length) return { data: null, errors: ["The file is empty."] };

  const headers = matrix[0].map((cell) => String(cell ?? "").trim());
  const mapping = detectScenarioColumns(headers);
  const requiredLabels: [keyof ScenarioColumnMapping, string][] = [
    ["quarter", "Quarter"], ["scenario", "Scenario"], ["revenue", "Revenue"], ["ebitda", "EBITDA"], ["netProfit", "Group Net Profit"],
  ];
  const missing = requiredLabels.filter(([key]) => !mapping[key]).map(([, label]) => label);
  if (missing.length) {
    return { data: null, errors: [`Missing required column(s): ${missing.join(", ")}. Columns found in the file: ${headers.filter(Boolean).join(", ") || "none"}.`] };
  }

  const col = (name: string | null) => (name ? headers.indexOf(name) : -1);
  const idx = {
    quarter: col(mapping.quarter), scenario: col(mapping.scenario), revenue: col(mapping.revenue), ebitda: col(mapping.ebitda),
    netProfit: col(mapping.netProfit), revenueGrowth: col(mapping.revenueGrowth), ebitdaMargin: col(mapping.ebitdaMargin),
    netProfitMargin: col(mapping.netProfitMargin),
  };

  const errors: string[] = [];
  const rows: ScenarioRow[] = [];
  const labelByKey = new Map<string, string>();
  const seen = new Set<string>();

  matrix.slice(1).forEach((cells, i) => {
    const line = i + 2;
    if (!cells.some((c) => c !== null && String(c).trim() !== "")) return;
    const str = (position: number) => String(cells[position] ?? "").trim();
    let ok = true;

    const quarter = str(idx.quarter);
    if (!quarter) { ok = false; errors.push(`Row ${line}: the quarter is blank.`); }
    const scenarioRaw = str(idx.scenario);
    const scenario = canonicalScenario(scenarioRaw);
    if (!scenario) {
      ok = false;
      errors.push(`Row ${line}: ${scenarioRaw ? `unknown scenario "${scenarioRaw}"` : "the scenario is blank"}. Valid scenarios are Optimistic, Base and Pessimistic.`);
    }

    const money = (position: number, label: string) => {
      const value = toNumber(cells[position]);
      if (value === null) {
        ok = false;
        errors.push(`Row ${line}: ${label} must be a finite number (found ${str(position) ? `"${str(position)}"` : "a blank cell"}).`);
        return 0;
      }
      if (value < 0) { ok = false; errors.push(`Row ${line}: ${label} is negative (${value}); negative financial values are not accepted.`); }
      return value;
    };
    const revenue = money(idx.revenue, "Revenue");
    const ebitda = money(idx.ebitda, "EBITDA");
    const netProfit = money(idx.netProfit, "Group net profit");
    if (ok && revenue === 0) { ok = false; errors.push(`Row ${line}: revenue must be greater than zero.`); }

    const optional = (position: number, label: string): number | null => {
      if (position < 0 || str(position) === "") return null;
      const value = toNumber(cells[position]);
      if (value === null) { ok = false; errors.push(`Row ${line}: ${label} must be a finite number (found "${str(position)}").`); }
      return value;
    };
    const revenueGrowthPct = optional(idx.revenueGrowth, "the revenue growth assumption");
    const ebitdaMarginPct = optional(idx.ebitdaMargin, "the EBITDA margin assumption");
    const netProfitMarginPct = optional(idx.netProfitMargin, "the net profit margin assumption");

    if (quarter && scenario) {
      const key = `${scenario}|${normalisePeriod(quarter)}`;
      if (seen.has(key)) { ok = false; errors.push(`Row ${line}: duplicate record for ${scenario} / ${quarter}.`); }
      seen.add(key);
      if (!labelByKey.has(normalisePeriod(quarter))) labelByKey.set(normalisePeriod(quarter), quarter);
    }
    if (!ok || !scenario) return;
    rows.push({ quarter: labelByKey.get(normalisePeriod(quarter)) ?? quarter, scenario, revenue, ebitda, netProfit, revenueGrowthPct, ebitdaMarginPct, netProfitMarginPct });
  });

  if (errors.length) return { data: null, errors };
  if (!rows.length) return { data: null, errors: ["The file has a header row but no scenario data rows."] };

  // Structural checks: three scenarios, four quarters each, same quarters in every scenario.
  const present = SCENARIOS.filter((s) => rows.some((r) => r.scenario === s));
  const absent = SCENARIOS.filter((s) => !present.includes(s));
  if (absent.length) errors.push(`Missing scenario(s): ${absent.join(", ")}. All three scenarios (Optimistic, Base, Pessimistic) are required.`);

  const quarterKeys = Array.from(new Set(rows.map((r) => normalisePeriod(r.quarter))));
  if (quarterKeys.length !== 4) errors.push(`Expected 4 forecast quarters in total, found ${quarterKeys.length}.`);
  present.forEach((s) => {
    const own = new Set(rows.filter((r) => r.scenario === s).map((r) => normalisePeriod(r.quarter)));
    if (own.size !== 4) {
      const lacking = quarterKeys.filter((k) => !own.has(k)).map((k) => labelByKey.get(k) ?? k);
      errors.push(`Scenario "${s}" has ${own.size} quarter(s); 4 are required${lacking.length ? ` (missing: ${lacking.join(", ")})` : ""}.`);
    }
  });
  if (errors.length) return { data: null, errors };

  let quarters = quarterKeys.map((k) => labelByKey.get(k) ?? k);
  const keys = quarters.map(quarterSortKey);
  if (keys.every((k): k is number => k !== null)) {
    quarters = quarters.map((q, i) => ({ q, k: keys[i] as number })).sort((a, b) => a.k - b.k).map((x) => x.q);
  }
  rows.sort((a, b) => SCENARIOS.indexOf(a.scenario) - SCENARIOS.indexOf(b.scenario) || quarters.indexOf(a.quarter) - quarters.indexOf(b.quarter));

  // Assumption columns stored as fractions (0.1475) rather than percentage points (14.75) are scaled to percent.
  const notes: string[] = [];
  const rescale = (get: (r: ScenarioRow) => number | null, set: (r: ScenarioRow, v: number | null) => void, label: string) => {
    const values = rows.map(get).filter((v): v is number => v !== null);
    if (values.length && values.every((v) => Math.abs(v) <= 1) && values.some((v) => v !== 0)) {
      rows.forEach((r) => { const v = get(r); set(r, v === null ? null : v * 100); });
      notes.push(`${label} values looked like fractions (all between -1 and 1) and were displayed as percentages.`);
    }
  };
  rescale((r) => r.revenueGrowthPct, (r, v) => { r.revenueGrowthPct = v; }, "Revenue growth");
  rescale((r) => r.ebitdaMarginPct, (r, v) => { r.ebitdaMarginPct = v; }, "EBITDA margin");
  rescale((r) => r.netProfitMarginPct, (r, v) => { r.netProfitMarginPct = v; }, "Net profit margin");

  const inconsistent = rows.filter((r) =>
    (r.ebitdaMarginPct !== null && Math.abs((r.ebitda / r.revenue) * 100 - r.ebitdaMarginPct) > 0.1) ||
    (r.netProfitMarginPct !== null && Math.abs((r.netProfit / r.revenue) * 100 - r.netProfitMarginPct) > 0.1));
  if (inconsistent.length) notes.push(`${inconsistent.length} row(s) have a margin assumption that differs from EBITDA ÷ revenue or net profit ÷ revenue by more than 0.1 percentage points. The file's values are shown unchanged.`);

  return { data: { quarters, rows, mapping, notes }, errors: [] };
}

type ScenarioTotals = { revenue: number; ebitda: number; netProfit: number; ebitdaMargin: number; netProfitMargin: number };
type ScenarioSensitivity = {
  optimistic: number; base: number; pessimistic: number;
  range: number; rangePctOfBase: number | null;
  upside: number; downside: number; upsidePct: number | null; downsidePct: number | null;
};
type QuarterSpread = { quarter: string; optimistic: number; base: number; pessimistic: number; spread: number; spreadPctOfBase: number | null };
type ScenarioAnalytics = {
  totals: Record<ScenarioName, ScenarioTotals>;
  sensitivity: Record<ScenarioMetricKey, ScenarioSensitivity>;
  quarterly: Record<ScenarioMetricKey, QuarterSpread[]>;
  insights: string[];
};

function computeScenarioAnalytics(data: Pick<ScenarioData, "rows" | "quarters">): ScenarioAnalytics {
  const pctOf = (value: number, base: number) => (base === 0 ? null : (value / base) * 100);
  const sumFor = (scenario: ScenarioName, key: ScenarioMetricKey) => data.rows.filter((r) => r.scenario === scenario).reduce((s, r) => s + r[key], 0);

  const totals = {} as Record<ScenarioName, ScenarioTotals>;
  SCENARIOS.forEach((s) => {
    const revenue = sumFor(s, "revenue"), ebitda = sumFor(s, "ebitda"), netProfit = sumFor(s, "netProfit");
    totals[s] = { revenue, ebitda, netProfit, ebitdaMargin: (ebitda / revenue) * 100, netProfitMargin: (netProfit / revenue) * 100 };
  });

  const sensitivity = {} as Record<ScenarioMetricKey, ScenarioSensitivity>;
  const quarterly = {} as Record<ScenarioMetricKey, QuarterSpread[]>;
  SCENARIO_METRICS.forEach(({ key }) => {
    const o = totals.Optimistic[key], b = totals.Base[key], p = totals.Pessimistic[key];
    sensitivity[key] = { optimistic: o, base: b, pessimistic: p, range: o - p, rangePctOfBase: pctOf(o - p, b), upside: o - b, downside: p - b, upsidePct: pctOf(o - b, b), downsidePct: pctOf(p - b, b) };
    quarterly[key] = data.quarters.map((quarter) => {
      const value = (s: ScenarioName) => data.rows.find((r) => r.scenario === s && r.quarter === quarter)![key];
      const opt = value("Optimistic"), base = value("Base"), pess = value("Pessimistic");
      return { quarter, optimistic: opt, base, pessimistic: pess, spread: opt - pess, spreadPctOfBase: pctOf(opt - pess, base) };
    });
  });

  const cr = (v: number) => `₹${v.toLocaleString("en-IN", { maximumFractionDigits: 2 })} Cr`;
  const signedCr = (v: number) => `${v >= 0 ? "+" : "−"}${cr(Math.abs(v))}`;
  const signedPct = (v: number | null) => (v === null ? "n/a" : `${v >= 0 ? "+" : "−"}${Math.abs(v).toFixed(2)}%`);
  const best = (pick: (t: ScenarioTotals) => number, dir: 1 | -1) => SCENARIOS.reduce((a, s) => (pick(totals[s]) * dir > pick(totals[a]) * dir ? s : a), SCENARIOS[0]);
  const label = (key: ScenarioMetricKey) => (key === "ebitda" ? "EBITDA" : key === "revenue" ? "revenue" : "group net profit");

  const insights: string[] = [];
  const topRev = best((t) => t.revenue, 1), lowRev = best((t) => t.revenue, -1);
  insights.push(`${topRev} produces the highest four-quarter forecast revenue (${cr(totals[topRev].revenue)}) and ${lowRev} the lowest (${cr(totals[lowRev].revenue)}).`);
  const topProfit = best((t) => t.netProfit, 1), topEbitda = best((t) => t.ebitda, 1);
  const topEbitdaMargin = best((t) => t.ebitdaMargin, 1), topNpMargin = best((t) => t.netProfitMargin, 1);
  insights.push(new Set([topEbitda, topProfit, topEbitdaMargin, topNpMargin]).size === 1
    ? `${topProfit} is the most profitable scenario on every measure: EBITDA ${cr(totals[topProfit].ebitda)}, group net profit ${cr(totals[topProfit].netProfit)}, EBITDA margin ${totals[topProfit].ebitdaMargin.toFixed(2)}% and net profit margin ${totals[topProfit].netProfitMargin.toFixed(2)}%.`
    : `Profitability: ${topEbitda} has the highest EBITDA (${cr(totals[topEbitda].ebitda)}), ${topProfit} the highest group net profit (${cr(totals[topProfit].netProfit)}), ${topEbitdaMargin} the highest EBITDA margin (${totals[topEbitdaMargin].ebitdaMargin.toFixed(2)}%) and ${topNpMargin} the highest net profit margin (${totals[topNpMargin].netProfitMargin.toFixed(2)}%).`);
  insights.push(`Downside versus Base: Pessimistic differs from Base by ${signedCr(sensitivity.revenue.downside)} (${signedPct(sensitivity.revenue.downsidePct)}) in revenue, ${signedCr(sensitivity.ebitda.downside)} (${signedPct(sensitivity.ebitda.downsidePct)}) in EBITDA and ${signedCr(sensitivity.netProfit.downside)} (${signedPct(sensitivity.netProfit.downsidePct)}) in group net profit.`);
  insights.push(`Upside versus Base: Optimistic differs from Base by ${signedCr(sensitivity.revenue.upside)} (${signedPct(sensitivity.revenue.upsidePct)}) in revenue, ${signedCr(sensitivity.ebitda.upside)} (${signedPct(sensitivity.ebitda.upsidePct)}) in EBITDA and ${signedCr(sensitivity.netProfit.upside)} (${signedPct(sensitivity.netProfit.upsidePct)}) in group net profit.`);
  const asymmetric = SCENARIO_METRICS.filter(({ key }) => sensitivity[key].upside !== 0 || sensitivity[key].downside !== 0).map(({ key }) => {
    const s = sensitivity[key];
    return `${label(key)} ${Math.abs(s.downside) > Math.abs(s.upside) ? "downside is larger than upside" : Math.abs(s.downside) < Math.abs(s.upside) ? "upside is larger than downside" : "upside and downside are equal"}`;
  });
  insights.push(`Range asymmetry (absolute ₹ Cr): ${asymmetric.join("; ")}.`);
  const widest = (key: ScenarioMetricKey) => quarterly[key].reduce((a, q) => (q.spread > a.spread ? q : a), quarterly[key][0]);
  const widestRev = widest("revenue"), widestEbitda = widest("ebitda"), widestProfit = widest("netProfit");
  const sameQuarter = widestRev.quarter === widestEbitda.quarter && widestRev.quarter === widestProfit.quarter;
  insights.push(sameQuarter
    ? `${widestRev.quarter} has the largest scenario spread (optimistic minus pessimistic) for revenue (${cr(widestRev.spread)}), EBITDA (${cr(widestEbitda.spread)}) and group net profit (${cr(widestProfit.spread)}).`
    : `Largest scenario spread by quarter: revenue in ${widestRev.quarter} (${cr(widestRev.spread)}), EBITDA in ${widestEbitda.quarter} (${cr(widestEbitda.spread)}), group net profit in ${widestProfit.quarter} (${cr(widestProfit.spread)}).`);
  insights.push("These observations are arithmetic comparisons of the uploaded scenario figures. They do not explain why the scenarios differ.");
  return { totals, sensitivity, quarterly, insights };
}

function ScenarioLineChart({
  title, subtitle, categories, series, ariaLabel,
}: {
  title: string; subtitle?: string; categories: string[]; series: { name: string; color: string; values: number[] }[]; ariaLabel: string;
}) {
  const [hover, setHover] = useState<{ c: number; s: number } | null>(null);
  const W = 720, H = 290, padL = 60, padR = 16, padT = 18, padB = 40;
  const all = series.flatMap((s) => s.values);
  const lo = Math.min(...all), hi = Math.max(...all);
  const span = hi - lo || Math.max(Math.abs(hi) * 0.1, 1);
  const bottom = lo - span * 0.12, top = hi + span * 0.12;
  const y = (v: number) => padT + ((top - v) / (top - bottom)) * (H - padT - padB);
  const step = (W - padL - padR) / Math.max(categories.length, 1);
  const x = (i: number) => padL + (i + 0.5) * step;
  const fmt = (v: number) => v.toLocaleString("en-IN", { maximumFractionDigits: 2 });

  return (
    <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div><h4 className="font-semibold">{title}</h4>{subtitle && <p className="mt-1 text-xs text-slate-500">{subtitle}</p>}</div>
        <div className="flex flex-wrap gap-3 text-[11px] text-slate-300">
          {series.map((s) => <span key={s.name} className="flex items-center gap-1.5"><span className="inline-block h-2.5 w-2.5 rounded-full" style={{ background: s.color }} />{s.name}</span>)}
        </div>
      </div>
      <p className="mt-3 h-5 text-xs text-emerald-300" aria-live="polite">
        {hover ? `${categories[hover.c]} · ${series[hover.s].name}: ₹${fmt(series[hover.s].values[hover.c])} Cr` : <span className="text-slate-500">Hover over a point to see its exact value (₹ Cr)</span>}
      </p>
      <svg viewBox={`0 0 ${W} ${H}`} className="mt-2 h-auto w-full" role="img" aria-label={ariaLabel}>
        {[0, 0.25, 0.5, 0.75, 1].map((f) => {
          const value = bottom + (top - bottom) * f;
          return (
            <g key={f}>
              <line x1={padL} x2={W - padR} y1={y(value)} y2={y(value)} stroke="#243746" strokeDasharray="5 6" />
              <text x={padL - 8} y={y(value) + 3} textAnchor="end" fontSize="10" fill="#64748b">{value.toLocaleString("en-IN", { maximumFractionDigits: 0 })}</text>
            </g>
          );
        })}
        <text x={12} y={padT - 6} fontSize="10" fill="#64748b">₹ Cr</text>
        {categories.map((category, i) => <text key={category} x={x(i)} y={H - 16} textAnchor="middle" fontSize="10" fill="#94a3b8">{category}</text>)}
        {series.map((s, si) => (
          <g key={s.name}>
            <polyline points={s.values.map((v, i) => `${x(i)},${y(v)}`).join(" ")} fill="none" stroke={s.color} strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
            {s.values.map((v, i) => (
              <circle key={i} cx={x(i)} cy={y(v)} r={hover?.c === i && hover?.s === si ? 6 : 4.5} fill={s.color} stroke="#061019" strokeWidth="2" tabIndex={0}
                onMouseEnter={() => setHover({ c: i, s: si })} onMouseLeave={() => setHover(null)} onFocus={() => setHover({ c: i, s: si })} onBlur={() => setHover(null)}>
                <title>{`${categories[i]} · ${s.name}: ₹${fmt(v)} Cr`}</title>
              </circle>
            ))}
          </g>
        ))}
      </svg>
    </div>
  );
}

function RiskRangeChart({ sensitivity }: { sensitivity: Record<ScenarioMetricKey, ScenarioSensitivity> }) {
  const cr = (v: number) => `₹${v.toLocaleString("en-IN", { maximumFractionDigits: 0 })} Cr`;
  return (
    <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
      <h4 className="font-semibold">Scenario risk range</h4>
      <p className="mt-1 text-xs text-slate-500">Four-quarter totals from Pessimistic to Optimistic, with the Base scenario marked. Each metric uses its own scale, so compare positions within a row, not across rows.</p>
      <div className="mt-5 space-y-7">
        {SCENARIO_METRICS.map(({ key, label }) => {
          const s = sensitivity[key];
          const left = Math.min(s.optimistic, s.base, s.pessimistic), right = Math.max(s.optimistic, s.base, s.pessimistic);
          const pad = (right - left) * 0.12 || 1;
          const min = left - pad, max = right + pad;
          const pos = (v: number) => ((v - min) / (max - min)) * 100;
          return (
            <div key={key}>
              <div className="flex flex-wrap justify-between gap-2 text-xs"><span className="font-semibold text-slate-200">{label}</span><span className="text-slate-500">Range {cr(s.range)}{s.rangePctOfBase !== null ? ` · ${s.rangePctOfBase.toFixed(2)}% of Base` : ""}</span></div>
              <div className="relative mt-3 h-3 rounded-full bg-white/5" role="img" aria-label={`${label} risk range from ${cr(s.pessimistic)} to ${cr(s.optimistic)}, base ${cr(s.base)}`}>
                <div className="absolute top-0 h-3 rounded-l-full" style={{ left: `${pos(left)}%`, width: `${pos(s.base) - pos(left)}%`, background: "rgba(251,113,133,0.45)" }} />
                <div className="absolute top-0 h-3 rounded-r-full" style={{ left: `${pos(s.base)}%`, width: `${pos(right) - pos(s.base)}%`, background: "rgba(52,211,153,0.45)" }} />
                {(["Pessimistic", "Base", "Optimistic"] as ScenarioName[]).map((name) => {
                  const v = name === "Base" ? s.base : name === "Optimistic" ? s.optimistic : s.pessimistic;
                  return <span key={name} title={`${name}: ${cr(v)}`} className="absolute top-1/2 h-5 w-5 -translate-x-1/2 -translate-y-1/2 rounded-full border-2 border-[#061019]" style={{ left: `${pos(v)}%`, background: SCENARIO_COLORS[name] }} />;
                })}
              </div>
              <div className="mt-3 grid grid-cols-3 text-[11px]">
                <span style={{ color: SCENARIO_COLORS.Pessimistic }}>Pessimistic<br /><span className="text-slate-300">{cr(s.pessimistic)}</span></span>
                <span className="text-center" style={{ color: SCENARIO_COLORS.Base }}>Base<br /><span className="text-slate-300">{cr(s.base)}</span></span>
                <span className="text-right" style={{ color: SCENARIO_COLORS.Optimistic }}>Optimistic<br /><span className="text-slate-300">{cr(s.optimistic)}</span></span>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function ScenarioPlanningWorkspace({
  scenarioData, forecastData, onScenarioLoaded,
}: {
  scenarioData: ScenarioData | null;
  forecastData: ForecastData | null;
  onScenarioLoaded: (data: ScenarioData) => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [errors, setErrors] = useState<string[]>([]);
  const [diffMetric, setDiffMetric] = useState<ScenarioMetricKey>("revenue");

  async function handleFile(file?: File) {
    if (!file) return;
    setErrors([]);
    if (!file.name.toLowerCase().endsWith(".csv")) { setErrors(["Please select a .csv file."]); return; }
    if (!file.size) { setErrors(["The selected file is empty."]); return; }
    if (file.size > 2 * 1024 * 1024) { setErrors(["Scenario CSV files are limited to 2 MB."]); return; }
    setLoading(true);
    try {
      const { data, errors: problems } = parseScenarioCsv(await file.text());
      if (!data) {
        const shown = problems.slice(0, 8);
        if (problems.length > 8) shown.push(`…and ${problems.length - 8} more problem(s).`);
        if (scenarioData) shown.push(`The previously loaded scenario file (${scenarioData.fileName}) has been kept.`);
        setErrors(shown);
        return;
      }
      onScenarioLoaded({ ...data, fileName: file.name, fileSize: file.size });
    } catch (err) {
      setErrors([`Unable to read the file: ${err instanceof Error ? err.message : "unknown error"}`]);
    } finally {
      setLoading(false);
      if (inputRef.current) inputRef.current.value = "";
    }
  }

  const analytics = scenarioData ? computeScenarioAnalytics(scenarioData) : null;
  const cr = (v: number) => formatCr(v);
  const pct = (v: number | null) => (v === null ? "—" : `${v.toFixed(2)}%`);
  const signedCr = (v: number) => `${v >= 0 ? "+" : "−"}₹${Math.abs(v).toLocaleString("en-IN", { maximumFractionDigits: 2 })} Cr`;
  const signedPct = (v: number | null) => (v === null ? "—" : `${v >= 0 ? "+" : "−"}${Math.abs(v).toFixed(2)}%`);

  let crossCheck: { ok: boolean; text: string } | null = null;
  if (analytics && forecastData) {
    const sum = (pick: (r: ForecastRow) => number) => forecastData.rows.reduce((s, r) => s + pick(r), 0);
    const pairs: [string, number, number][] = [
      ["revenue", analytics.totals.Base.revenue, sum((r) => r.forecastRevenue)],
      ["EBITDA", analytics.totals.Base.ebitda, sum((r) => r.forecastEbitda)],
      ["group net profit", analytics.totals.Base.netProfit, sum((r) => r.forecastNetProfit)],
    ];
    const off = pairs.filter(([, a, b]) => Math.abs(a - b) > Math.max(Math.abs(b) * 0.005, 0.01)).map(([name]) => name);
    crossCheck = off.length
      ? { ok: false, text: `The Base scenario differs from the base-case forecast uploaded on the Forecasting page for: ${off.join(", ")}. Check that both files come from the same model run.` }
      : { ok: true, text: "The Base scenario totals agree with the base-case forecast uploaded on the Forecasting page." };
  }

  const m = scenarioData?.mapping;
  const detected: [string, string | null | undefined][] = [
    ["Quarter", m?.quarter], ["Scenario", m?.scenario], ["Revenue", m?.revenue], ["EBITDA", m?.ebitda], ["Group net profit", m?.netProfit],
    ["Revenue growth (assumption)", m?.revenueGrowth], ["EBITDA margin (assumption)", m?.ebitdaMargin], ["Net profit margin (assumption)", m?.netProfitMargin],
  ];

  return (
    <div className="space-y-6">
      <div>
        <p className="text-xs font-semibold uppercase tracking-[2px] text-emerald-400">SCENARIO PLANNING</p>
        <h3 className="mt-2 text-xl font-semibold">Optimistic, Base and Pessimistic scenarios</h3>
        <p className="mt-1 max-w-3xl text-sm text-slate-400">
          Upload <span className="text-slate-200">scenario_analysis.csv</span> from the FP&amp;A project. Every figure below is calculated from that file. The scenarios are illustrative analyst assumptions, not official Tata Consumer Products guidance.
        </p>
      </div>

      <input ref={inputRef} type="file" accept=".csv,text/csv" className="hidden" onChange={(event) => handleFile(event.target.files?.[0])} />

      {!scenarioData ? (
        <div
          onDragOver={(event) => { event.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}
          onDrop={(event) => { event.preventDefault(); setDragging(false); handleFile(event.dataTransfer.files?.[0]); }}
          className={`flex min-h-56 flex-col items-center justify-center rounded-2xl border border-dashed p-8 text-center transition ${dragging ? "border-emerald-300 bg-emerald-400/10" : "border-emerald-400/30 bg-emerald-400/[0.03]"}`}
        >
          <span className="mb-4 flex h-14 w-14 items-center justify-center rounded-2xl border border-emerald-400/20 bg-emerald-400/10 text-2xl text-emerald-300">◉</span>
          <p className="text-lg font-semibold">{loading ? "Validating scenario file…" : "Drag and drop scenario_analysis.csv here"}</p>
          <p className="mt-2 text-sm text-slate-400">or browse your computer</p>
          <button type="button" onClick={() => inputRef.current?.click()} disabled={loading} className="mt-4 rounded-lg bg-emerald-400 px-5 py-2.5 text-sm font-semibold text-[#061019] hover:bg-emerald-300 disabled:opacity-50">{loading ? "Please wait…" : "Choose scenario CSV"}</button>
          <p className="mt-4 text-xs text-slate-500">Supported: .csv · Maximum: 2 MB · 3 scenarios × 4 quarters</p>
        </div>
      ) : (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-emerald-400/20 bg-emerald-400/5 p-4">
          <div>
            <p className="text-sm font-semibold text-emerald-300">Scenario file loaded and validated</p>
            <p className="mt-1 text-sm text-slate-300">{scenarioData.fileName} · {formatBytes(scenarioData.fileSize)} · {SCENARIOS.length} scenarios × {scenarioData.quarters.length} quarters ({scenarioData.rows.length} records)</p>
          </div>
          <button type="button" onClick={() => inputRef.current?.click()} disabled={loading} className="rounded-lg border border-emerald-400/30 px-4 py-2 text-sm text-emerald-300 hover:bg-emerald-400/10 disabled:opacity-50">{loading ? "Validating…" : "Replace scenario file"}</button>
        </div>
      )}

      {errors.length > 0 && (
        <div role="alert" className="rounded-xl border border-red-400/20 bg-red-400/10 p-4 text-sm text-red-200">
          <p className="font-semibold">This scenario file was rejected.</p>
          <ul className="mt-2 list-disc space-y-1 pl-5 text-xs leading-5">{errors.map((message, i) => <li key={i}>{message}</li>)}</ul>
        </div>
      )}

      {!scenarioData || !analytics ? (
        <div className="rounded-2xl border border-white/10 bg-[#0c1b28] p-6">
          <h4 className="font-semibold">What the file needs</h4>
          <p className="mt-2 text-xs leading-6 text-slate-400">One row per scenario and quarter, with a quarter column, a scenario column (Optimistic, Base or Pessimistic), and revenue, EBITDA and group net profit values in ₹ crore. Revenue growth, EBITDA margin and net profit margin assumption columns are shown when present. All three scenarios and the same four quarters in each are required. Columns are matched by name, ignoring case, spaces and punctuation.</p>
          <p className="mt-3 text-xs text-slate-500">KPIs, charts, assumptions, sensitivity analysis and management insights appear once a valid file is uploaded.</p>
        </div>
      ) : (
        <>
          {crossCheck && <div role="status" className={`rounded-xl border p-4 text-xs leading-5 ${crossCheck.ok ? "border-emerald-400/20 bg-emerald-400/5 text-emerald-200" : "border-amber-400/20 bg-amber-400/5 text-amber-200"}`}>{crossCheck.text}</div>}
          {scenarioData.notes.map((note, i) => <div key={i} role="status" className="rounded-xl border border-amber-400/20 bg-amber-400/5 p-4 text-xs leading-5 text-amber-200">{note}</div>)}

          <div className="grid grid-cols-1 gap-4 xl:grid-cols-3">
            {SCENARIOS.map((name) => {
              const t = analytics.totals[name];
              const lines: [string, string][] = [
                ["Revenue", cr(t.revenue)], ["EBITDA", cr(t.ebitda)], ["Group net profit", cr(t.netProfit)],
                ["EBITDA margin", pct(t.ebitdaMargin)], ["Net profit margin", pct(t.netProfitMargin)],
              ];
              return (
                <div key={name} className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5 shadow-lg shadow-black/10" style={{ borderTop: `3px solid ${SCENARIO_COLORS[name]}` }}>
                  <div className="flex items-center justify-between"><p className="text-sm font-semibold" style={{ color: SCENARIO_COLORS[name] }}>{name}</p><span className="rounded bg-white/5 px-2 py-0.5 text-[10px] tracking-wide text-slate-400">4-QUARTER FORECAST TOTAL</span></div>
                  <dl className="mt-4 space-y-3">
                    {lines.map(([label, value], i) => (
                      <div key={label} className={`flex items-baseline justify-between gap-3 ${i === 3 ? "border-t border-white/10 pt-3" : ""}`}>
                        <dt className="text-xs text-slate-400">{label}{i >= 3 ? " (of 4-quarter revenue)" : ""}</dt>
                        <dd className="text-right text-base font-bold tracking-tight">{value}</dd>
                      </div>
                    ))}
                  </dl>
                </div>
              );
            })}
          </div>

          <div className="space-y-5">
            <div><h4 className="font-semibold">Scenario comparison · four-quarter forecast totals</h4><p className="mt-1 text-xs text-slate-500">Forecast estimates in ₹ crore, summed over {scenarioData.quarters.join(", ")}.</p></div>
            <div className="grid grid-cols-1 gap-5 xl:grid-cols-3">
              {SCENARIO_METRICS.map(({ key, label }) => (
                <GroupedBarChart key={key} title={`${label}: Optimistic vs Base vs Pessimistic`} subtitle="Four-quarter forecast total · ₹ crore" categories={["Four-quarter total"]}
                  series={SCENARIOS.map((s) => ({ name: s, color: SCENARIO_COLORS[s], values: [analytics.totals[s][key]] }))}
                  ariaLabel={`Bar chart comparing four-quarter forecast ${label.toLowerCase()} across the Optimistic, Base and Pessimistic scenarios`} />
              ))}
            </div>
          </div>

          <div className="space-y-5">
            <div><h4 className="font-semibold">Quarterly scenario trends</h4><p className="mt-1 text-xs text-slate-500">All three scenarios across the four forecast quarters · ₹ crore</p></div>
            <div className="grid grid-cols-1 gap-5 xl:grid-cols-3">
              {SCENARIO_METRICS.map(({ key, label }) => (
                <ScenarioLineChart key={key} title={`${label} by quarter`} categories={scenarioData.quarters}
                  series={SCENARIOS.map((s) => ({ name: s, color: SCENARIO_COLORS[s], values: scenarioData.quarters.map((q) => scenarioData.rows.find((r) => r.scenario === s && r.quarter === q)![key]) }))}
                  ariaLabel={`Line chart of quarterly forecast ${label.toLowerCase()} for the three scenarios`} />
              ))}
            </div>
          </div>

          <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
            <h4 className="font-semibold">Scenario assumptions</h4>
            <p className="mt-1 text-xs text-slate-500">Read from the uploaded file. Assumptions the file does not contain are shown as &ldquo;Not in file&rdquo; and are never filled in.</p>
            <div className="mt-4 overflow-x-auto rounded-xl border border-white/10">
              <table className="min-w-full text-left text-xs">
                <thead className="bg-white/5 text-slate-300"><tr>{["Scenario", "Quarter", "Revenue growth", "EBITDA margin", "Net profit margin"].map((h) => <th key={h} className="whitespace-nowrap px-4 py-3 font-semibold">{h}</th>)}</tr></thead>
                <tbody>{scenarioData.rows.map((r) => (
                  <tr key={`${r.scenario}-${r.quarter}`} className="border-t border-white/[0.06] text-slate-300">
                    <td className="whitespace-nowrap px-4 py-3 font-medium" style={{ color: SCENARIO_COLORS[r.scenario] }}>{r.scenario}</td>
                    <td className="whitespace-nowrap px-4 py-3">{r.quarter}</td>
                    {[r.revenueGrowthPct, r.ebitdaMarginPct, r.netProfitMarginPct].map((v, i) => <td key={i} className="whitespace-nowrap px-4 py-3">{v === null ? <span className="text-slate-500">Not in file</span> : `${v.toFixed(2)}%`}</td>)}
                  </tr>
                ))}</tbody>
              </table>
            </div>
            <p className="mt-4 rounded-xl border border-white/10 bg-white/[0.02] p-3 text-xs leading-5 text-slate-400">Scenarios are illustrative analyst assumptions, not official Tata Consumer Products guidance, internal budgets or management forecasts.</p>
            <details className="mt-3 text-xs text-slate-400"><summary className="cursor-pointer text-slate-300">Detected CSV columns</summary>
              <ul className="mt-2 grid gap-1 sm:grid-cols-2">{detected.map(([label, value]) => <li key={label}>{label}: <span className={value ? "text-emerald-200" : "text-slate-500"}>{value ?? "not present"}</span></li>)}</ul>
            </details>
          </div>

          <div className="grid grid-cols-1 gap-5 xl:grid-cols-2">
            <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
              <h4 className="font-semibold">Sensitivity analysis</h4>
              <p className="mt-1 text-xs text-slate-500">Four-quarter totals · percentages are relative to the Base scenario</p>
              <div className="mt-4 overflow-x-auto rounded-xl border border-white/10">
                <table className="min-w-full text-left text-xs">
                  <thead className="bg-white/5 text-slate-300"><tr>{["Measure", "Revenue", "EBITDA", "Group net profit"].map((h) => <th key={h} className="whitespace-nowrap px-4 py-3 font-semibold">{h}</th>)}</tr></thead>
                  <tbody className="text-slate-300">
                    {([
                      ["Optimistic total", (s: ScenarioSensitivity) => cr(s.optimistic)],
                      ["Base total", (s: ScenarioSensitivity) => cr(s.base)],
                      ["Pessimistic total", (s: ScenarioSensitivity) => cr(s.pessimistic)],
                      ["Optimistic − Pessimistic", (s: ScenarioSensitivity) => signedCr(s.range)],
                      ["…as % of Base", (s: ScenarioSensitivity) => pct(s.rangePctOfBase)],
                      ["Optimistic vs Base", (s: ScenarioSensitivity) => `${signedCr(s.upside)} (${signedPct(s.upsidePct)})`],
                      ["Pessimistic vs Base", (s: ScenarioSensitivity) => `${signedCr(s.downside)} (${signedPct(s.downsidePct)})`],
                    ] as [string, (s: ScenarioSensitivity) => string][]).map(([label, fn]) => (
                      <tr key={label} className="border-t border-white/[0.06]">
                        <td className="whitespace-nowrap px-4 py-3 text-slate-400">{label}</td>
                        {SCENARIO_METRICS.map(({ key }) => <td key={key} className="whitespace-nowrap px-4 py-3">{fn(analytics.sensitivity[key])}</td>)}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
            <RiskRangeChart sensitivity={analytics.sensitivity} />
          </div>

          <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div><h4 className="font-semibold">Quarter-by-quarter scenario differences</h4><p className="mt-1 text-xs text-slate-500">Spread = Optimistic minus Pessimistic, in ₹ crore</p></div>
              <div className="flex gap-2" role="tablist" aria-label="Metric">
                {SCENARIO_METRICS.map(({ key, label }) => (
                  <button key={key} role="tab" aria-selected={diffMetric === key} onClick={() => setDiffMetric(key)} className={`rounded-lg border px-3 py-1.5 text-xs transition ${diffMetric === key ? "border-emerald-400/30 bg-emerald-400/10 text-emerald-300" : "border-white/10 text-slate-400 hover:bg-white/5"}`}>{label}</button>
                ))}
              </div>
            </div>
            <div className="mt-4 overflow-x-auto rounded-xl border border-white/10">
              <table className="min-w-full text-left text-xs">
                <thead className="bg-white/5 text-slate-300"><tr>{["Quarter", "Optimistic", "Base", "Pessimistic", "Spread (₹ Cr)", "Spread % of Base"].map((h) => <th key={h} className="whitespace-nowrap px-4 py-3 font-semibold">{h}</th>)}</tr></thead>
                <tbody>{analytics.quarterly[diffMetric].map((q) => (
                  <tr key={q.quarter} className="border-t border-white/[0.06] text-slate-300">
                    <td className="whitespace-nowrap px-4 py-3">{q.quarter}</td>
                    <td className="whitespace-nowrap px-4 py-3">{q.optimistic.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td>
                    <td className="whitespace-nowrap px-4 py-3">{q.base.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td>
                    <td className="whitespace-nowrap px-4 py-3">{q.pessimistic.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td>
                    <td className="whitespace-nowrap px-4 py-3">{signedCr(q.spread)}</td>
                    <td className="whitespace-nowrap px-4 py-3">{pct(q.spreadPctOfBase)}</td>
                  </tr>
                ))}</tbody>
              </table>
            </div>
          </div>

          <div className="rounded-2xl border border-white/[0.08] bg-[#0c1b28] p-5">
            <h4 className="font-semibold">Management insights</h4>
            <p className="mt-1 text-xs text-slate-500">Generated from the uploaded scenario figures</p>
            <ul className="mt-4 space-y-3">
              {analytics.insights.map((text, i) => <li key={i} className="rounded-xl border border-emerald-400/10 bg-emerald-400/5 p-4 text-sm leading-6 text-slate-300">{text}</li>)}
            </ul>
          </div>
        </>
      )}
    </div>
  );
}


/* ───────────────────────── Management report & exports ───────────────────────── */

function ReportsExportsWorkspace({
  workbookData,
  forecastData,
  scenarioData,
}: {
  workbookData: WorkbookData | null;
  forecastData: ForecastData | null;
  scenarioData: ScenarioData | null;
}) {
  const actualSheets = workbookData
    ? workbookData.sheetNames.map((name) => {
        const sheet = workbookData.sheets[name];
        const map = detectFinancialColumns(sheet.headers);
        if (!map.revenue || !map.ebitda || !map.netProfit) return null;
        const rows = sheet.rows.map((row, index) => {
          const revenue = toNumber(row[map.revenue!]);
          const ebitda = toNumber(row[map.ebitda!]);
          const netProfit = toNumber(row[map.netProfit!]);
          if (revenue === null || ebitda === null || netProfit === null) return null;
          return {
            period: map.period ? String(row[map.period] ?? `Period ${index + 1}`) : `Period ${index + 1}`,
            revenue, ebitda, netProfit,
            ebitdaMargin: revenue ? ebitda / revenue * 100 : 0,
            netProfitMargin: revenue ? netProfit / revenue * 100 : 0,
          };
        }).filter((row): row is NonNullable<typeof row> => row !== null);
        return rows.length ? { name, rows } : null;
      }).filter((item): item is NonNullable<typeof item> => item !== null)
    : [];

  const quarterly = actualSheets.find((sheet) => /quarterly.?actuals/i.test(sheet.name)) ?? actualSheets[0] ?? null;
  const annual = actualSheets.find((sheet) => /annual.?highlights/i.test(sheet.name)) ?? null;
  const latest = quarterly?.rows[quarterly.rows.length - 1] ?? annual?.rows[annual.rows.length - 1] ?? null;
  const first = quarterly?.rows[0] ?? null;
  const scenarioAnalytics = scenarioData ? computeScenarioAnalytics(scenarioData) : null;
  const money = (v: number) => `₹${v.toLocaleString("en-IN", { maximumFractionDigits: 2 })} Cr`;
  const pct = (v: number) => `${v.toFixed(2)}%`;

  const downloadExcel = () => {
    const wb = XLSX.utils.book_new();
    if (workbookData) {
      workbookData.sheetNames.forEach((name) => {
        const sheet = workbookData.sheets[name];
        const aoa = [sheet.headers, ...sheet.rows.map((row) => sheet.headers.map((header) => row[header] ?? null))];
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        XLSX.utils.book_append_sheet(wb, ws, name.slice(0, 31));
      });
    }
    if (quarterly) {
      const ws = XLSX.utils.json_to_sheet(quarterly.rows.map((r) => ({
        Period: r.period, "Revenue (INR Cr)": r.revenue, "EBITDA (INR Cr)": r.ebitda,
        "Group net profit (INR Cr)": r.netProfit, "EBITDA margin (%)": r.ebitdaMargin,
        "Net profit margin (%)": r.netProfitMargin,
      })));
      XLSX.utils.book_append_sheet(wb, ws, "Historical KPIs");
    }
    if (forecastData?.rows.length) {
      const ws = XLSX.utils.json_to_sheet(forecastData.rows.map((r) => ({
        Quarter: r.quarter, "Revenue (INR Cr)": r.forecastRevenue, "EBITDA (INR Cr)": r.forecastEbitda,
        "Group net profit (INR Cr)": r.forecastNetProfit, "Revenue growth (%)": r.revenueGrowthPct,
        "EBITDA margin (%)": r.ebitdaMarginPct, "Net profit margin (%)": r.netProfitMarginPct,
        "Forecast type": r.forecastType,
      })));
      XLSX.utils.book_append_sheet(wb, ws, "Base Forecast");
    }
    if (scenarioData?.rows.length) {
      const ws = XLSX.utils.json_to_sheet(scenarioData.rows.map((r) => ({
        Quarter: r.quarter, Scenario: r.scenario, "Revenue (INR Cr)": r.revenue,
        "EBITDA (INR Cr)": r.ebitda, "Group net profit (INR Cr)": r.netProfit,
        "Revenue growth (%)": r.revenueGrowthPct, "EBITDA margin (%)": r.ebitdaMarginPct,
        "Net profit margin (%)": r.netProfitMarginPct,
      })));
      XLSX.utils.book_append_sheet(wb, ws, "Scenario Analysis");
    }
    const summary = [
      ["FinSight AI · Financial Intelligence Report"],
      ["Generated", new Date().toLocaleString("en-IN")],
      ["Company / case", "Tata Consumer Products Limited (TCPL)"],
      ["Currency", "INR crore unless otherwise stated"],
      ["Actual workbook", workbookData?.fileName ?? "Not uploaded"],
      ["Forecast file", forecastData?.fileName ?? "Not uploaded"],
      ["Scenario file", scenarioData?.fileName ?? "Not uploaded"],
      [],
      ["Latest period", latest?.period ?? "Not available"],
      ["Revenue (INR Cr)", latest?.revenue ?? null],
      ["EBITDA (INR Cr)", latest?.ebitda ?? null],
      ["Group net profit (INR Cr)", latest?.netProfit ?? null],
      ["EBITDA margin (%)", latest?.ebitdaMargin ?? null],
      ["Net profit margin (%)", latest?.netProfitMargin ?? null],
      [],
      ["Important", "Forecasts and scenarios are analyst estimates, not official company guidance or internal budgets."],
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summary), "Executive Summary");
    if (scenarioAnalytics) {
      const rows = (["Optimistic", "Base", "Pessimistic"] as ScenarioName[]).map((name) => ({
        Scenario: name,
        "4-quarter revenue (INR Cr)": scenarioAnalytics.totals[name].revenue,
        "4-quarter EBITDA (INR Cr)": scenarioAnalytics.totals[name].ebitda,
        "4-quarter group net profit (INR Cr)": scenarioAnalytics.totals[name].netProfit,
        "EBITDA margin (%)": scenarioAnalytics.totals[name].ebitdaMargin,
        "Net profit margin (%)": scenarioAnalytics.totals[name].netProfitMargin,
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Scenario Summary");
    }
    XLSX.writeFile(wb, "FinSight_AI_Management_Report.xlsx");
  };

  const trendRows = quarterly?.rows ?? [];
  const maxRevenue = Math.max(1, ...trendRows.map((r) => r.revenue));
  const printDate = new Date().toLocaleDateString("en-IN", { day: "2-digit", month: "long", year: "numeric" });

  return (
    <div className="space-y-6">
      <style jsx global>{`
        @media print {
          @page { size: A4; margin: 14mm; }
          body { background: #fff !important; color: #17212b !important; }
          body * { visibility: hidden !important; }
          .print-report, .print-report * { visibility: visible !important; }
          .print-report { position: absolute !important; inset: 0 auto auto 0 !important; width: 100% !important; color: #17212b !important; background: #fff !important; padding: 0 !important; }
          .no-print { display: none !important; }
          .print-card { break-inside: avoid; border: 1px solid #d9e1e7 !important; background: #fff !important; color: #17212b !important; box-shadow: none !important; }
          .print-muted { color: #52616d !important; }
          .print-report h1, .print-report h2, .print-report h3, .print-report p, .print-report td, .print-report th, .print-report span { color: #17212b !important; }
          .print-table { width: 100%; border-collapse: collapse; font-size: 9px; }
          .print-table th, .print-table td { border: 1px solid #d7e0e6; padding: 5px 6px; text-align: right; }
          .print-table th:first-child, .print-table td:first-child { text-align: left; }
          .print-table th { background: #edf3f5 !important; }
          .print-section { margin-top: 18px; break-inside: avoid; }
          .print-chart-bar { print-color-adjust: exact; -webkit-print-color-adjust: exact; }
        }
      `}</style>

      <div className="no-print flex flex-wrap items-start justify-between gap-4">
        <div>
          <p className="text-xs font-semibold uppercase tracking-[2px] text-emerald-400">MANAGEMENT REPORTING</p>
          <h3 className="mt-2 text-xl font-semibold">Management report & exports</h3>
          <p className="mt-1 max-w-3xl text-sm leading-6 text-slate-400">Create a presentation-ready PDF report or a multi-sheet Excel pack from the files currently loaded in FinSight AI.</p>
        </div>
        <div className="flex flex-wrap gap-3">
          <button type="button" onClick={() => window.print()} className="rounded-xl border border-emerald-400/30 px-4 py-2.5 text-sm font-semibold text-emerald-300 hover:bg-emerald-400/10">↓ Generate PDF report</button>
          <button type="button" onClick={downloadExcel} disabled={!workbookData && !forecastData && !scenarioData} className="rounded-xl bg-emerald-400 px-4 py-2.5 text-sm font-semibold text-[#061019] hover:bg-emerald-300 disabled:cursor-not-allowed disabled:opacity-40">↓ Export Excel pack</button>
        </div>
      </div>

      {!workbookData && !forecastData && !scenarioData && (
        <div className="no-print rounded-2xl border border-amber-400/20 bg-amber-400/5 p-5 text-sm text-amber-100">
          Upload your financial workbook, forecast CSV and scenario CSV in their respective workspace pages first. The report will include whichever validated files are currently loaded.
        </div>
      )}

      <article className="print-report rounded-2xl border border-white/10 bg-[#f8fafc] p-6 text-slate-900 shadow-xl md:p-9">
        <header className="border-b-2 border-emerald-600 pb-5">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div>
              <p className="text-sm font-bold uppercase tracking-[3px] text-emerald-700">FinSight AI</p>
              <h1 className="mt-2 text-3xl font-bold tracking-tight text-slate-900">Financial Intelligence Report</h1>
              <p className="mt-2 text-sm text-slate-600">Tata Consumer Products Limited · Independent portfolio analysis</p>
            </div>
            <div className="text-right text-xs leading-5 text-slate-500"><p>Generated {printDate}</p><p>Currency: INR crore</p></div>
          </div>
          <div className="mt-4 grid gap-1 text-xs text-slate-600 sm:grid-cols-3">
            <span>Actuals: {workbookData?.fileName ?? "Not loaded"}</span>
            <span>Forecast: {forecastData?.fileName ?? "Not loaded"}</span>
            <span>Scenarios: {scenarioData?.fileName ?? "Not loaded"}</span>
          </div>
        </header>

        <section className="print-section">
          <h2 className="text-lg font-bold text-slate-900">Executive summary</h2>
          {latest ? (
            <>
              <p className="mt-2 text-sm leading-6 text-slate-700">Latest available period, <strong>{latest.period}</strong>, records revenue of <strong>{money(latest.revenue)}</strong>, EBITDA of <strong>{money(latest.ebitda)}</strong> and group net profit of <strong>{money(latest.netProfit)}</strong>. EBITDA margin is <strong>{pct(latest.ebitdaMargin)}</strong> and net profit margin is <strong>{pct(latest.netProfitMargin)}</strong>.</p>
              {first && first.revenue !== 0 && <p className="mt-2 text-sm leading-6 text-slate-700">Across the available historical series, revenue moved from {money(first.revenue)} in {first.period} to {money(latest.revenue)} in {latest.period}. This is a descriptive comparison and does not establish the causes of performance.</p>}
            </>
          ) : <p className="mt-2 text-sm text-slate-600">Upload a financial workbook to populate the historical executive summary.</p>}
          <div className="mt-4 grid grid-cols-2 gap-3 md:grid-cols-4">
            {[
              ["Revenue", latest ? money(latest.revenue) : "—"],
              ["EBITDA", latest ? money(latest.ebitda) : "—"],
              ["Group net profit", latest ? money(latest.netProfit) : "—"],
              ["EBITDA margin", latest ? pct(latest.ebitdaMargin) : "—"],
            ].map(([label, value]) => <div key={label} className="print-card rounded-xl border border-slate-200 bg-white p-3"><p className="text-[10px] font-semibold uppercase tracking-wide text-slate-500">{label}</p><p className="mt-2 text-base font-bold text-slate-900">{value}</p></div>)}
          </div>
        </section>

        {trendRows.length > 1 && (
          <section className="print-section">
            <h2 className="text-lg font-bold text-slate-900">Historical financial trends</h2>
            <p className="mt-1 text-xs text-slate-500">Quarterly revenue and profitability from the uploaded workbook.</p>
            <div className="mt-3 grid grid-cols-2 gap-4">
              <div className="print-card rounded-xl border border-slate-200 bg-white p-3">
                <h3 className="text-sm font-semibold">Revenue by period (₹ Cr)</h3>
                <div className="mt-3 flex h-32 items-end gap-1.5 border-b border-slate-200 px-1">
                  {trendRows.map((r) => <div key={r.period} className="print-chart-bar flex min-w-0 flex-1 flex-col items-center justify-end" title={`${r.period}: ${money(r.revenue)}`}><span className="mb-1 text-[8px] text-slate-600">{Math.round(r.revenue).toLocaleString("en-IN")}</span><div className="w-full rounded-t bg-emerald-500" style={{ height: `${Math.max(5, r.revenue / maxRevenue * 85)}px` }} /></div>)}
                </div>
                <div className="mt-2 flex gap-1">{trendRows.map((r) => <span key={r.period} className="min-w-0 flex-1 truncate text-center text-[7px] text-slate-500">{r.period.replace(" FY", "\nFY")}</span>)}</div>
              </div>
              <div className="print-card rounded-xl border border-slate-200 bg-white p-3">
                <h3 className="text-sm font-semibold">Profitability margins (%)</h3>
                <table className="print-table mt-3"><thead><tr><th>Period</th><th>EBITDA</th><th>Net profit</th></tr></thead><tbody>{trendRows.map((r) => <tr key={r.period}><td>{r.period}</td><td>{pct(r.ebitdaMargin)}</td><td>{pct(r.netProfitMargin)}</td></tr>)}</tbody></table>
              </div>
            </div>
          </section>
        )}

        {actualSheets.length > 0 && (
          <section className="print-section">
            <h2 className="text-lg font-bold text-slate-900">Historical financial data</h2>
            {actualSheets.map((sheet) => (
              <div key={sheet.name} className="mt-3">
                <h3 className="mb-2 text-sm font-semibold text-slate-700">{sheet.name}</h3>
                <table className="print-table"><thead><tr><th>Period</th><th>Revenue (₹ Cr)</th><th>EBITDA (₹ Cr)</th><th>Group net profit (₹ Cr)</th><th>EBITDA margin</th><th>Net profit margin</th></tr></thead>
                  <tbody>{sheet.rows.map((r, i) => <tr key={`${sheet.name}-${r.period}-${i}`}><td>{r.period}</td><td>{r.revenue.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{r.ebitda.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{r.netProfit.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{pct(r.ebitdaMargin)}</td><td>{pct(r.netProfitMargin)}</td></tr>)}</tbody>
                </table>
              </div>
            ))}
          </section>
        )}

        {forecastData?.rows.length ? (
          <section className="print-section">
            <h2 className="text-lg font-bold text-slate-900">Base-case forecast</h2>
            <p className="mt-1 text-xs text-slate-600">Analyst estimates based on the uploaded forecast file; not company guidance.</p>
            <table className="print-table mt-3"><thead><tr><th>Quarter</th><th>Revenue (₹ Cr)</th><th>EBITDA (₹ Cr)</th><th>Group net profit (₹ Cr)</th><th>EBITDA margin</th><th>Net profit margin</th></tr></thead>
              <tbody>{forecastData.rows.map((r) => <tr key={r.quarter}><td>{r.quarter}</td><td>{r.forecastRevenue.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{r.forecastEbitda.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{r.forecastNetProfit.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{pct(r.ebitdaMarginPct)}</td><td>{pct(r.netProfitMarginPct)}</td></tr>)}</tbody>
            </table>
            <p className="mt-2 text-xs text-slate-600">Methodology: forecast revenue is shown from the uploaded CSV; EBITDA and group net profit are analyst forecast values. Assumptions are not official company budgets or guidance.</p>
          </section>
        ) : null}

        {scenarioData?.rows.length && scenarioAnalytics ? (
          <section className="print-section">
            <h2 className="text-lg font-bold text-slate-900">Scenario analysis · four-quarter totals</h2>
            <p className="mt-1 text-xs text-slate-600">Illustrative analyst scenarios, not official company guidance.</p>
            <table className="print-table mt-3"><thead><tr><th>Scenario</th><th>Revenue (₹ Cr)</th><th>EBITDA (₹ Cr)</th><th>Group net profit (₹ Cr)</th><th>EBITDA margin</th><th>Net profit margin</th></tr></thead>
              <tbody>{(["Optimistic", "Base", "Pessimistic"] as ScenarioName[]).map((name) => { const t = scenarioAnalytics.totals[name]; return <tr key={name}><td>{name}</td><td>{t.revenue.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{t.ebitda.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{t.netProfit.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{pct(t.ebitdaMargin)}</td><td>{pct(t.netProfitMargin)}</td></tr>; })}</tbody>
            </table>
            <div className="mt-4 grid grid-cols-3 gap-3">
              {(["revenue", "ebitda", "netProfit"] as ScenarioMetricKey[]).map((key) => {
                const values = scenarioAnalytics.totals;
                const max = Math.max(values.Optimistic[key], values.Base[key], values.Pessimistic[key]);
                return <div key={key} className="print-card rounded-xl border border-slate-200 bg-white p-3"><p className="text-xs font-semibold capitalize text-slate-700">{key === "netProfit" ? "Group net profit" : key}</p>{(["Optimistic", "Base", "Pessimistic"] as ScenarioName[]).map((name) => <div key={name} className="mt-2"><div className="flex justify-between text-[9px]"><span>{name}</span><span>{Math.round(values[name][key]).toLocaleString("en-IN")}</span></div><div className="mt-1 h-2 rounded bg-slate-100"><div className="print-chart-bar h-2 rounded" style={{ width: `${values[name][key] / max * 100}%`, background: name === "Optimistic" ? "#10b981" : name === "Base" ? "#0ea5e9" : "#f43f5e" }} /></div></div>)}</div>;
              })}
            </div>
            <h3 className="mt-4 text-sm font-semibold text-slate-800">Management observations</h3>
            <ul className="mt-2 list-disc space-y-1 pl-5 text-xs leading-5 text-slate-700">{scenarioAnalytics.insights.slice(0, 5).map((insight, i) => <li key={i}>{insight}</li>)}</ul>
            <table className="print-table mt-4"><thead><tr><th>Quarter</th><th>Scenario</th><th>Revenue (₹ Cr)</th><th>EBITDA (₹ Cr)</th><th>Group net profit (₹ Cr)</th></tr></thead><tbody>{scenarioData.rows.map((r, i) => <tr key={`${r.quarter}-${r.scenario}-${i}`}><td>{r.quarter}</td><td>{r.scenario}</td><td>{r.revenue.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{r.ebitda.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td><td>{r.netProfit.toLocaleString("en-IN", { maximumFractionDigits: 2 })}</td></tr>)}</tbody></table>
          </section>
        ) : null}

        <section className="print-section border-t border-slate-200 pt-4">
          <h2 className="text-sm font-bold text-slate-900">Scope, sources & limitations</h2>
          <p className="mt-2 text-xs leading-5 text-slate-600">Historical figures are reproduced from the workbook uploaded by the user. This report is an independent portfolio analysis and is not commissioned by Tata Consumer Products Limited. Forecasts and scenarios are analyst estimates based on the uploaded files, not company guidance, internal budgets or management forecasts. Results depend on the completeness and accuracy of the uploaded source files. Calculated margins equal the relevant profit measure divided by revenue. No causal explanation is inferred from these descriptive comparisons.</p>
          <p className="mt-2 text-[10px] text-slate-500">FinSight AI · Financial Intelligence Platform · Generated {printDate}</p>
        </section>
      </article>
    </div>
  );
}



const FINSIGHT_API_BASE = (process.env.NEXT_PUBLIC_API_URL || "https://finsight-ai-api-93wk.onrender.com").replace(/\/$/, "");

type ApiRecord = Record<string, unknown>;

function apiRecords(payload: unknown): ApiRecord[] {
  if (Array.isArray(payload)) return payload as ApiRecord[];
  if (payload && typeof payload === "object") {
    const obj = payload as { records?: unknown; data?: unknown };
    if (Array.isArray(obj.records)) return obj.records as ApiRecord[];
    if (Array.isArray(obj.data)) return obj.data as ApiRecord[];
  }
  return [];
}

function apiKey(value: string) {
  return value.toLowerCase().replace(/[^a-z0-9]/g, "");
}

function apiValue(row: ApiRecord, aliases: string[]): unknown {
  const entries = Object.entries(row);
  for (const alias of aliases) {
    const target = apiKey(alias);
    const exact = entries.find(([key]) => apiKey(key) === target);
    if (exact) return exact[1];
  }
  for (const alias of aliases) {
    const target = apiKey(alias);
    const partial = entries.find(([key]) => apiKey(key).includes(target));
    if (partial) return partial[1];
  }
  return null;
}

function apiText(value: unknown, fallback = ""): string {
  return value === null || value === undefined ? fallback : String(value);
}

function apiNumeric(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (value === null || value === undefined || value === "") return null;
  const parsed = Number(String(value).replace(/[₹,\s%]/g, ""));
  return Number.isFinite(parsed) ? parsed : null;
}

function workbookFromApi(records: ApiRecord[]): WorkbookData | null {
  if (!records.length) return null;
  const headers = Object.keys(records[0]);
  const rows = records.map((record) => Object.fromEntries(headers.map((header) => [header, record[header] ?? null])));
  const signatures = rows.map((row) => JSON.stringify(headers.map((header) => row[header] ?? null)));
  let blankCells = 0;
  rows.forEach((row) => headers.forEach((header) => {
    if (row[header] === null || row[header] === undefined || String(row[header]).trim() === "") blankCells++;
  }));
  const sheet: SheetInspection = {
    headers, rows, totalRows: rows.length, blankCells,
    duplicateRows: signatures.length - new Set(signatures).size, emptyRows: 0,
  };
  return {
    fileName: "API: quarterly_financial_analysis.csv",
    fileSize: 0,
    sheetNames: ["Quarterly Actuals"],
    activeSheet: "Quarterly Actuals",
    sheets: { "Quarterly Actuals": sheet },
  };
}

function forecastFromApi(records: ApiRecord[]): ForecastRow[] {
  return records.map((r) => ({
    quarter: apiText(apiValue(r, ["Quarter"])),
    quarterEnd: apiText(apiValue(r, ["Quarter_End", "Quarter End"]), "—"),
    comparableQuarter: apiText(apiValue(r, ["Comparable_Actual_Quarter", "Comparable Actual Quarter"])),
    comparableActualRevenue: apiNumeric(apiValue(r, ["Comparable_Actual_Revenue_INR_Cr", "Comparable Actual Revenue"])) ?? NaN,
    forecastRevenue: apiNumeric(apiValue(r, ["Forecast_Revenue_INR_Cr", "Forecast Revenue"])) ?? NaN,
    forecastEbitda: apiNumeric(apiValue(r, ["Forecast_EBITDA_INR_Cr", "Forecast EBITDA"])) ?? NaN,
    forecastNetProfit: apiNumeric(apiValue(r, ["Forecast_Group_Net_Profit_INR_Cr", "Forecast Group Net Profit", "Forecast Net Profit"])) ?? NaN,
    revenueGrowthPct: apiNumeric(apiValue(r, ["Assumed_Revenue_Growth_Pct", "Revenue Growth Pct"])) ?? NaN,
    ebitdaMarginPct: apiNumeric(apiValue(r, ["Assumed_EBITDA_Margin_Pct", "EBITDA Margin Pct"])) ?? NaN,
    netProfitMarginPct: apiNumeric(apiValue(r, ["Assumed_Group_Net_Profit_Margin_Pct", "Group Net Profit Margin Pct", "Net Profit Margin Pct"])) ?? NaN,
    forecastType: apiText(apiValue(r, ["Forecast_Type", "Forecast Type"]), "Analyst estimate"),
  })).filter((r) => r.quarter && r.comparableQuarter &&
    [r.comparableActualRevenue, r.forecastRevenue, r.forecastEbitda, r.forecastNetProfit, r.revenueGrowthPct, r.ebitdaMarginPct, r.netProfitMarginPct].every(Number.isFinite));
}

function scenarioFromApi(records: ApiRecord[]): ScenarioData | null {
  if (!records.length) return null;
  const headers = Object.keys(records[0]);
  const mapping = detectScenarioColumns(headers);
  const rows: ScenarioRow[] = records.map((r) => {
    const scenario = canonicalScenario(apiText(apiValue(r, [mapping.scenario ?? "Scenario"])));
    const revenue = apiNumeric(apiValue(r, [mapping.revenue ?? "Revenue"]));
    const ebitda = apiNumeric(apiValue(r, [mapping.ebitda ?? "EBITDA"]));
    const netProfit = apiNumeric(apiValue(r, [mapping.netProfit ?? "Group Net Profit", "Group_Net_Profit_INR_Cr"]));
    return {
      quarter: apiText(apiValue(r, [mapping.quarter ?? "Quarter"])),
      scenario: scenario ?? "Base",
      revenue: revenue ?? NaN,
      ebitda: ebitda ?? NaN,
      netProfit: netProfit ?? NaN,
      revenueGrowthPct: apiNumeric(apiValue(r, [mapping.revenueGrowth ?? "Revenue Growth"])),
      ebitdaMarginPct: apiNumeric(apiValue(r, [mapping.ebitdaMargin ?? "EBITDA Margin"])),
      netProfitMarginPct: apiNumeric(apiValue(r, [mapping.netProfitMargin ?? "Net Profit Margin"])),
    };
  }).filter((r) => r.quarter && [r.revenue, r.ebitda, r.netProfit].every(Number.isFinite));
  if (!rows.length) return null;
  const quarters = Array.from(new Set(rows.map((r) => r.quarter)));
  return {
    fileName: "API: scenario_analysis.csv",
    fileSize: 0,
    quarters,
    rows,
    mapping,
    notes: [],
  };
}


function AIAnalystWorkspace() {
  const [question, setQuestion] = useState("");
  const [messages, setMessages] = useState<{ role: "user" | "assistant"; text: string }[]>([
    { role: "assistant", text: "Hello. I can analyse the financial data currently available in FinSight. Ask about revenue, margins, profitability, forecasts or scenarios. I will distinguish reported actuals from analyst estimates." },
  ]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  async function ask(event: React.FormEvent) {
    event.preventDefault();
    const q = question.trim();
    if (!q || busy) return;
    setQuestion(""); setError(""); setMessages((old) => [...old, { role: "user", text: q }]); setBusy(true);
    try {
      const response = await fetch(`${FINSIGHT_API_BASE}/api/analyst`, {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ question: q }),
      });
      const payload = await response.json();
      if (!response.ok) throw new Error(payload.detail || `Request failed (${response.status})`);
      setMessages((old) => [...old, { role: "assistant", text: String(payload.answer || "No answer returned.") }]);
    } catch (e) { setError(e instanceof Error ? e.message : "Could not reach the analyst service."); }
    finally { setBusy(false); }
  }
  const suggestions = ["Summarise the latest financial performance", "How have revenue and EBITDA margins changed?", "Compare the forecast with historical actuals", "What are the key risks in the scenarios?"];
  return <div className="mx-auto max-w-4xl space-y-5">
    <div><p className="text-xs font-semibold uppercase tracking-[2px] text-emerald-400">FINANCIAL QUESTION & ANSWER</p><h3 className="mt-2 text-xl font-semibold">Ask your financial analyst</h3><p className="mt-1 text-sm text-slate-400">Answers are grounded in the FP&amp;A datasets connected to this application. Gemini is optional; local analysis works without an API key.</p></div>
    <div className="min-h-[360px] space-y-4 rounded-2xl border border-white/10 bg-[#0c1b28] p-5" aria-live="polite">
      {messages.map((m, i) => <div key={i} className={`max-w-[90%] whitespace-pre-wrap rounded-xl p-4 text-sm leading-6 ${m.role === "user" ? "ml-auto bg-emerald-400/10 text-emerald-100" : "border border-white/10 bg-[#091520] text-slate-200"}`}><p className="mb-1 text-[10px] font-semibold uppercase tracking-wider text-slate-500">{m.role === "user" ? "You" : "FinSight Analyst"}</p>{m.text}</div>)}
      {busy && <p className="text-sm text-emerald-300">Analysing your financial data…</p>}
      {error && <p role="alert" className="rounded-lg border border-red-400/20 bg-red-400/5 p-3 text-sm text-red-200">{error}</p>}
    </div>
    <div className="flex flex-wrap gap-2">{suggestions.map((s) => <button key={s} type="button" onClick={() => setQuestion(s)} className="rounded-full border border-white/10 px-3 py-2 text-xs text-slate-300 hover:border-emerald-400/40 hover:text-emerald-200">{s}</button>)}</div>
    <form onSubmit={ask} className="flex gap-2 rounded-2xl border border-white/10 bg-[#0c1b28] p-2"><input value={question} onChange={(e) => setQuestion(e.target.value)} placeholder="Ask about revenue, EBITDA, profitability…" className="min-w-0 flex-1 bg-transparent px-3 py-2 text-sm text-white outline-none placeholder:text-slate-500" /><button disabled={busy || !question.trim()} className="rounded-xl bg-emerald-400 px-5 py-2 text-sm font-semibold text-[#061019] disabled:opacity-40">{busy ? "Thinking…" : "Ask"}</button></form>
    <p className="text-[11px] leading-5 text-slate-500">Portfolio-analysis tool, not investment advice. Forecasts and scenarios are analyst estimates, not company guidance. Verify important figures against source filings.</p>
  </div>;
}

export default function Home() {
  const [active, setActive] = useState("Overview");
  const [workbookData, setWorkbookData] = useState<WorkbookData | null>(null);
  const [forecastData, setForecastData] = useState<ForecastData | null>(null);
  const [scenarioData, setScenarioData] = useState<ScenarioData | null>(null);
  const [apiState, setApiState] = useState<"loading" | "connected" | "partial" | "error">("loading");
  const [apiMessage, setApiMessage] = useState("Connecting to the FP&A backend…");

  useEffect(() => {
    let cancelled = false;
    async function loadPortfolioData() {
      const endpoints = [
        { key: "actuals", path: "/api/actuals" },
        { key: "forecast", path: "/api/forecast" },
        { key: "scenarios", path: "/api/scenarios" },
      ] as const;
      const results = await Promise.allSettled(endpoints.map(async (endpoint) => {
        const response = await fetch(`${FINSIGHT_API_BASE}${endpoint.path}`, { cache: "no-store" });
        if (!response.ok) throw new Error(`${endpoint.path} returned HTTP ${response.status}`);
        return { key: endpoint.key, records: apiRecords(await response.json()) };
      }));
      if (cancelled) return;

      let successful = 0;
      const issues: string[] = [];
      results.forEach((result, index) => {
        const endpoint = endpoints[index];
        if (result.status === "rejected") {
          issues.push(`${endpoint.key}: ${result.reason instanceof Error ? result.reason.message : "request failed"}`);
          return;
        }
        successful++;
        const records = result.value.records;
        if (!records.length) {
          issues.push(`${endpoint.key}: API returned no records`);
          return;
        }
        if (endpoint.key === "actuals") {
          const data = workbookFromApi(records);
          if (data) setWorkbookData(data);
          else issues.push("actuals: no usable rows");
        } else if (endpoint.key === "forecast") {
          const rows = forecastFromApi(records);
          if (rows.length) setForecastData({ fileName: "API: base_case_forecast.csv", fileSize: 0, rows });
          else issues.push("forecast: response columns did not match the expected forecast schema");
        } else {
          const data = scenarioFromApi(records);
          if (data) setScenarioData(data);
          else issues.push("scenarios: response columns did not match the expected scenario schema");
        }
      });

      const allLoaded = successful === 3 && issues.length === 0;
      setApiState(allLoaded ? "connected" : successful > 0 ? "partial" : "error");
      setApiMessage(allLoaded
        ? "Connected · TCPL actuals, forecast and scenarios loaded from FastAPI."
        : issues.length ? `Backend connection needs attention: ${issues.join(" · ")}` : "Backend responded, but no financial records were returned.");
    }
    loadPortfolioData().catch((error) => {
      if (!cancelled) {
        setApiState("error");
        setApiMessage(error instanceof Error ? error.message : "Unable to connect to the backend.");
      }
    });
    return () => { cancelled = true; };
  }, []);

  return (
    <main className="min-h-screen bg-[#061019] text-slate-100">
      <div className="flex min-h-screen">
        <aside className="hidden w-64 shrink-0 border-r border-white/10 bg-[#091520] p-5 lg:flex lg:flex-col">
          <div className="mb-12 flex items-center gap-3"><div className="flex h-10 w-10 items-center justify-center rounded-xl bg-emerald-400/15 text-xl text-emerald-300">◈</div><div><h1 className="text-lg font-bold tracking-wide">FinSight<span className="text-emerald-400"> AI</span></h1><p className="text-[10px] uppercase tracking-[3px] text-slate-500">Financial intelligence</p></div></div>
          <p className="mb-4 text-[10px] font-semibold uppercase tracking-[2px] text-slate-500">Workspace</p>
          <nav className="space-y-2">{navItems.map((item) => <button key={item.label} onClick={() => setActive(item.label)} className={`flex w-full items-center gap-3 rounded-xl px-4 py-3 text-left text-sm transition ${active === item.label ? "border border-emerald-400/20 bg-emerald-400/10 text-emerald-300" : "text-slate-400 hover:bg-white/5 hover:text-white"}`}><span className="text-lg">{item.icon}</span>{item.label}</button>)}</nav>
          <div className="mt-auto rounded-2xl border border-emerald-400/20 bg-gradient-to-br from-emerald-400/10 to-cyan-500/5 p-4"><div className="mb-3 text-2xl text-emerald-300">✧</div><p className="text-sm font-semibold">Financial intelligence</p><p className="mt-2 text-xs leading-5 text-slate-400">Turn your financial spreadsheets into meaningful business insights.</p><button onClick={() => setActive("Upload Data")} className="mt-4 w-full rounded-lg border border-emerald-400/30 py-2 text-xs text-emerald-300 hover:bg-emerald-400/10">Upload financial data</button></div>
        </aside>

        <section className="min-w-0 flex-1 p-5 md:p-8">
          <header className="mb-8 flex flex-wrap items-center justify-between gap-4">
            <div><p className="text-xs text-emerald-400">FINANCIAL WORKSPACE / 2026</p><h2 className="mt-2 text-2xl font-bold md:text-3xl">{active}</h2><p className="mt-1 text-sm text-slate-400">{active === "Upload Data" || active === "Data Quality" ? "Import and inspect your financial workbook." : active === "Forecasting" ? "Analyst base-case forecast estimates, not official company guidance." : active === "Scenario Planning" ? "Illustrative analyst scenarios, not official company guidance." : "Your financial performance at a glance."}</p></div>
            <div className="flex items-center gap-3"><span className="rounded-lg border border-white/10 bg-white/5 px-3 py-2 text-xs text-slate-300">INR ₹</span><button onClick={() => setActive("Upload Data")} className="rounded-xl bg-emerald-400 px-4 py-2.5 text-sm font-semibold text-[#061019] hover:bg-emerald-300">＋ Upload data</button><div className="flex h-10 w-10 items-center justify-center rounded-full border border-white/10 bg-white/5">P</div></div>
          </header>

          <div role="status" className={`mb-6 rounded-xl border px-4 py-3 text-xs ${
            apiState === "connected" ? "border-emerald-400/20 bg-emerald-400/5 text-emerald-200" :
            apiState === "error" ? "border-red-400/20 bg-red-400/5 text-red-200" :
            apiState === "partial" ? "border-amber-400/20 bg-amber-400/5 text-amber-200" :
            "border-white/10 bg-white/[0.03] text-slate-300"
          }`}>
            <span className="font-semibold">FP&A data connection: </span>{apiMessage}
          </div>

          {active === "Upload Data" || active === "Data Quality" ? <UploadWorkspace
            workbookData={workbookData}
            onWorkbookLoaded={setWorkbookData}
            onSheetChange={(sheetName) => setWorkbookData((current) => current ? { ...current, activeSheet: sheetName } : current)}
          /> : active === "Financial Analysis" ? (
            <FinancialAnalysisWorkspace workbookData={workbookData} />
          ) : active === "Forecasting" ? (
            <ForecastingWorkspace workbookData={workbookData} forecastData={forecastData} onForecastLoaded={setForecastData} onNavigate={setActive} />
          ) : active === "Scenario Planning" ? (
            <ScenarioPlanningWorkspace scenarioData={scenarioData} forecastData={forecastData} onScenarioLoaded={setScenarioData} />
          ) : active === "Reports & Exports" ? (
            <ReportsExportsWorkspace workbookData={workbookData} forecastData={forecastData} scenarioData={scenarioData} />
          ) : active === "AI Analyst" ? (
            <AIAnalystWorkspace />
          ) : (
            <DashboardWorkspace workbookData={workbookData} onNavigate={setActive} />
          )}
          <footer className="mt-8 flex flex-wrap justify-between gap-3 border-t border-white/[0.08] pt-5 text-[10px] text-slate-500"><span>FinSight AI · Financial Intelligence Platform</span><span>Independent portfolio prototype · Dashboard KPIs are calculated from uploaded workbook data</span></footer>
        </section>
      </div>
    </main>
  );
}

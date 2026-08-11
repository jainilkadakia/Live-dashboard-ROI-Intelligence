"use client";

import { useMemo, useState, type ChangeEvent } from "react";
import * as XLSX from "xlsx";

const scenarioNames = ["Downside", "Base", "Upside"] as const;
type ScenarioName = (typeof scenarioNames)[number];
type SelectedScenario = ScenarioName | "Custom";

type RoiAssumptions = {
  matureMonthlyRevenue: number;
  month1Revenue: number;
  monthlyRevenueGrowth: number;
  initialInvestment: number;
  cogsPercent: number;
  packagingPercent: number;
  localMarketingPercent: number;
  royaltyPercent: number;
  payroll: number;
  rent: number;
  utilities: number;
  repairsMaintenance: number;
  adminMisc: number;
};

type MonthlyResult = {
  month: number;
  revenue: number;
  cogs: number;
  packaging: number;
  localMarketing: number;
  royalty: number;
  otherVariableCosts: number;
  variableCosts: number;
  fixedCosts: number;
  ebitda: number;
  ebitdaMargin: number;
  cumulativeCash: number;
};

type BrandConfig = {
  category: string;
  dataStatus: "Illustrative Model" | "Demo data";
  presets: Record<ScenarioName, RoiAssumptions>;
  scenarioChangesRevenueOnly?: boolean;
};

const freshBrewAssumptions = {
  matureMonthlyRevenue: 8.0,
  month1Revenue: 4.8,
  monthlyRevenueGrowth: 0.10,
  initialInvestment: 20.0,

  cogsPercent: 0.32,
  packagingPercent: 0.05,
  localMarketingPercent: 0.03,
  royaltyPercent: 0.06,

  payroll: 1.25,
  rent: 0.90,
  utilities: 0.25,
  repairsMaintenance: 0.08,
  adminMisc: 0.20,
} satisfies RoiAssumptions;

const freshBrewScenarios = {
  downside: 6.0,
  base: 8.0,
  upside: 10.0,
} as const;

const freshBrewScenarioRevenueByName: Record<ScenarioName, number> = {
  Downside: freshBrewScenarios.downside,
  Base: freshBrewScenarios.base,
  Upside: freshBrewScenarios.upside,
};

function createFreshBrewPreset(scenario: ScenarioName): RoiAssumptions {
  return {
    ...freshBrewAssumptions,
    matureMonthlyRevenue: freshBrewScenarioRevenueByName[scenario],
  };
}

function createDemoAssumptions({
  matureMonthlyRevenue,
  initialInvestment,
  cogsPercent,
  rent,
  royaltyPercent,
  packagingPercent,
  localMarketingPercent,
  payroll,
  utilities,
  repairsMaintenance,
  adminMisc,
}: Omit<RoiAssumptions, "month1Revenue" | "monthlyRevenueGrowth">): RoiAssumptions {
  return {
    matureMonthlyRevenue,
    month1Revenue: matureMonthlyRevenue * 0.6,
    monthlyRevenueGrowth: 0.10,
    initialInvestment,
    cogsPercent,
    packagingPercent,
    localMarketingPercent,
    royaltyPercent,
    payroll,
    rent,
    utilities,
    repairsMaintenance,
    adminMisc,
  };
}

const brandConfigs = {
  "FreshBrew QSR": {
    category: "QSR coffee franchise",
    dataStatus: "Illustrative Model",
    scenarioChangesRevenueOnly: true,
    presets: {
      Downside: createFreshBrewPreset("Downside"),
      Base: createFreshBrewPreset("Base"),
      Upside: createFreshBrewPreset("Upside"),
    },
  },
  "UrbanFit Gym": {
    category: "Boutique fitness",
    dataStatus: "Demo data",
    scenarioChangesRevenueOnly: false,
    presets: {
      Downside: createDemoAssumptions({ matureMonthlyRevenue: 8, initialInvestment: 34, cogsPercent: 0.30, rent: 1.4, royaltyPercent: 0.07, packagingPercent: 0.02, localMarketingPercent: 0.04, payroll: 1.8, utilities: 0.35, repairsMaintenance: 0.18, adminMisc: 0.16 }),
      Base: createDemoAssumptions({ matureMonthlyRevenue: 11, initialInvestment: 32, cogsPercent: 0.26, rent: 1.3, royaltyPercent: 0.065, packagingPercent: 0.02, localMarketingPercent: 0.04, payroll: 1.8, utilities: 0.35, repairsMaintenance: 0.18, adminMisc: 0.16 }),
      Upside: createDemoAssumptions({ matureMonthlyRevenue: 13.5, initialInvestment: 31, cogsPercent: 0.24, rent: 1.2, royaltyPercent: 0.06, packagingPercent: 0.02, localMarketingPercent: 0.04, payroll: 1.8, utilities: 0.35, repairsMaintenance: 0.18, adminMisc: 0.16 }),
    },
  },
  "VoltCare EV Service": {
    category: "EV service center",
    dataStatus: "Demo data",
    scenarioChangesRevenueOnly: false,
    presets: {
      Downside: createDemoAssumptions({ matureMonthlyRevenue: 9, initialInvestment: 38, cogsPercent: 0.42, rent: 1.2, royaltyPercent: 0.06, packagingPercent: 0.025, localMarketingPercent: 0.035, payroll: 1.6, utilities: 0.45, repairsMaintenance: 0.22, adminMisc: 0.18 }),
      Base: createDemoAssumptions({ matureMonthlyRevenue: 12.5, initialInvestment: 36, cogsPercent: 0.38, rent: 1.1, royaltyPercent: 0.05, packagingPercent: 0.025, localMarketingPercent: 0.035, payroll: 1.6, utilities: 0.45, repairsMaintenance: 0.22, adminMisc: 0.18 }),
      Upside: createDemoAssumptions({ matureMonthlyRevenue: 14, initialInvestment: 35, cogsPercent: 0.35, rent: 1, royaltyPercent: 0.045, packagingPercent: 0.025, localMarketingPercent: 0.035, payroll: 1.6, utilities: 0.45, repairsMaintenance: 0.22, adminMisc: 0.18 }),
    },
  },
  "StyleNest Fashion": {
    category: "Fashion retail",
    dataStatus: "Demo data",
    scenarioChangesRevenueOnly: false,
    presets: {
      Downside: createDemoAssumptions({ matureMonthlyRevenue: 6.5, initialInvestment: 19, cogsPercent: 0.46, rent: 1.1, royaltyPercent: 0.065, packagingPercent: 0.04, localMarketingPercent: 0.035, payroll: 1.1, utilities: 0.2, repairsMaintenance: 0.08, adminMisc: 0.12 }),
      Base: createDemoAssumptions({ matureMonthlyRevenue: 9, initialInvestment: 18, cogsPercent: 0.42, rent: 1, royaltyPercent: 0.055, packagingPercent: 0.04, localMarketingPercent: 0.035, payroll: 1.1, utilities: 0.2, repairsMaintenance: 0.08, adminMisc: 0.12 }),
      Upside: createDemoAssumptions({ matureMonthlyRevenue: 12, initialInvestment: 17, cogsPercent: 0.39, rent: 0.9, royaltyPercent: 0.05, packagingPercent: 0.04, localMarketingPercent: 0.035, payroll: 1.1, utilities: 0.2, repairsMaintenance: 0.08, adminMisc: 0.12 }),
    },
  },
} satisfies Record<string, BrandConfig>;

type BrandName = keyof typeof brandConfigs;

const brandNames = Object.keys(brandConfigs) as BrandName[];
const defaultBrandName: BrandName = "FreshBrew QSR";
const moneyFormat = '₹#,##0.00"L";(₹#,##0.00"L")';
const percentFormat = "0.0%;(0.0%)";

function normalizeDisplayValue(value: number) {
  return Math.abs(value) < 0.005 ? 0 : value;
}

const formatLakh = (value: number) => {
  const normalized = normalizeDisplayValue(value);
  const formatted = `₹${Math.abs(normalized).toFixed(2)}L`;
  return normalized < 0 ? `(${formatted})` : formatted;
};

const formatPct = (value: number) => {
  const normalized = normalizeDisplayValue(value);
  const formatted = `${(Math.abs(normalized) * 100).toFixed(1)}%`;
  return normalized < 0 ? `(${formatted})` : formatted;
};

function formatPayback(paybackMonth: number | null) {
  return paybackMonth === null ? "No payback" : `${paybackMonth} months`;
}

function calculateRoi(assumptions: RoiAssumptions) {
  const variableRate = assumptions.cogsPercent + assumptions.packagingPercent + assumptions.localMarketingPercent + assumptions.royaltyPercent;
  const otherVariableRate = assumptions.packagingPercent + assumptions.localMarketingPercent + assumptions.royaltyPercent;
  const fixedCosts = assumptions.payroll + assumptions.rent + assumptions.utilities + assumptions.repairsMaintenance + assumptions.adminMisc;
  const monthlyRevenue = (month: number) => Math.min(
    assumptions.month1Revenue * Math.pow(1 + assumptions.monthlyRevenueGrowth, month - 1),
    assumptions.matureMonthlyRevenue,
  );

  let cumulativeCash = -assumptions.initialInvestment;
  let paybackMonth: number | null = cumulativeCash >= 0 ? 0 : null;
  const monthly: MonthlyResult[] = [];

  for (let month = 1; month <= 36; month += 1) {
    const revenue = monthlyRevenue(month);
    const cogs = revenue * assumptions.cogsPercent;
    const packaging = revenue * assumptions.packagingPercent;
    const localMarketing = revenue * assumptions.localMarketingPercent;
    const royalty = revenue * assumptions.royaltyPercent;
    const otherVariableCosts = packaging + localMarketing + royalty;
    const variableCosts = cogs + otherVariableCosts;
    const ebitda = revenue - variableCosts - fixedCosts;
    const ebitdaMargin = revenue > 0 ? ebitda / revenue : 0;

    cumulativeCash += ebitda;
    if (paybackMonth === null && cumulativeCash >= 0) paybackMonth = month;

    monthly.push({
      month,
      revenue,
      cogs,
      packaging,
      localMarketing,
      royalty,
      otherVariableCosts,
      variableCosts,
      fixedCosts,
      ebitda,
      ebitdaMargin,
      cumulativeCash,
    });
  }

  if (paybackMonth === null) {
    let projectedCumulativeCash = cumulativeCash;

    for (let month = 37; month <= 240; month += 1) {
      const revenue = monthlyRevenue(month);
      const ebitda = revenue * (1 - variableRate) - fixedCosts;
      projectedCumulativeCash += ebitda;

      if (projectedCumulativeCash >= 0) {
        paybackMonth = month;
        break;
      }

      if (ebitda <= 0 && revenue >= assumptions.matureMonthlyRevenue) break;
    }
  }

  const yearOneMonthly = monthly.slice(0, 12);
  const yearOneRevenue = yearOneMonthly.reduce((sum, item) => sum + item.revenue, 0);
  const yearOneEbitda = yearOneMonthly.reduce((sum, item) => sum + item.ebitda, 0);
  const yearOneEbitdaMargin = yearOneRevenue > 0 ? yearOneEbitda / yearOneRevenue : 0;
  const threeYearOperatingCash = monthly.reduce((sum, item) => sum + item.ebitda, 0);
  const threeYearNetCash = threeYearOperatingCash - assumptions.initialInvestment;
  const threeYearCashROI = assumptions.initialInvestment > 0 ? threeYearNetCash / assumptions.initialInvestment : 0;
  const matureRevenue = assumptions.matureMonthlyRevenue;
  const matureCogs = matureRevenue * assumptions.cogsPercent;
  const matureOtherVariableCosts = matureRevenue * otherVariableRate;
  const matureEbitda = matureRevenue - matureCogs - matureOtherVariableCosts - fixedCosts;
  const matureEbitdaMargin = matureRevenue > 0 ? matureEbitda / matureRevenue : 0;
  const cashCurve = [
    { month: 0, cumulativeCash: -assumptions.initialInvestment },
    ...monthly.map((item) => ({ month: item.month, cumulativeCash: item.cumulativeCash })),
  ];

  return {
    assumptions,
    variableRate,
    otherVariableRate,
    fixedCosts,
    monthly,
    yearOneMonthly,
    yearOneRevenue,
    yearOneEbitda,
    yearOneEbitdaMargin,
    cashCurve,
    paybackMonth,
    threeYearOperatingCash,
    threeYearNetCash,
    threeYearCashROI,
    matureMonthlyEbitda: matureEbitda,
    maturePnl: {
      revenue: matureRevenue,
      cogs: matureCogs,
      otherVariableCosts: matureOtherVariableCosts,
      fixedOperatingCosts: fixedCosts,
      ebitda: matureEbitda,
      ebitdaMargin: matureEbitdaMargin,
    },
  };
}

function createSheet(rows: (string | number | null)[][], widths: number[]) {
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet["!cols"] = widths.map((wch) => ({ wch }));
  return sheet;
}

function formatCells(sheet: XLSX.WorkSheet, cells: string[], format: string) {
  cells.forEach((cellAddress) => {
    const cell = sheet[cellAddress];
    if (cell) cell.z = format;
  });
}

function createRoiWorkbook(assumptions: RoiAssumptions, scenario: SelectedScenario, result: ReturnType<typeof calculateRoi>, brandName: BrandName, brand: BrandConfig) {
  const workbook = XLSX.utils.book_new();

  const executiveSummary = createSheet([
    ["Metric", "Value"],
    ["Selected brand", brandName],
    ["Category", brand.category],
    ["Data status", brand.dataStatus],
    ["Selected scenario", scenario],
    ["Initial investment", assumptions.initialInvestment],
    ["Year 1 revenue", result.yearOneRevenue],
    ["Year 1 EBITDA", result.yearOneEbitda],
    ["Year 1 EBITDA margin", result.yearOneEbitdaMargin],
    ["Ramp-aware payback", result.paybackMonth ?? "No payback"],
    ["Three-year net cash", result.threeYearNetCash],
    ["Three-year cash ROI", result.threeYearCashROI],
    ["Mature monthly EBITDA", result.matureMonthlyEbitda],
    ["Mature EBITDA margin", result.maturePnl.ebitdaMargin],
  ], [30, 24]);
  formatCells(executiveSummary, ["B6", "B7", "B8", "B11", "B13"], moneyFormat);
  formatCells(executiveSummary, ["B9", "B12", "B14"], percentFormat);
  if (typeof executiveSummary.B10?.v === "number") formatCells(executiveSummary, ["B10"], '0 "months"');

  const assumptionsSheet = createSheet([
    ["Assumption", "Value"],
    ["Mature monthly revenue", assumptions.matureMonthlyRevenue],
    ["Month 1 revenue", assumptions.month1Revenue],
    ["Monthly revenue growth", assumptions.monthlyRevenueGrowth],
    ["Initial outlet investment", assumptions.initialInvestment],
    ["COGS percentage", assumptions.cogsPercent],
    ["Packaging percentage", assumptions.packagingPercent],
    ["Local marketing percentage", assumptions.localMarketingPercent],
    ["Franchise royalty", assumptions.royaltyPercent],
    ["Payroll", assumptions.payroll],
    ["Monthly rent", assumptions.rent],
    ["Utilities", assumptions.utilities],
    ["Repairs & maintenance", assumptions.repairsMaintenance],
    ["Admin/misc", assumptions.adminMisc],
  ], [32, 18]);
  formatCells(assumptionsSheet, ["B2", "B3", "B5", "B10", "B11", "B12", "B13", "B14"], moneyFormat);
  formatCells(assumptionsSheet, ["B4", "B6", "B7", "B8", "B9"], percentFormat);

  const yearOneMonthly = createSheet([
    ["Month", "Revenue", "COGS", "Packaging", "Local marketing", "Franchise royalty", "Variable costs", "Fixed costs", "EBITDA", "EBITDA margin", "Cumulative cash"],
    ...result.yearOneMonthly.map((month) => [month.month, month.revenue, month.cogs, month.packaging, month.localMarketing, month.royalty, month.variableCosts, month.fixedCosts, month.ebitda, month.ebitdaMargin, month.cumulativeCash]),
  ], [10, 14, 14, 14, 18, 18, 16, 14, 14, 16, 18]);
  for (let row = 2; row <= 13; row += 1) {
    formatCells(yearOneMonthly, [`B${row}`, `C${row}`, `D${row}`, `E${row}`, `F${row}`, `G${row}`, `H${row}`, `I${row}`, `K${row}`], moneyFormat);
    formatCells(yearOneMonthly, [`J${row}`], percentFormat);
  }

  const cashFlow = createSheet([
    ["Month", "Revenue", "EBITDA", "Cumulative cash balance"],
    [0, null, null, -assumptions.initialInvestment],
    ...result.monthly.map((month) => [month.month, month.revenue, month.ebitda, month.cumulativeCash]),
  ], [10, 14, 14, 24]);
  for (let row = 2; row <= 38; row += 1) formatCells(cashFlow, [`B${row}`, `C${row}`, `D${row}`], moneyFormat);

  const maturePnl = createSheet([
    ["Line item", "Amount", "Margin / rate"],
    ["Revenue", result.maturePnl.revenue, 1],
    ["COGS", -result.maturePnl.cogs, assumptions.cogsPercent],
    ["Other variable costs", -result.maturePnl.otherVariableCosts, result.otherVariableRate],
    ["Fixed operating costs", -result.maturePnl.fixedOperatingCosts, result.maturePnl.revenue > 0 ? result.maturePnl.fixedOperatingCosts / result.maturePnl.revenue : 0],
    ["EBITDA", result.maturePnl.ebitda, result.maturePnl.ebitdaMargin],
  ], [26, 16, 16]);
  formatCells(maturePnl, ["B2", "B3", "B4", "B5", "B6"], moneyFormat);
  formatCells(maturePnl, ["C2", "C3", "C4", "C5", "C6"], percentFormat);

  XLSX.utils.book_append_sheet(workbook, executiveSummary, "Executive Summary");
  XLSX.utils.book_append_sheet(workbook, assumptionsSheet, "Assumptions");
  XLSX.utils.book_append_sheet(workbook, yearOneMonthly, "Year 1 Monthly");
  XLSX.utils.book_append_sheet(workbook, cashFlow, "36-Month Cash Flow");
  XLSX.utils.book_append_sheet(workbook, maturePnl, "Mature P&L");

  return workbook;
}

function sanitizeFilenamePart(value: string) {
  return value.trim().replace(/[^a-z0-9_-]+/gi, "_").replace(/^_+|_+$/g, "") || "Model";
}

function getInitials(name: string) {
  return name.split(/\s+/).map((word) => word[0]).join("").slice(0, 2).toUpperCase();
}

function Metric({ label, value, helper, tone = "blue" }: { label: string; value: string; helper: string; tone?: "blue" | "green" | "amber" | "red" }) {
  return (
    <article className={`metric-card tone-${tone}`}>
      <div className="metric-label">{label}</div>
      <div className="metric-value">{value}</div>
      <div className="metric-helper">{helper}</div>
    </article>
  );
}

function Slider({ label, value, min, max, step, suffix, onChange }: { label: string; value: number; min: number; max: number; step: number; suffix: string; onChange: (value: number) => void }) {
  return (
    <label className="slider-field">
      <span><b>{label}</b><output>{suffix === "₹L" ? `₹${value.toFixed(1)}L` : `${value.toFixed(step < 1 ? 1 : 0)}${suffix}`}</output></span>
      <input aria-label={label} type="range" min={min} max={max} step={step} value={value} onChange={(event) => onChange(Number(event.target.value))} />
      <small>{min}{suffix === "₹L" ? "L" : suffix}<i />{max}{suffix === "₹L" ? "L" : suffix}</small>
    </label>
  );
}

export default function Home() {
  const [selectedBrandName, setSelectedBrandName] = useState<BrandName>(defaultBrandName);
  const [assumptions, setAssumptions] = useState<RoiAssumptions>(brandConfigs[defaultBrandName].presets.Base);
  const [scenario, setScenario] = useState<SelectedScenario>("Base");
  const [exportError, setExportError] = useState<string | null>(null);
  const selectedBrand = brandConfigs[selectedBrandName];
  const result = useMemo(() => calculateRoi(assumptions), [assumptions]);
  const maxAbsCash = Math.max(...result.cashCurve.map((item) => Math.abs(item.cumulativeCash)), 1);
  const points = result.cashCurve.map((item, index) => `${(index / 36) * 100},${50 - (item.cumulativeCash / maxAbsCash) * 42}`).join(" ");
  const isDemoBrand = selectedBrand.dataStatus === "Demo data";
  const hasPositiveMatureEbitda = result.matureMonthlyEbitda >= 0;
  const hasPositiveThreeYearCash = result.threeYearNetCash >= 0;
  const paybackInsideCurve = result.paybackMonth !== null && result.paybackMonth <= 36;

  function applyPreset(name: ScenarioName) {
    setScenario(name);
    setAssumptions((current) => selectedBrand.scenarioChangesRevenueOnly
      ? { ...current, matureMonthlyRevenue: selectedBrand.presets[name].matureMonthlyRevenue }
      : selectedBrand.presets[name]);
    setExportError(null);
  }

  function selectBrand(event: ChangeEvent<HTMLSelectElement>) {
    const nextBrandName = event.target.value as BrandName;
    setSelectedBrandName(nextBrandName);
    setScenario("Base");
    setAssumptions(brandConfigs[nextBrandName].presets.Base);
    setExportError(null);
  }

  function update(key: keyof RoiAssumptions, value: number) {
    setScenario("Custom");
    setAssumptions((current) => ({ ...current, [key]: value }));
  }

  function exportExcel() {
    try {
      setExportError(null);
      const workbook = createRoiWorkbook(assumptions, scenario, result, selectedBrandName, selectedBrand);
      const workbookData = XLSX.write(workbook, { bookType: "xlsx", type: "array" });
      const blob = new Blob([workbookData], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      if (blob.size === 0) throw new Error("Generated workbook is empty");

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = `${sanitizeFilenamePart(selectedBrandName)}_ROI_Model_${sanitizeFilenamePart(scenario)}.xlsx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
    } catch {
      setExportError("Excel export failed. Please retry.");
    }
  }

  return (
    <main className="app-shell">
      <section className="workspace">
        <header className="topbar">
          <div className="brand-mark"><span>S</span><div><strong>Scale100x</strong><small>Franchise OS</small></div></div>
          <div className="brand-context">
            <label className="brand-select-label" htmlFor="active-brand">ACTIVE BRAND</label>
            <div className="brand-selector-row">
              <select id="active-brand" className="brand-select" value={selectedBrandName} onChange={selectBrand} aria-describedby="brand-data-status">
                {brandNames.map((name) => (
                  <option key={name} value={name}>{name}{brandConfigs[name].dataStatus === "Demo data" ? " (Demo data)" : ""}</option>
                ))}
              </select>
              <span id="brand-data-status" className={`data-pill ${isDemoBrand ? "demo" : ""}`}>{selectedBrand.category}{isDemoBrand ? " • Demo data" : ""}</span>
            </div>
          </div>
          <div className="topbar-actions">
            <button className="ghost-button" onClick={exportExcel}>Export Excel</button>
            {exportError && <span className="export-error" role="alert">{exportError}</span>}
          </div>
          <div className="avatar">{getInitials(selectedBrandName)}</div>
        </header>

        <div className="content" id="overview">
          <div className="page-heading">
            <div><p className="eyebrow">AI FRANCHISE MODEL & ROI ENGINE</p><h1>ROI Intelligence</h1><p>Stress-test {selectedBrand.category.toLowerCase()} unit economics before approving a franchise location.</p></div>
            <div className="scenario-control" id="sensitivity">
              {scenarioNames.map((name) => <button key={name} className={scenario === name ? "selected" : ""} onClick={() => applyPreset(name)}>{name}</button>)}
              {scenario === "Custom" && <button className="selected">Custom</button>}
            </div>
          </div>

          <div className="model-notice"><span>{selectedBrand.dataStatus}</span> {selectedBrandName} {isDemoBrand ? "uses demo assumptions only" : "uses illustrative assumptions only"}. Validate all assumptions before investment approval.</div>

          <section className="metrics" aria-label="Key ROI metrics">
            <Metric label="Year 1 Revenue" value={formatLakh(result.yearOneRevenue)} helper={`${formatLakh(assumptions.matureMonthlyRevenue)} mature monthly run-rate`} />
            <Metric label="Year 1 EBITDA" value={formatLakh(result.yearOneEbitda)} helper={`${formatPct(result.yearOneEbitdaMargin)} Year 1 EBITDA margin`} tone={result.yearOneEbitda > 0 ? "green" : "red"} />
            <Metric label="Ramp-Aware Cash Payback" value={formatPayback(result.paybackMonth)} helper="Uses compounded revenue ramp" tone={result.paybackMonth !== null && result.paybackMonth <= 18 ? "green" : "amber"} />
            <Metric label="Three-Year Cash ROI" value={formatPct(result.threeYearCashROI)} helper={`${formatLakh(result.threeYearNetCash)} three-year net cash`} tone={hasPositiveThreeYearCash ? "blue" : "red"} />
          </section>

          <div className="primary-grid">
            <section className="panel assumptions-panel" id="assumptions">
              <div className="panel-heading"><div><p className="eyebrow">LIVE MODEL</p><h2>Assumption controls</h2></div></div>
              <div className="slider-stack">
                <Slider label="Mature monthly revenue" value={assumptions.matureMonthlyRevenue} min={4} max={16} step={0.5} suffix="₹L" onChange={(value) => update("matureMonthlyRevenue", value)} />
                <Slider label="Initial outlet investment" value={assumptions.initialInvestment} min={10} max={45} step={1} suffix="₹L" onChange={(value) => update("initialInvestment", value)} />
                <Slider label="COGS" value={assumptions.cogsPercent * 100} min={15} max={55} step={1} suffix="%" onChange={(value) => update("cogsPercent", value / 100)} />
                <Slider label="Monthly rent" value={assumptions.rent} min={0.4} max={2.5} step={0.1} suffix="₹L" onChange={(value) => update("rent", value)} />
                <Slider label="Franchise royalty" value={assumptions.royaltyPercent * 100} min={0} max={12} step={0.5} suffix="%" onChange={(value) => update("royaltyPercent", value / 100)} />
              </div>
              <div className="formula-note"><span>Formula</span> EBITDA = Revenue - variable costs - {formatLakh(result.fixedCosts)} fixed monthly costs</div>
            </section>

            <section className="panel curve-panel">
              <div className="panel-heading"><div><p className="eyebrow">36-MONTH VIEW</p><h2>Cumulative cash curve</h2></div><span className={hasPositiveThreeYearCash ? "pill success" : "pill risk"}>{hasPositiveThreeYearCash ? "Investable range" : "Economics fail"}</span></div>
              <div className="chart-wrap" role="img" aria-label="Cumulative cash flow over 36 months">
                <div className="chart-axis"><span>{formatLakh(maxAbsCash)}</span><span>₹0</span><span>{formatLakh(-maxAbsCash)}</span></div>
                <svg viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
                  <line x1="0" y1="50" x2="100" y2="50" className="zero-line" />
                  <polyline points={points} className={hasPositiveThreeYearCash ? "cash-line" : "cash-line risk"} />
                </svg>
                <div className="chart-months"><span>M0</span><span>M12</span><span>M24</span><span>M36</span></div>
                {paybackInsideCurve && <div className="payback-marker" style={{ left: `${((result.paybackMonth ?? 0) / 36) * 100}%` }}><i /><span>Payback M{result.paybackMonth}</span></div>}
              </div>
              <div className="chart-summary"><div><small>STARTING CASH</small><strong>{formatLakh(-assumptions.initialInvestment)}</strong></div><div><small>MONTH 36</small><strong>{formatLakh(result.threeYearNetCash)}</strong></div><div><small>MATURE EBITDA</small><strong>{formatLakh(result.matureMonthlyEbitda)}/mo</strong></div></div>
            </section>
          </div>

          <div className="secondary-grid">
            <section className="panel pnl-panel">
              <div className="panel-heading"><div><p className="eyebrow">UNIT ECONOMICS</p><h2>Mature month P&amp;L</h2></div><span className="mono">₹ LAKH</span></div>
              <div className="pnl-row"><span>Revenue</span><b>{formatLakh(result.maturePnl.revenue)}</b><i className="bar blue" style={{ width: "100%" }} /></div>
              <div className="pnl-row"><span>COGS</span><b>{formatLakh(-result.maturePnl.cogs)}</b><i className="bar amber" style={{ width: `${assumptions.cogsPercent * 100}%` }} /></div>
              <div className="pnl-row"><span>Other variable costs</span><b>{formatLakh(-result.maturePnl.otherVariableCosts)}</b><i className="bar amber" style={{ width: `${result.otherVariableRate * 100}%` }} /></div>
              <div className="pnl-row"><span>Fixed operating costs</span><b>{formatLakh(-result.maturePnl.fixedOperatingCosts)}</b><i className="bar amber" style={{ width: `${Math.min(100, result.maturePnl.fixedOperatingCosts / result.maturePnl.revenue * 100)}%` }} /></div>
              <div className="pnl-row total"><span>EBITDA</span><b>{formatLakh(result.maturePnl.ebitda)}</b><i className={`bar ${hasPositiveMatureEbitda ? "green" : "red"}`} style={{ width: `${Math.min(100, Math.abs(result.maturePnl.ebitdaMargin * 100))}%` }} /></div>
            </section>

            <section className="panel insights-panel" id="insights">
              <div className="panel-heading"><div><p className="eyebrow">AI-GENERATED • REVIEW REQUIRED</p><h2>Decision intelligence</h2></div><span className="ai-badge">AI</span></div>
              <article className="insight opportunity"><span>OPPORTUNITY</span><p>{result.paybackMonth !== null ? `The outlet crosses cash payback in Month ${result.paybackMonth}${result.paybackMonth <= 36 ? "." : ", beyond the 36-month cash curve."}` : "The outlet does not recover the initial investment under the current assumptions."}</p></article>
              <article className="insight risk"><span>RISK</span><p>Month 1 EBITDA is {formatLakh(result.monthly[0].ebitda)} because revenue ramps from {formatLakh(result.monthly[0].revenue)} before mature throughput.</p></article>
              <article className="insight benchmark"><span>MODEL INSIGHT</span><p>Mature EBITDA margin is {formatPct(result.maturePnl.ebitdaMargin)} with fixed operating costs of {formatLakh(result.fixedCosts)} per month.</p></article>
            </section>
          </div>

          <footer className="prototype-footer"><span>{selectedBrandName} ROI model • {selectedBrand.category}</span><span>Deterministic calculations + AI narrative layer</span><span>Last recalculated: live</span></footer>
        </div>
      </section>
    </main>
  );
}

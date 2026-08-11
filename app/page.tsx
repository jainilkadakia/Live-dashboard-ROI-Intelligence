"use client";

import { useMemo, useState } from "react";

type Inputs = {
  revenue: number;
  capex: number;
  cogs: number;
  rent: number;
  royalty: number;
};

const presets: Record<string, Inputs> = {
  Downside: { revenue: 6, capex: 20, cogs: 34, rent: 0.9, royalty: 6 },
  Base: { revenue: 8, capex: 20, cogs: 32, rent: 0.9, royalty: 6 },
  Upside: { revenue: 10, capex: 20, cogs: 31, rent: 0.9, royalty: 6 },
};

const ramp = [0.6, 0.7, 0.8, 0.9, 0.95, 1, 1, 1, 1, 1, 1, 1];
const formatLakh = (value: number) => `₹${value.toFixed(2)}L`;
const formatPct = (value: number) => `${(value * 100).toFixed(1)}%`;

function calculate(inputs: Inputs) {
  const variableRate = inputs.cogs / 100 + 0.05 + 0.03 + inputs.royalty / 100;
  const fixed = 1.25 + inputs.rent + 0.25 + 0.08 + 0.1;
  const monthly = ramp.map((factor, index) => {
    const revenue = inputs.revenue * factor;
    const ebitda = revenue * (1 - variableRate) - fixed;
    return { month: index + 1, revenue, ebitda };
  });
  const matureEbitda = inputs.revenue * (1 - variableRate) - fixed;
  const yearOneRevenue = monthly.reduce((sum, item) => sum + item.revenue, 0);
  const yearOneEbitda = monthly.reduce((sum, item) => sum + item.ebitda, 0);
  let cumulative = -inputs.capex;
  let payback: number | null = null;
  const cashCurve = [];
  for (let month = 0; month <= 36; month += 1) {
    if (month > 0) cumulative += month <= 12 ? monthly[month - 1].ebitda : matureEbitda;
    cashCurve.push({ month, cumulative });
    if (payback === null && cumulative >= 0) payback = month;
  }
  const threeYearCash = cashCurve[36].cumulative;
  const roi3Year = inputs.capex > 0 ? threeYearCash / inputs.capex : 0;
  return { variableRate, fixed, monthly, matureEbitda, yearOneRevenue, yearOneEbitda, payback, cashCurve, threeYearCash, roi3Year };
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
  const [inputs, setInputs] = useState<Inputs>(presets.Base);
  const [scenario, setScenario] = useState("Base");
  const [showAssumptions, setShowAssumptions] = useState(true);
  const result = useMemo(() => calculate(inputs), [inputs]);
  const maxAbsCash = Math.max(...result.cashCurve.map((item) => Math.abs(item.cumulative)), 1);
  const points = result.cashCurve.map((item, index) => `${(index / 36) * 100},${50 - (item.cumulative / maxAbsCash) * 42}`).join(" ");
  const profitable = result.matureEbitda > 0;

  function applyPreset(name: string) {
    setScenario(name);
    setInputs(presets[name]);
  }

  function update(key: keyof Inputs, value: number) {
    setScenario("Custom");
    setInputs((current) => ({ ...current, [key]: value }));
  }

  function exportAssumptions() {
    const payload = { brand: "FreshBrew QSR", scenario, assumptions: inputs, outputs: { yearOneRevenue: result.yearOneRevenue, yearOneEbitda: result.yearOneEbitda, paybackMonths: result.payback, threeYearCash: result.threeYearCash } };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "freshbrew-roi-assumptions.json";
    link.click();
    URL.revokeObjectURL(url);
  }

  return (
    <main className="app-shell">
      <aside className="sidebar">
        <div className="brand-mark"><span>S</span><div><strong>Scale100x</strong><small>Franchise OS</small></div></div>
        <nav aria-label="Primary navigation">
          <a href="#overview"><span>01</span>Command center</a>
          <a href="#assumptions"><span>02</span>Brand onboarding</a>
          <a className="active" href="#overview"><span>03</span>ROI engine</a>
          <a href="#insights"><span>04</span>AI insights</a>
          <a href="#sensitivity"><span>05</span>Sensitivity</a>
        </nav>
        <div className="sidebar-status">
          <span className="status-dot" /> Model synced
          <small>Illustrative data • v1.0</small>
        </div>
      </aside>

      <section className="workspace">
        <header className="topbar">
          <div><small>ACTIVE BRAND</small><strong>FreshBrew QSR <span>Base model</span></strong></div>
          <div className="automation-metric" aria-label="Automation split"><span>AI: 76%</span><i />Human: 24%</div>
          <button className="ghost-button" onClick={exportAssumptions}>Export assumptions</button>
          <div className="avatar">FB</div>
        </header>

        <div className="content" id="overview">
          <div className="page-heading">
            <div><p className="eyebrow">AI FRANCHISE MODEL & ROI ENGINE</p><h1>ROI Intelligence</h1><p>Stress-test unit economics before approving a franchise location.</p></div>
            <div className="scenario-control" id="sensitivity">
              {Object.keys(presets).map((name) => <button key={name} className={scenario === name ? "selected" : ""} onClick={() => applyPreset(name)}>{name}</button>)}
              {scenario === "Custom" && <button className="selected">Custom</button>}
            </div>
          </div>

          <div className="model-notice"><span>Illustrative model</span> FreshBrew and Scale100x commercial data were not supplied. Validate all assumptions before investment approval.</div>

          <section className="metrics" aria-label="Key ROI metrics">
            <Metric label="Year 1 revenue" value={formatLakh(result.yearOneRevenue)} helper={`${formatLakh(inputs.revenue)} mature monthly run-rate`} />
            <Metric label="Year 1 EBITDA" value={formatLakh(result.yearOneEbitda)} helper={`${formatPct(result.yearOneEbitda / result.yearOneRevenue)} EBITDA margin`} tone={result.yearOneEbitda > 0 ? "green" : "red"} />
            <Metric label="Cash payback" value={result.payback ? `${result.payback} months` : "No payback"} helper="Includes six-month revenue ramp" tone={result.payback && result.payback <= 18 ? "green" : "amber"} />
            <Metric label="3-year cash ROI" value={profitable ? formatPct(result.roi3Year) : "Negative"} helper={`${formatLakh(result.threeYearCash)} net of initial investment`} tone={profitable ? "blue" : "red"} />
          </section>

          <div className="primary-grid">
            <section className="panel assumptions-panel" id="assumptions">
              <div className="panel-heading"><div><p className="eyebrow">LIVE MODEL</p><h2>Assumption controls</h2></div><button className="text-button" onClick={() => setShowAssumptions((value) => !value)}>{showAssumptions ? "Collapse" : "Expand"}</button></div>
              {showAssumptions && <div className="slider-stack">
                <Slider label="Mature monthly revenue" value={inputs.revenue} min={4} max={14} step={0.5} suffix="₹L" onChange={(value) => update("revenue", value)} />
                <Slider label="Initial outlet investment" value={inputs.capex} min={10} max={40} step={1} suffix="₹L" onChange={(value) => update("capex", value)} />
                <Slider label="COGS" value={inputs.cogs} min={24} max={42} step={1} suffix="%" onChange={(value) => update("cogs", value)} />
                <Slider label="Monthly rent" value={inputs.rent} min={0.4} max={2} step={0.1} suffix="₹L" onChange={(value) => update("rent", value)} />
                <Slider label="Franchise royalty" value={inputs.royalty} min={0} max={12} step={0.5} suffix="%" onChange={(value) => update("royalty", value)} />
              </div>}
              <div className="formula-note"><span>Formula</span> EBITDA = Revenue − variable costs − ₹{result.fixed.toFixed(2)}L fixed monthly costs</div>
            </section>

            <section className="panel curve-panel">
              <div className="panel-heading"><div><p className="eyebrow">36-MONTH VIEW</p><h2>Cumulative cash curve</h2></div><span className={profitable ? "pill success" : "pill risk"}>{profitable ? "Investable range" : "Economics fail"}</span></div>
              <div className="chart-wrap" role="img" aria-label="Cumulative cash flow over 36 months">
                <div className="chart-axis"><span>{formatLakh(maxAbsCash)}</span><span>₹0</span><span>-{formatLakh(maxAbsCash)}</span></div>
                <svg viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
                  <line x1="0" y1="50" x2="100" y2="50" className="zero-line" />
                  <polyline points={points} className={profitable ? "cash-line" : "cash-line risk"} />
                </svg>
                <div className="chart-months"><span>M0</span><span>M12</span><span>M24</span><span>M36</span></div>
                {result.payback && <div className="payback-marker" style={{ left: `${(result.payback / 36) * 100}%` }}><i /><span>Payback M{result.payback}</span></div>}
              </div>
              <div className="chart-summary"><div><small>STARTING CASH</small><strong>-{formatLakh(inputs.capex)}</strong></div><div><small>MONTH 36</small><strong>{formatLakh(result.threeYearCash)}</strong></div><div><small>MATURE EBITDA</small><strong>{formatLakh(result.matureEbitda)}/mo</strong></div></div>
            </section>
          </div>

          <div className="secondary-grid">
            <section className="panel pnl-panel">
              <div className="panel-heading"><div><p className="eyebrow">UNIT ECONOMICS</p><h2>Mature month P&amp;L</h2></div><span className="mono">₹ LAKH</span></div>
              <div className="pnl-row"><span>Revenue</span><b>{formatLakh(inputs.revenue)}</b><i className="bar blue" style={{ width: "100%" }} /></div>
              <div className="pnl-row"><span>COGS</span><b>({formatLakh(inputs.revenue * inputs.cogs / 100)})</b><i className="bar amber" style={{ width: `${inputs.cogs}%` }} /></div>
              <div className="pnl-row"><span>Other variable costs</span><b>({formatLakh(inputs.revenue * (0.08 + inputs.royalty / 100))})</b><i className="bar amber" style={{ width: `${(0.08 + inputs.royalty / 100) * 100}%` }} /></div>
              <div className="pnl-row"><span>Fixed operating costs</span><b>({formatLakh(result.fixed)})</b><i className="bar amber" style={{ width: `${Math.min(100, result.fixed / inputs.revenue * 100)}%` }} /></div>
              <div className="pnl-row total"><span>EBITDA</span><b>{formatLakh(result.matureEbitda)}</b><i className={`bar ${profitable ? "green" : "red"}`} style={{ width: `${Math.min(100, Math.abs(result.matureEbitda / inputs.revenue * 100))}%` }} /></div>
            </section>

            <section className="panel insights-panel" id="insights">
              <div className="panel-heading"><div><p className="eyebrow">AI-GENERATED • REVIEW REQUIRED</p><h2>Decision intelligence</h2></div><span className="ai-badge">AI</span></div>
              <article className="insight opportunity"><span>OPPORTUNITY</span><p>{result.payback && result.payback <= 18 ? `The model crosses cash payback in Month ${result.payback}, inside an 18-month screening threshold.` : "The current assumptions do not meet an 18-month capital-recovery threshold."}</p></article>
              <article className="insight risk"><span>RISK</span><p>{inputs.rent / inputs.revenue > 0.12 ? `Rent is ${formatPct(inputs.rent / inputs.revenue)} of mature revenue. Negotiate occupancy cost or require stronger throughput evidence.` : `Month 1 EBITDA is ${formatLakh(result.monthly[0].ebitda)}; weak opening execution would extend payback materially.`}</p></article>
              <article className="insight benchmark"><span>BENCHMARK</span><p>At ₹8L revenue, the base case generates a 21.7% mature EBITDA margin. Treat this as an internal benchmark until source-backed peer data is loaded.</p></article>
            </section>
          </div>

          <footer className="prototype-footer"><span>FreshBrew ROI model • Candidate prototype</span><span>Deterministic calculations + AI narrative layer</span><span>Last recalculated: live</span></footer>
        </div>
      </section>
    </main>
  );
}

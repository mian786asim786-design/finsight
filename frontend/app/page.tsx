'use client';

import { useEffect, useMemo, useState } from 'react';
import {
  Area,
  AreaChart,
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  ComposedChart,
  Legend,
  Line,
  LineChart,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import {
  AlertTriangle,
  BarChart3,
  Brain,
  Building2,
  CheckCircle2,
  ChevronDown,
  Download,
  FileSpreadsheet,
  Gauge,
  LayoutDashboard,
  LineChart as LineIcon,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  Target,
  UploadCloud,
} from 'lucide-react';

type KPI = { label: string; value: number; delta: number; format: string; negative?: boolean; comment?: string };
type Department = {
  department: string;
  revenue: number;
  expenses: number;
  profit: number;
  margin: number;
  revenueShare: number;
  expenseShare: number;
  change: number;
  budget?: number;
  budgetVariance?: number;
  budgetVariancePct?: number;
  revenuePerHead?: number;
  profitPerHead?: number;
  risk?: string;
};
type Scorecard = { name: string; score: number; status: string; note: string };
type Risk = { risk: string; score: number; severity: string; reason: string; action: string };
type Decision = { priority: string; decision: string; impact: string; owner: string };
type Category = { category: string; amount: number; share: number; trend: string; view: string };
type Sensitivity = { scenario: string; revenueChange: string; expenseChange: string; projectedMargin: number; cashImpact: number };
type Report = {
  source: string;
  files: string[];
  businessHealth: { score: number; grade: string; status: string; color: string; summary: string };
  executiveNarrative: { currentPicture: string; futureOutlook: string; managementView: string };
  kpis: KPI[];
  scorecards: Scorecard[];
  departments: Department[];
  expenseBreakdown: { name: string; value: number }[];
  trend: any[];
  forecast: any[];
  categoryAnalysis: Category[];
  riskRadar: Risk[];
  decisionPlan: Decision[];
  sensitivity: Sensitivity[];
  recommendations: string[];
  bottomMetrics: { label: string; value: string; status: string }[];
  parseError?: string;
};

const API_URL = process.env.NEXT_PUBLIC_API_URL || 'http://127.0.0.1:8001';
const departments = ['All Departments', 'Sales & Marketing', 'Operations', 'Product Development', 'Technology', 'Finance', 'People', 'Administration'];
const reportTypes = ['Senior Finance Expert Report', 'Business Health Review', 'Profitability Deep Dive', 'Cash & Runway Forecast', 'Risk and Controls Report', 'Board Pack Summary'];
const COLORS = ['#2563eb', '#7c3aed', '#10b981', '#f59e0b', '#ec4899', '#14b8a6', '#0f766e', '#64748b'];

const navItems = [
  { name: 'Executive Dashboard', id: 'executive-dashboard', icon: LayoutDashboard },
  { name: 'Business Health', id: 'business-health', icon: Gauge },
  { name: 'Profitability', id: 'profitability', icon: BarChart3 },
  { name: 'Department Review', id: 'department-review', icon: Building2 },
  { name: 'Forecast', id: 'forecast', icon: LineIcon },
  { name: 'Risk Radar', id: 'risk-radar', icon: AlertTriangle },
  { name: 'Expert Advice', id: 'expert-advice', icon: Brain },
];

function formatValue(kpi: KPI) {
  if (kpi.format === 'money') return `$${Math.round(kpi.value).toLocaleString()}`;
  if (kpi.format === 'percent') return `${Number(kpi.value).toFixed(1)}%`;
  if (kpi.format === 'months') return `${Number(kpi.value).toFixed(1)} months`;
  return String(kpi.value);
}

function money(n: number | undefined) {
  return `$${Math.round(Number(n || 0)).toLocaleString()}`;
}

function shortMoney(n: number | undefined) {
  const value = Number(n || 0);
  if (Math.abs(value) >= 1000000) return `$${(value / 1000000).toFixed(1)}M`;
  if (Math.abs(value) >= 1000) return `$${Math.round(value / 1000)}K`;
  return `$${Math.round(value)}`;
}

function Card({ children, className = '', id }: { children: React.ReactNode; className?: string; id?: string }) {
  return <div id={id} className={`card ${className}`}>{children}</div>;
}

function Field({ label, children }: { label: string; children: React.ReactNode }) {
  return (
    <label className="field">
      <span>{label}</span>
      {children}
    </label>
  );
}

function ScorePill({ status }: { status: string }) {
  const cls = status === 'Strong' ? 'pill strong' : status === 'Stable' ? 'pill stable' : status === 'Critical' ? 'pill critical' : 'pill watch';
  return <span className={cls}>{status}</span>;
}

export default function Home() {
  const [report, setReport] = useState<Report | null>(null);
  const [loading, setLoading] = useState(false);
  const [file, setFile] = useState<File | null>(null);
  const [reportType, setReportType] = useState(reportTypes[0]);
  const [department, setDepartment] = useState('All Departments');
  const [dateFrom, setDateFrom] = useState('2024-01-01');
  const [dateTo, setDateTo] = useState('2024-06-30');
  const [compareWith, setCompareWith] = useState('Previous Period');
  const [activeSection, setActiveSection] = useState('executive-dashboard');

  function scrollToSection(id: string) {
    setActiveSection(id);
    const el = document.getElementById(id);
    if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  async function generate() {
    setLoading(true);
    const controller = new AbortController();
    const timeout = window.setTimeout(() => controller.abort(), 25000);
    try {
      const form = new FormData();
      if (file) form.append('file', file);
      form.append('report_type', reportType);
      form.append('department', department);
      form.append('date_from', dateFrom);
      form.append('date_to', dateTo);
      form.append('compare_with', compareWith);
      const res = await fetch(`${API_URL}/api/report`, { method: 'POST', body: form, signal: controller.signal });
      const data = await res.json();
      setReport(data);
    } catch (error: any) {
      setReport((prev) => ({
        ...(prev || ({} as Report)),
        source: 'error',
        files: file ? [file.name] : [],
        parseError: error?.name === 'AbortError'
          ? 'Report generation timed out after 25 seconds. Try CSV for fastest testing, or use a smaller XLSX sheet.'
          : `Frontend could not reach backend: ${error?.message || 'unknown error'}`,
      } as Report));
    } finally {
      window.clearTimeout(timeout);
      setLoading(false);
    }
  }

  useEffect(() => {
    generate();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    const observer = new IntersectionObserver(
      (entries) => {
        const visible = entries
          .filter((entry) => entry.isIntersecting)
          .sort((a, b) => b.intersectionRatio - a.intersectionRatio)[0];
        if (visible?.target?.id) setActiveSection(visible.target.id);
      },
      { root: null, rootMargin: '-18% 0px -70% 0px', threshold: [0.08, 0.15, 0.3] }
    );
    navItems.forEach((item) => {
      const el = document.getElementById(item.id);
      if (el) observer.observe(el);
    });
    return () => observer.disconnect();
  }, [report]);

  const topDepartment = useMemo(() => {
    if (!report?.departments?.length) return null;
    return [...report.departments].sort((a, b) => b.margin - a.margin)[0];
  }, [report]);

  const weakDepartment = useMemo(() => {
    if (!report?.departments?.length) return null;
    return [...report.departments].sort((a, b) => a.margin - b.margin)[0];
  }, [report]);

  return (
    <main className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-title">FinSight <span>Expert</span></div>
          <p>Senior Finance Intelligence</p>
        </div>
        <nav className="nav">
          {navItems.map((item) => {
            const Icon = item.icon;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => scrollToSection(item.id)}
                className={activeSection === item.id ? 'nav-item active' : 'nav-item'}
              >
                <Icon size={18} /> {item.name}
              </button>
            );
          })}
        </nav>
        <div className="plan-card">
          <strong>Local Build</strong>
          <p>Senior expert style report</p>
          <div className="meter"><div /></div>
          <button>Hosting Ready</button>
        </div>
      </aside>

      <section className="workspace">
        <header id="executive-dashboard" className="topbar scroll-target">
          <div>
            <div className="eyebrow"><ShieldCheck size={16} /> Board-ready management report</div>
            <h1>{reportType}</h1>
            <p>Current business picture, future outlook, risk signals, and senior finance recommendations from uploaded accounting exports.</p>
          </div>
          <div className="actions">
            <button><Download size={16} /> Export PDF</button>
            <button><FileSpreadsheet size={16} /> Export Excel</button>
          </div>
        </header>

        <section className="filters">
          <Field label="Report Type">
            <select value={reportType} onChange={(e) => setReportType(e.target.value)}>{reportTypes.map(x => <option key={x}>{x}</option>)}</select>
          </Field>
          <Field label="Date Range">
            <div className="date-row"><input type="date" value={dateFrom} onChange={e => setDateFrom(e.target.value)} /><span>to</span><input type="date" value={dateTo} onChange={e => setDateTo(e.target.value)} /></div>
          </Field>
          <Field label="Compare With">
            <select value={compareWith} onChange={(e) => setCompareWith(e.target.value)}><option>Previous Period</option><option>Previous Month</option><option>Previous Quarter</option><option>Budget</option><option>Forecast</option></select>
          </Field>
          <Field label="Department">
            <select value={department} onChange={(e) => setDepartment(e.target.value)}>{departments.map(x => <option key={x}>{x}</option>)}</select>
          </Field>
          <div className="upload-box">
            <input id="file" type="file" accept=".xlsx,.xlsm,.csv" onChange={(e) => setFile(e.target.files?.[0] || null)} />
            <label htmlFor="file"><UploadCloud size={17} /> {file ? file.name : 'Upload finance export'}</label>
          </div>
          <button className="view-btn" onClick={generate} disabled={loading}>{loading ? <RefreshCw size={16} className="spin" /> : null} {loading ? "Analysing..." : "Generate Expert Report"}</button>
        </section>

        <div className="notice">
          <span><Sparkles size={17} /> Showing {report?.source === 'uploaded' ? 'uploaded data' : 'demo senior finance dataset'}</span>
          <strong>{report?.files?.join('  +  ')}</strong>
          {report?.parseError ? <em>Parse note: {report.parseError}</em> : null}
        </div>

        <section className="hero-grid">
          <Card id="business-health" className="health-card scroll-target">
            <div className="health-top">
              <div>
                <p className="kpi-label">Business Health Score</p>
                <h2>{report?.businessHealth?.score ?? 0}<span>/100</span></h2>
                <ScorePill status={report?.businessHealth?.status || 'Stable'} />
              </div>
              <div className={`score-ring ${report?.businessHealth?.color || 'blue'}`}>{report?.businessHealth?.grade || 'B'}</div>
            </div>
            <p className="health-summary">{report?.businessHealth?.summary}</p>
          </Card>

          <Card className="narrative-card">
            <div className="card-head"><h3><Brain size={18} /> Senior Expert View</h3></div>
            <div className="narrative-grid">
              <div><strong>Current picture</strong><p>{report?.executiveNarrative?.currentPicture}</p></div>
              <div><strong>Future outlook</strong><p>{report?.executiveNarrative?.futureOutlook}</p></div>
              <div><strong>Management view</strong><p>{report?.executiveNarrative?.managementView}</p></div>
            </div>
          </Card>
        </section>

        <section className="kpi-grid">
          {report?.kpis?.map((kpi) => (
            <Card key={kpi.label}>
              <p className="kpi-label">{kpi.label}</p>
              <h2>{formatValue(kpi)}</h2>
              <span className={kpi.negative ? 'delta bad' : 'delta'}>{kpi.delta >= 0 ? '+' : ''}{kpi.delta}% vs compare</span>
              {kpi.comment ? <p className="kpi-comment">{kpi.comment}</p> : null}
            </Card>
          ))}
        </section>

        <section className="scorecard-grid">
          {report?.scorecards?.map(s => (
            <Card key={s.name}>
              <div className="scoreline"><strong>{s.name}</strong><ScorePill status={s.status} /></div>
              <div className="scorebar"><div style={{ width: `${s.score}%` }} /></div>
              <p className="mini-note">{s.score}/100 — {s.note}</p>
            </Card>
          ))}
        </section>

        <section className="main-grid">
          <Card id="profitability" className="wide-card scroll-target">
            <div className="card-head"><h3>Department Profitability Matrix</h3><button>Chart View <ChevronDown size={14} /></button></div>
            <div className="chart-tall">
              <ResponsiveContainer>
                <ComposedChart data={report?.departments || []}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e8eef6" />
                  <XAxis dataKey="department" fontSize={11} interval={0} tickLine={false} />
                  <YAxis yAxisId="left" fontSize={11} tickFormatter={(v) => shortMoney(Number(v))} />
                  <YAxis yAxisId="right" orientation="right" fontSize={11} tickFormatter={(v) => `${v}%`} />
                  <Tooltip formatter={(v: any, name: any) => String(name).toLowerCase().includes('margin') ? `${Number(v).toFixed(1)}%` : money(Number(v))} />
                  <Legend />
                  <Bar yAxisId="left" dataKey="revenue" fill="#2563eb" radius={[8, 8, 0, 0]} />
                  <Bar yAxisId="left" dataKey="expenses" fill="#14b8a6" radius={[8, 8, 0, 0]} />
                  <Line yAxisId="right" type="monotone" dataKey="margin" stroke="#7c3aed" strokeWidth={3} dot />
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </Card>

          <Card id="forecast" className="scroll-target">
            <div className="card-head"><h3>Future Cash & Profit Forecast</h3><button>6 months</button></div>
            <div className="chart-tall">
              <ResponsiveContainer>
                <AreaChart data={report?.forecast || []}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e8eef6" />
                  <XAxis dataKey="month" fontSize={11} />
                  <YAxis fontSize={11} tickFormatter={(v) => shortMoney(Number(v))} />
                  <Tooltip formatter={(v: any) => money(Number(v))} />
                  <Legend />
                  <Area type="monotone" dataKey="cash" stroke="#2563eb" fill="#dbeafe" strokeWidth={3} />
                  <Line type="monotone" dataKey="profit" stroke="#10b981" strokeWidth={3} />
                </AreaChart>
              </ResponsiveContainer>
            </div>
          </Card>

          <aside className="insights-stack">
            <Card id="risk-radar" className="scroll-target">
              <div className="card-head"><h3><AlertTriangle size={17} /> Risk Radar</h3></div>
              <div className="risk-list">
                {report?.riskRadar?.map((r) => (
                  <div className="risk-item" key={r.risk}>
                    <div><strong>{r.risk}</strong><ScorePill status={r.severity} /></div>
                    <p>{r.reason}</p>
                    <em>{r.action}</em>
                  </div>
                ))}
              </div>
            </Card>
            <Card>
              <div className="card-head"><h3><Target size={17} /> Expert Recommendations</h3></div>
              <ul className="recommendations">
                {report?.recommendations?.map((r) => <li key={r}>{r}</li>)}
              </ul>
            </Card>
          </aside>

          <Card id="department-review" className="table-card scroll-target">
            <div className="card-head"><h3>Department Detail Report</h3></div>
            <table>
              <thead><tr><th>Department</th><th>Revenue</th><th>Expenses</th><th>Profit</th><th>Margin</th><th>Budget Var.</th><th>Rev/Unit</th><th>Risk</th></tr></thead>
              <tbody>
                {report?.departments?.map(d => (
                  <tr key={d.department}>
                    <td><strong>{d.department}</strong></td><td>{money(d.revenue)}</td><td>{money(d.expenses)}</td><td>{money(d.profit)}</td><td>{d.margin.toFixed(1)}%</td><td className={(d.budgetVariance || 0) >= 0 ? 'good' : 'bad'}>{money(d.budgetVariance)}</td><td>{money(d.revenuePerHead)}</td><td><span className={`tag ${String(d.risk || 'Low').toLowerCase()}`}>{d.risk || 'Low'}</span></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </Card>

          <Card>
            <div className="card-head"><h3>Revenue, Expenses & Margin Trend</h3><button>Historical</button></div>
            <div className="chart-mid">
              <ResponsiveContainer>
                <ComposedChart data={report?.trend || []}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e8eef6" />
                  <XAxis dataKey="month" fontSize={11} />
                  <YAxis yAxisId="left" fontSize={11} tickFormatter={(v) => shortMoney(Number(v))} />
                  <YAxis yAxisId="right" orientation="right" fontSize={11} tickFormatter={(v) => `${v}%`} />
                  <Tooltip formatter={(v: any, name: any) => String(name).toLowerCase().includes('margin') ? `${Number(v).toFixed(1)}%` : money(Number(v))} />
                  <Legend />
                  <Bar yAxisId="left" dataKey="revenue" fill="#2563eb" radius={[8, 8, 0, 0]} />
                  <Bar yAxisId="left" dataKey="expenses" fill="#f59e0b" radius={[8, 8, 0, 0]} />
                  <Line yAxisId="right" type="monotone" dataKey="margin" stroke="#10b981" strokeWidth={3} dot={false} />
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </Card>

          <Card>
            <div className="card-head"><h3>Cost Driver Intelligence</h3></div>
            <div className="driver-list">
              {report?.categoryAnalysis?.map((c, i) => (
                <div key={c.category} className="driver-row">
                  <span style={{ background: COLORS[i % COLORS.length] }} />
                  <div><strong>{c.category}</strong><p>{c.view}</p></div>
                  <em>{money(c.amount)} · {Number(c.share).toFixed(1)}%</em>
                </div>
              ))}
            </div>
          </Card>

          <Card>
            <div className="card-head"><h3>Sensitivity Analysis</h3></div>
            <table className="compact-table">
              <thead><tr><th>Scenario</th><th>Revenue</th><th>Costs</th><th>Margin</th><th>Cash Impact</th></tr></thead>
              <tbody>{report?.sensitivity?.map(s => <tr key={s.scenario}><td>{s.scenario}</td><td>{s.revenueChange}</td><td>{s.expenseChange}</td><td>{Number(s.projectedMargin).toFixed(1)}%</td><td className={s.cashImpact >= 0 ? 'good' : 'bad'}>{money(s.cashImpact)}</td></tr>)}</tbody>
            </table>
          </Card>
        </section>

        <section className="decision-grid">
          <Card id="expert-advice" className="decision-card scroll-target">
            <div className="card-head"><h3><CheckCircle2 size={18} /> Future Action Plan</h3></div>
            <div className="decision-list">
              {report?.decisionPlan?.map(d => (
                <div key={d.priority}>
                  <span>{d.priority}</span>
                  <strong>{d.decision}</strong>
                  <p>{d.impact}</p>
                  <em>{d.owner}</em>
                </div>
              ))}
            </div>
          </Card>
          <Card>
            <div className="card-head"><h3>Senior Finance Conclusion</h3></div>
            <p className="conclusion">The report should help leadership answer three questions: what is happening now, what will happen next, and what decision should be made. Use the uploaded data as the financial base, then improve accuracy by adding customer revenue, overdue receivables, budget targets, and bank balance data.</p>
            <div className="callout"><strong>Top margin engine:</strong> {topDepartment?.department || 'N/A'} · <strong>Weakest margin:</strong> {weakDepartment?.department || 'N/A'}</div>
          </Card>
        </section>

        <section className="bottom-grid">
          {report?.bottomMetrics?.map(m => <Card key={m.label}><p className="kpi-label">{m.label}</p><h2>{m.value}</h2><span className="delta">{m.status}</span></Card>)}
        </section>
      </section>
    </main>
  );
}

import React, { useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { Card, CardContent } from "./components/ui/card";
import { Button } from "./components/ui/button";
import { Input } from "./components/ui/input";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "./components/ui/tabs";
import { Upload, Info, Download, Sigma, FileBarChart } from "lucide-react";
import { LineChart, Line, XAxis, YAxis, Tooltip, Legend, ResponsiveContainer, BarChart, Bar, CartesianGrid
} from "recharts";

/* ===================== utils ===================== */

const pct = (x) => (isFinite(x) ? (x * 100).toFixed(2) + "%" : "—");
const num = (x) => (isFinite(x) ? x.toLocaleString("uk-UA") : "—");
const toDate = (v) => {
  if (!v) return null;
  // підтримка "YYYY-MM-DD", "DD.MM.YYYY", "MM/DD/YYYY"
  if (typeof v === "string") {
    const s = v.trim();
    const dm = s.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
    if (dm) return new Date(+dm[3], +dm[2] - 1, +dm[1]);
  }
  const d = new Date(v);
  return isNaN(d) ? null : d;
};

// нормалізація назв колонок: UA/RU/EN → єдині ключі
const COLUMN_MAP = {
  // id
  "user_id": "user_id", "userid": "user_id", "id": "user_id",
  "користувач": "user_id", "пользователь": "user_id",

  // date
  "date": "date", "дата": "date",

  // impressions
  "impression": "impressions", "impressions": "impressions",
  "показ": "impressions", "показы": "impressions", "покази": "impressions",

  // clicks
  "click": "clicks", "clicks": "clicks", "клики": "clicks", "клік": "clicks",

  // sessions
  "session": "sessions", "sessions": "sessions", "сеанси": "sessions", "сессии": "sessions",

  // bounces
  "bounce": "bounces", "bounces": "bounces", "відмови": "bounces", "отказы": "bounces",

  // conversions
  "conversion": "conversions", "conversions": "conversions",
  "конверсії": "conversions", "конверсии": "conversions",

  // revenue
  "revenue": "revenue", "доход": "revenue", "выручка": "revenue",

  // variant
  "variant": "variant", "варіант": "variant", "вариант": "variant", "group": "variant"
};

// привести назву колонки до ключа
function canonKey(k) {
  if (!k) return "";
  const clean = String(k).replace(/\uFEFF/g, "").trim().toLowerCase().replace(/\s+|-/g, "_");
  return COLUMN_MAP[clean] || clean;
}

function normalizeRow(obj) {
  const n = {};
  for (const raw in obj) {
    const key = canonKey(raw);
    n[key] = obj[raw];
  }
  const toNum = (v) => (v === "" || v == null ? 0 : Number(String(v).replace(",", ".").replace(/\s/g, ""))) || 0;
  return {
    user_id: n.user_id ? String(n.user_id) : "",
    date: toDate(n.date),
    impressions: toNum(n.impressions),
    clicks: toNum(n.clicks),
    sessions: toNum(n.sessions),
    bounces: toNum(n.bounces),
    conversions: toNum(n.conversions),
    revenue: toNum(n.revenue),
    variant: n.variant ? String(n.variant).trim().toUpperCase() : undefined,
  };
}

function aggregate(rows) {
  let impressions = 0, clicks = 0, sessions = 0, bounces = 0, conversions = 0, revenue = 0;
  const users = new Set();
  const revByUser = new Map();
  const byDate = new Map();

  for (const r of rows) {
    if (r.user_id) users.add(r.user_id);
    impressions += r.impressions || 0;
    clicks += r.clicks || 0;
    sessions += r.sessions || 0;
    bounces += r.bounces || 0;
    conversions += r.conversions || 0;
    revenue += r.revenue || 0;

    if (r.user_id) revByUser.set(r.user_id, (revByUser.get(r.user_id) || 0) + (r.revenue || 0));

    if (r.date instanceof Date && !isNaN(r.date)) {
      const key = r.date.toISOString().slice(0, 10);
      const cur = byDate.get(key) || {
        date: key, impressions: 0, clicks: 0, sessions: 0, bounces: 0, conversions: 0, revenue: 0
      };
      cur.impressions += r.impressions || 0;
      cur.clicks += r.clicks || 0;
      cur.sessions += r.sessions || 0;
      cur.bounces += r.bounces || 0;
      cur.conversions += r.conversions || 0;
      cur.revenue += r.revenue || 0;
      byDate.set(key, cur);
    }
  }

  const nUsers = Math.max(1, users.size);
  return {
    totals: { impressions, clicks, sessions, bounces, conversions, revenue, users: users.size },
    metrics: {
      CTR: impressions > 0 ? clicks / impressions : 0,
      CR: sessions > 0 ? conversions / sessions : 0,
      BR: sessions > 0 ? bounces / sessions : 0,
      ARPU: nUsers > 0 ? revenue / nUsers : 0,
    },
    arpuSamples: Array.from(revByUser.values()),
    series: Array.from(byDate.values()).sort((a, b) => a.date.localeCompare(b.date)),
  };
}

/* ====== статистика: z-тест пропорцій / Welch t-test ====== */

function zTestTwoProps(conv1, n1, conv2, n2) {
  if (n1 === 0 || n2 === 0) return { z: 0, p: 1 };
  const p1 = conv1 / n1, p2 = conv2 / n2;
  const p = (conv1 + conv2) / (n1 + n2);
  const se = Math.sqrt(p * (1 - p) * (1 / n1 + 1 / n2));
  const z = (p1 - p2) / (se || 1e-9);
  const pval = 2 * (1 - normalCdf(Math.abs(z)));
  return { z, p: pval };
}
function welchT(a, b) {
  const mean = (x) => x.reduce((s, v) => s + v, 0) / Math.max(1, x.length);
  const m1 = mean(a), m2 = mean(b);
  const v1 = a.reduce((s, v) => s + (v - m1) ** 2, 0) / Math.max(1, a.length - 1);
  const v2 = b.reduce((s, v) => s + (v - m2) ** 2, 0) / Math.max(1, b.length - 1);
  const se = Math.sqrt((v1 / Math.max(1, a.length)) + (v2 / Math.max(1, b.length)));
  const t = (m1 - m2) / (se || 1e-9);
  // аппрокс. p через норм розподіл (ok при n>30)
  const p = 2 * (1 - normalCdf(Math.abs(t)));
  return { t, p };
}
function normalCdf(x) {
  // приблизна Φ(x)
  return 0.5 * (1 + Math.erf ? Math.erf(x / Math.SQRT2) : erfPoly(x / Math.SQRT2));
}
function erfPoly(x) {
  // поліноном (fallback для старих браузерів)
  const a1 = 0.254829592, a2 = -0.284496736, a3 = 1.421413741, a4 = -1.453152027, a5 = 1.061405429;
  const p = 0.3275911;
  const sign = x < 0 ? -1 : 1;
  const xa = Math.abs(x);
  const t = 1 / (1 + p * xa);
  const y = 1 - (((((a5 * t + a4) * t) + a3) * t + a2) * t + a1) * t * Math.exp(-xa * xa);
  return sign * y;
}

/* ===================== UI helpers ===================== */

function SectionTitle({ icon: Icon, children, className = "" }) {
  return (
      <div className={`flex items-center gap-2 mb-3 ${className}`}>
        <Icon className="w-5 h-5" />
        <h2 className="text-lg font-semibold">{children}</h2>
      </div>
  );
}

function UploadCard({ title, help, onFile }) {
  const [error, setError] = useState("");
  const [preview, setPreview] = useState([]);

  const readFile = (file) => {
    setError("");
    if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();

    // CSV
    if (ext === "csv") {
      Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        // авто-детект розділювача + чистка заголовків
        transformHeader: (h) => canonKey(h),
        complete: (res) => {
          const raw = res.data || [];
          const parsed = raw.map(normalizeRow);
          setPreview(parsed.slice(0, 5));
          onFile(parsed);
        },
      });
      return;
    }

    // XLSX
    if (ext === "xlsx" || ext === "xls") {
      const reader = new FileReader();
      reader.onload = (e) => {
        const wb = XLSX.read(e.target.result, { type: "binary" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet);
        const parsed = json.map(normalizeRow);
        setPreview(parsed.slice(0, 5));
        onFile(parsed);
      };
      reader.readAsBinaryString(file);
      return;
    }

    setError("Потрібен CSV або XLSX файл");
  };

  return (
      <Card className="bg-neutral-900/60 border-neutral-800 rounded-2xl">
        <CardContent className="p-4 md:p-6">
          <SectionTitle icon={Upload}>{title}</SectionTitle>
          <div className="flex flex-col md:flex-row gap-3 items-start md:items-center">
            <Input type="file" accept=".csv,.xlsx" className="cursor-pointer" onChange={(e) => readFile(e.target.files?.[0])}/>
            {help && <p className="text-xs text-neutral-400">{help}</p>}
          </div>
          {error && <p className="text-red-400 mt-2 text-sm">{error}</p>}
          {preview.length > 0 && (
              <div className="mt-3 text-xs text-neutral-300">
                <div className="mb-1 font-medium">Попередній перегляд:</div>
                <pre className="max-h-40 overflow-auto bg-neutral-800/70 rounded-xl p-3">{JSON.stringify(preview, null, 2)}</pre>
              </div>
          )}
        </CardContent>
      </Card>
  );
}

/* ===================== charts ===================== */

function SeriesChart({ data, aKey, bKey, yFmt = (v) => v }) {
  return (
      <div className="h-64">
        <ResponsiveContainer width="100%" height="100%">
          <LineChart data={data}>
            <XAxis dataKey="date" />
            <YAxis tickFormatter={yFmt} />
            <Tooltip formatter={(v) => (typeof v === "number" ? yFmt(v) : v)} />
            <Legend />
            <Line type="monotone" dataKey={aKey} name="A" strokeWidth={2} dot={false} />
            <Line type="monotone" dataKey={bKey} name="B" strokeWidth={2} dot={false} />
          </LineChart>
        </ResponsiveContainer>
      </div>
  );
}

function Bars({ rows }) {
  return (
      <div className="h-72">
        <ResponsiveContainer width="100%" height="100%">
          <BarChart data={rows}>
            <CartesianGrid strokeDasharray="3 3" />
            <XAxis dataKey="metric" />
            <YAxis />
            <Tooltip />
            <Legend />
            <Bar dataKey="A" />
            <Bar dataKey="B" />
          </BarChart>
        </ResponsiveContainer>
      </div>
  );
}

/* ===================== main ===================== */

export default function App() {
  const [useSingle, setUseSingle] = useState(false);
  const [autoCalc, setAutoCalc] = useState(false);

  const [rowsA, setRowsA] = useState([]);
  const [rowsB, setRowsB] = useState([]);
  const [rowsOneFile, setRowsOneFile] = useState([]);

  const [calcTriggered, setCalcTriggered] = useState(false);

  const splitOneFile = useMemo(() => {
    if (!useSingle) return { A: [], B: [] };
    const A = rowsOneFile.filter(r => String(r.variant || "").toUpperCase().startsWith("A"));
    const B = rowsOneFile.filter(r => String(r.variant || "").toUpperCase().startsWith("B"));
    return { A, B };
  }, [useSingle, rowsOneFile]);

  const Arows = useSingle ? splitOneFile.A : rowsA;
  const Brows = useSingle ? splitOneFile.B : rowsB;

  const A = useMemo(() => aggregate(Arows), [Arows]);
  const B = useMemo(() => aggregate(Brows), [Brows]);

  const timeSeries = useMemo(() => {
    const m = new Map();
    for (const s of A.series) {
      const v = m.get(s.date) || { date: s.date, A_CTR: 0, A_CR: 0, A_BR: 0, A_rev: 0, A_impr: 0, A_clicks: 0, A_conv: 0, A_sessions: 0, A_bounces: 0 };
      v.A_impr += s.impressions; v.A_clicks += s.clicks; v.A_conv += s.conversions; v.A_sessions += s.sessions; v.A_bounces += s.bounces; v.A_rev += s.revenue;
      v.A_CTR = v.A_impr > 0 ? v.A_clicks / v.A_impr : 0;
      v.A_CR = v.A_sessions > 0 ? v.A_conv / v.A_sessions : 0;
      v.A_BR = v.A_sessions > 0 ? v.A_bounces / v.A_sessions : 0;
      m.set(s.date, v);
    }
    for (const s of B.series) {
      const v = m.get(s.date) || { date: s.date, B_CTR: 0, B_CR: 0, B_BR: 0, B_rev: 0, B_impr: 0, B_clicks: 0, B_conv: 0, B_sessions: 0, B_bounces: 0 };
      v.B_impr += s.impressions; v.B_clicks += s.clicks; v.B_conv += s.conversions; v.B_sessions += s.sessions; v.B_bounces += s.bounces; v.B_rev += s.revenue;
      v.B_CTR = v.B_impr > 0 ? v.B_clicks / v.B_impr : 0;
      v.B_CR = v.B_sessions > 0 ? v.B_conv / v.B_sessions : 0;
      v.B_BR = v.B_sessions > 0 ? v.B_bounces / v.B_sessions : 0;
      m.set(s.date, v);
    }
    return Array.from(m.values()).sort((x, y) => x.date.localeCompare(y.date));
  }, [A, B]);

  // значущість: CTR, CR, BR через z-тест пропорцій, ARPU через Welch t-test
  const significance = useMemo(() => {
    const z_ctr = zTestTwoProps(A.totals.clicks, A.totals.impressions || 1, B.totals.clicks, B.totals.impressions || 1);
    const z_cr  = zTestTwoProps(A.totals.conversions, A.totals.sessions || 1, B.totals.conversions, B.totals.sessions || 1);
    const z_br  = zTestTwoProps(A.totals.bounces, A.totals.sessions || 1, B.totals.bounces, B.totals.sessions || 1);
    const t_arpu = welchT(A.arpuSamples, B.arpuSamples);
    return { z_ctr, z_cr, z_br, t_arpu };
  }, [A, B]);

  const ready = autoCalc ? (Arows.length + Brows.length > 0) : calcTriggered;

  const downloadSummary = () => {
    const payload = { A, B, significance, generatedAt: new Date().toISOString() };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a"); a.href = url; a.download = `ab_summary_${Date.now()}.json`; a.click();
    URL.revokeObjectURL(url);
  };

  return (
      <div className="min-h-screen bg-gradient-to-b from-neutral-950 to-neutral-900 text-neutral-100 p-6 md:p-10">
        <div className="max-w-6xl mx-auto space-y-6">
          <Card className="bg-neutral-900/60 border-neutral-800 rounded-2xl">
            <CardContent className="p-4 md:p-6">
              <div className="flex items-start justify-between gap-4 flex-wrap">
                <div>
                  <h1 className="text-2xl md:text-3xl font-bold mb-2">Інформаційна система для продуктової аналітики — A/B Testing</h1>
                  <p className="text-sm text-neutral-300 flex items-center gap-2">
                    <Info className="w-4 h-4"/> Завантажте дані варіантів A і B (або один файл з колонкою <code>variant</code>).
                    Формули: CTR = clicks/impressions; CR = conversions/sessions; Bounce Rate = bounces/sessions; ARPU = revenue/unique users.
                  </p>
                </div>
                <div className="flex items-center gap-3">
                  <label className="text-sm text-neutral-300 flex items-center gap-2 cursor-pointer">
                    <input type="checkbox" checked={useSingle} onChange={e => setUseSingle(e.target.checked)} />
                    Один CSV із колонкою <code>variant</code>
                  </label>
                  <label className="text-sm text-neutral-300 flex items-center gap-2 cursor-pointer">
                    <input type="checkbox" checked={autoCalc} onChange={e => setAutoCalc(e.target.checked)} />
                    Рахувати автоматично
                  </label>
                  <Button onClick={() => setCalcTriggered(true)} className="gap-2"><Sigma className="w-4 h-4"/>Розрахувати</Button>
                  <Button onClick={downloadSummary} className="gap-2"><Download className="w-4 h-4"/>Експорт підсумку</Button>
                </div>
              </div>
            </CardContent>
          </Card>

          <div className="grid md:grid-cols-2 gap-6">
            <UploadCard
                title={useSingle ? "Завантажити дані (CSV/XLSX) — з колонкою variant" : "Варіант A — CSV/XLSX"}
                help="Колонки: user_id, date, impressions, clicks, sessions, bounces, conversions, revenue"
                onFile={useSingle ? setRowsOneFile : setRowsA}
            />
            {!useSingle && (
                <UploadCard
                    title="Варіант B — CSV/XLSX"
                    help="Колонки: user_id, date, impressions, clicks, sessions, bounces, conversions, revenue"
                    onFile={setRowsB}
                />
            )}
          </div>

          {ready && (
              <>
                <Card className="bg-neutral-900/60 border-neutral-800 rounded-2xl">
                  <CardContent className="p-4 md:p-6">
                    <SectionTitle icon={FileBarChart}>Підсумки</SectionTitle>
                    <div className="grid md:grid-cols-2 gap-6">
                      <SummaryBlock title="A" a={A} />
                      <SummaryBlock title="B" a={B} />
                    </div>
                  </CardContent>
                </Card>

                <Card className="bg-neutral-900/60 border-neutral-800 rounded-2xl">
                  <CardContent className="p-4 md:p-6">
                    <SectionTitle icon={Sigma}>Статистична значущість</SectionTitle>
                    <SigRow label="CTR (clicks / impressions)" test={significance.z_ctr} a={A.metrics.CTR} b={B.metrics.CTR} />
                    <SigRow label="CR (conversions / sessions)" test={significance.z_cr} a={A.metrics.CR} b={B.metrics.CR} />
                    <SigRow label="Bounce Rate (bounces / sessions)" test={significance.z_br} a={A.metrics.BR} b={B.metrics.BR} invert />
                    <SigRow label="ARPU (revenue / users)" test={significance.t_arpu} a={A.metrics.ARPU} b={B.metrics.ARPU} money />
                  </CardContent>
                </Card>

                <Card className="bg-neutral-900/60 border-neutral-800 rounded-2xl">
                  <CardContent className="p-4 md:p-6">
                    <SectionTitle icon={FileBarChart}>Порівняння метрик</SectionTitle>
                    <div className="grid lg:grid-cols-2 gap-6">
                      <MetricBars A={A} B={B} />
                      <div>
                        <Tabs defaultValue="CTR">
                          <TabsList>
                            <TabsTrigger value="CTR">CTR</TabsTrigger>
                            <TabsTrigger value="CR">CR</TabsTrigger>
                            <TabsTrigger value="BR">Bounce Rate</TabsTrigger>
                          </TabsList>
                          <TabsContent value="CTR"><SeriesChart data={timeSeries} aKey="A_CTR" bKey="B_CTR" yFmt={v => pct(v)} /></TabsContent>
                          <TabsContent value="CR"><SeriesChart data={timeSeries} aKey="A_CR" bKey="B_CR" yFmt={v => pct(v)} /></TabsContent>
                          <TabsContent value="BR"><SeriesChart data={timeSeries} aKey="A_BR" bKey="B_BR" yFmt={v => pct(v)} /></TabsContent>
                        </Tabs>
                      </div>
                    </div>
                  </CardContent>
                </Card>
              </>
          )}
        </div>
      </div>
  );
}

/* ===================== UI blocks ===================== */

function SummaryBlock({ title, a }) {
  const { totals, metrics } = a;
  return (
      <Card className="bg-neutral-900/40 border-neutral-800">
        <CardContent>
          <div className="text-xl font-semibold mb-3">{title}</div>
          <div className="grid grid-cols-2 gap-2 text-sm">
            <div className="text-neutral-400">Impressions</div><div>{num(totals.impressions)}</div>
            <div className="text-neutral-400">Clicks</div><div>{num(totals.clicks)}</div>
            <div className="text-neutral-400">Sessions</div><div>{num(totals.sessions)}</div>
            <div className="text-neutral-400">Bounces</div><div>{num(totals.bounces)}</div>
            <div className="text-neutral-400">Conversions</div><div>{num(totals.conversions)}</div>
            <div className="text-neutral-400">Revenue</div><div>{num(totals.revenue)}</div>
            <div className="text-neutral-400">Users</div><div>{num(totals.users)}</div>
          </div>
          <div className="grid grid-cols-2 gap-2 text-sm mt-3">
            <div className="text-neutral-400">CTR</div><div>{pct(metrics.CTR)}</div>
            <div className="text-neutral-400">CR</div><div>{pct(metrics.CR)}</div>
            <div className="text-neutral-400">Bounce Rate</div><div>{pct(metrics.BR)}</div>
            <div className="text-neutral-400">ARPU</div><div>{num(metrics.ARPU)}</div>
          </div>
        </CardContent>
      </Card>
  );
}

function SigRow({ label, test, a, b, invert = false, money = false }) {
  const diff = (invert ? (b - a) : (a - b));
  const star = test.p < 0.001 ? "★★★" : test.p < 0.01 ? "★★" : test.p < 0.05 ? "★" : "—";
  const fmt = money ? (v) => num(v) : (v) => pct(v);
  return (
      <div className="grid md:grid-cols-5 gap-2 py-2 text-sm">
        <div className="md:col-span-2">{label}</div>
        <div>A: {fmt(a)}</div>
        <div>B: {fmt(b)}</div>
        <div>p-value: {test.p.toExponential(2)} {star}</div>
      </div>
  );
}

function MetricBars({ A, B }) {
  const rows = [
    { metric: "CTR", A: A.metrics.CTR, B: B.metrics.CTR },
    { metric: "CR", A: A.metrics.CR, B: B.metrics.CR },
    { metric: "Bounce Rate", A: A.metrics.BR, B: B.metrics.BR },
    { metric: "ARPU", A: A.metrics.ARPU, B: B.metrics.ARPU },
  ];
  return (
      <div className="h-72">
        <ResponsiveContainer width="100%" height="100%">
          <BarChart data={rows}>
            <XAxis dataKey="metric" />
            <YAxis />
            <Tooltip />
            <Legend />
            <Bar dataKey="A" />
            <Bar dataKey="B" />
          </BarChart>
        </ResponsiveContainer>
      </div>
  );
}

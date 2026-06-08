import { useState, useRef } from "react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  LineChart, Line, Legend, RadialBarChart, RadialBar, Cell,
} from "recharts";
import {
  XS_DATES, XASTE_XIDMETLERI, SIGORTA_DATES, SIGORTA, type PersonRow,
} from "@/data/data";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import { toPng } from "html-to-image";

type Tab = "kpi" | "xaste" | "sigorta" | "xulase";

// ──────────────────────────────────────────────
// KPI helpers
// ──────────────────────────────────────────────
const XS_WORKING_DAYS = 20;
const SIG_WORKING_DAYS = 7;
const MAX_SCORE = 10; // errors above this = 0% performance

function personPerf(errors: number, maxErrors: number) {
  if (errors === 0) return 100;
  return Math.max(0, Math.round(((maxErrors - errors) / maxErrors) * 100));
}

function perfLabel(score: number): { label: string; color: string; bg: string } {
  if (score === 100) return { label: "Hədəf", color: "text-emerald-700", bg: "bg-emerald-100" };
  if (score >= 70) return { label: "Orta", color: "text-amber-700", bg: "bg-amber-100" };
  return { label: "Zəif", color: "text-red-700", bg: "bg-red-100" };
}

const xsActive = XASTE_XIDMETLERI.filter((r) => r.cem > 0);
const sigActive = SIGORTA.filter((r) => r.cem > 0);
const xsTotal = XASTE_XIDMETLERI.reduce((s, r) => s + r.cem, 0);
const sigTotal = SIGORTA.reduce((s, r) => s + r.cem, 0);
const totalErrors = xsTotal + sigTotal;
const totalPersons = xsActive.length + sigActive.length;
const avgError = totalPersons > 0 ? +(totalErrors / totalPersons).toFixed(1) : 0;

// Error-free person-day calculations
// Each row's gunler array: count how many days had at least 1 error
const xsErrorDays = XASTE_XIDMETLERI.reduce((s, r) => s + r.gunler.filter((v) => (v ?? 0) > 0).length, 0);
const sigErrorDays = SIGORTA.reduce((s, r) => s + r.gunler.filter((v) => (v ?? 0) > 0).length, 0);
const xsTotalPersonDays = XASTE_XIDMETLERI.length * XS_WORKING_DAYS;
const sigTotalPersonDays = SIGORTA.length * SIG_WORKING_DAYS;

// Ümumi Performans: error-free person-days / total person-days
const overallPerfPct = Math.round(((xsTotalPersonDays + sigTotalPersonDays - xsErrorDays - sigErrorDays) / (xsTotalPersonDays + sigTotalPersonDays)) * 100);
// Section performance
const xsPerfPct = Math.round(((xsTotalPersonDays - xsErrorDays) / xsTotalPersonDays) * 100);
const sigPerfPct = Math.round(((sigTotalPersonDays - sigErrorDays) / sigTotalPersonDays) * 100);
// Hədəf Yerinə Yetirmə: % of persons with ≤ 2 errors (monthly target = ≤ 2)
const TARGET_THRESHOLD = 2;
const xsOnTarget = XASTE_XIDMETLERI.filter((r) => r.cem <= TARGET_THRESHOLD).length;
const sigOnTarget = SIGORTA.filter((r) => r.cem <= TARGET_THRESHOLD).length;
const targetPct = Math.round(((xsOnTarget + sigOnTarget) / (XASTE_XIDMETLERI.length + SIGORTA.length)) * 100);

function buildDayTotals(rows: PersonRow[], dates: string[]) {
  return dates.map((d, i) => ({
    tarix: d,
    sayi: rows.reduce((s, r) => s + (r.gunler[i] ?? 0), 0),
  }));
}

function buildPersonTotals(rows: PersonRow[]) {
  return rows
    .filter((r) => r.cem > 0)
    .sort((a, b) => b.cem - a.cem)
    .map((r) => ({ ad: r.ad.trim(), sayi: r.cem }));
}

const COLORS = [
  "#1d4ed8","#0891b2","#059669","#d97706","#dc2626",
  "#7c3aed","#db2777","#047857","#b45309","#1e40af",
  "#0e7490","#7e22ce","#be185d","#15803d","#92400e",
  "#1e3a8a","#065f46","#6b21a8","#9f1239","#78350f",
];

// ──────────────────────────────────────────────
// PDF helpers
// ──────────────────────────────────────────────
async function captureAndDownloadPDF(
  ref: React.RefObject<HTMLDivElement | null>,
  fileName: string,
  title: string
) {
  if (!ref.current) return;
  const imgData = await toPng(ref.current, {
    pixelRatio: 2,
    backgroundColor: "#ffffff",
    style: { borderRadius: "0" },
  });
  const img = new Image();
  img.src = imgData;
  await new Promise((res) => { img.onload = res; });
  const pdf = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
  const W = pdf.internal.pageSize.getWidth();
  const H = pdf.internal.pageSize.getHeight();
  const m = 12;
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(11);
  pdf.setTextColor(30, 64, 175);
  pdf.text("May 2026 — Ambulator kartlarda sehv aparilmis qeydiyyatlar", m, 12);
  pdf.setFontSize(9);
  pdf.setTextColor(100, 116, 139);
  pdf.text(title, m, 19);
  const imgW = W - m * 2;
  const imgH = (img.height / img.width) * imgW;
  pdf.addImage(imgData, "PNG", m, 24, imgW, Math.min(imgH, H - 28));
  pdf.save(fileName);
}

function PDFBtn({
  ref: containerRef,
  file,
  title,
  size = "sm",
}: {
  ref: React.RefObject<HTMLDivElement | null>;
  file: string;
  title: string;
  size?: "sm" | "md";
}) {
  const [loading, setLoading] = useState(false);
  return (
    <button
      onClick={async () => { setLoading(true); await captureAndDownloadPDF(containerRef, file, title); setLoading(false); }}
      disabled={loading}
      className={`flex items-center gap-1.5 bg-red-700 hover:bg-red-600 disabled:opacity-60 transition text-white font-semibold rounded-lg shadow ${size === "sm" ? "text-xs px-3 py-1.5" : "text-sm px-4 py-2"}`}
    >
      {loading
        ? <svg className="w-3.5 h-3.5 animate-spin" fill="none" viewBox="0 0 24 24"><circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" /><path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8v8H4z" /></svg>
        : <svg className={`${size === "sm" ? "w-3.5 h-3.5" : "w-4 h-4"}`} fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" /></svg>}
      {loading ? "..." : "PDF yüklə"}
    </button>
  );
}

function ChartCard({ title, children, file, pdfTitle }: { title: string; children: React.ReactNode; file: string; pdfTitle: string }) {
  const ref = useRef<HTMLDivElement>(null);
  return (
    <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
      <div className="flex items-center justify-between mb-4">
        <h3 className="text-sm font-bold text-slate-700 uppercase tracking-wide">{title}</h3>
        <PDFBtn ref={ref} file={file} title={pdfTitle} />
      </div>
      <div ref={ref} className="bg-white">{children}</div>
    </div>
  );
}

// ──────────────────────────────────────────────
// Chart components
// ──────────────────────────────────────────────
function PersonBarChart({ rows, label }: { rows: PersonRow[]; label: string }) {
  const data = buildPersonTotals(rows);
  return (
    <ResponsiveContainer width="100%" height={300}>
      <BarChart data={data} margin={{ top: 10, right: 20, left: 0, bottom: 80 }}>
        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
        <XAxis dataKey="ad" tick={{ fontSize: 11, fill: "#475569" }} angle={-35} textAnchor="end" interval={0} />
        <YAxis tick={{ fontSize: 12, fill: "#475569" }} allowDecimals={false} />
        <Tooltip contentStyle={{ borderRadius: 8, fontSize: 13 }} formatter={(v: number) => [`${v} səhv`, label]} />
        <Bar dataKey="sayi" radius={[4, 4, 0, 0]}>
          {data.map((_, i) => <rect key={i} fill={COLORS[i % COLORS.length]} />)}
        </Bar>
      </BarChart>
    </ResponsiveContainer>
  );
}

function DayLineChart({ rows, dates }: { rows: PersonRow[]; dates: string[] }) {
  const data = buildDayTotals(rows, dates);
  return (
    <ResponsiveContainer width="100%" height={260}>
      <LineChart data={data} margin={{ top: 10, right: 20, left: 0, bottom: 10 }}>
        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
        <XAxis dataKey="tarix" tick={{ fontSize: 11, fill: "#475569" }} />
        <YAxis tick={{ fontSize: 12, fill: "#475569" }} allowDecimals={false} />
        <Tooltip contentStyle={{ borderRadius: 8, fontSize: 13 }} formatter={(v: number) => [`${v} səhv`, "Günlük cəm"]} />
        <Line type="monotone" dataKey="sayi" stroke="#1d4ed8" strokeWidth={2.5} dot={{ r: 5, fill: "#1d4ed8" }} activeDot={{ r: 7 }} />
      </LineChart>
    </ResponsiveContainer>
  );
}

function DayTable({ rows, dates }: { rows: PersonRow[]; dates: string[] }) {
  const nonEmpty = rows.filter((r) => r.cem > 0);
  const dayTotals = dates.map((_, i) => nonEmpty.reduce((s, r) => s + (r.gunler[i] ?? 0), 0));
  return (
    <div className="overflow-auto rounded-xl border border-slate-200 shadow-sm">
      <table className="min-w-max w-full text-sm">
        <thead>
          <tr className="bg-slate-800 text-white">
            <th className="sticky left-0 z-10 bg-slate-800 px-3 py-2 text-left font-semibold min-w-[180px]">Ad və Soyad</th>
            {dates.map((d) => <th key={d} className="px-2 py-2 text-center font-semibold whitespace-nowrap">{d}</th>)}
            <th className="px-3 py-2 text-center font-bold bg-slate-900">CƏM</th>
          </tr>
        </thead>
        <tbody>
          {nonEmpty.map((row, ri) => (
            <tr key={ri} className={ri % 2 === 0 ? "bg-white" : "bg-slate-50"}>
              <td className="sticky left-0 z-10 bg-inherit px-3 py-1.5 font-medium text-slate-800 whitespace-nowrap border-r border-slate-200">{row.ad.trim()}</td>
              {row.gunler.map((v, di) => (
                <td key={di} className={`px-2 py-1.5 text-center font-semibold ${v && v > 0 ? v >= 3 ? "bg-red-100 text-red-700" : "bg-amber-50 text-amber-700" : "text-slate-300"}`}>
                  {v ?? "—"}
                </td>
              ))}
              <td className="px-3 py-1.5 text-center font-bold text-white bg-slate-700">{row.cem}</td>
            </tr>
          ))}
        </tbody>
        <tfoot>
          <tr className="bg-slate-100 font-bold text-slate-700">
            <td className="sticky left-0 z-10 bg-slate-100 px-3 py-2 border-r border-slate-200">GÜNLÜK CƏM</td>
            {dayTotals.map((t, i) => <td key={i} className={`px-2 py-2 text-center ${t > 0 ? "text-slate-800" : "text-slate-300"}`}>{t > 0 ? t : "—"}</td>)}
            <td className="px-3 py-2 text-center font-bold text-white bg-slate-800">{nonEmpty.reduce((s, r) => s + r.cem, 0)}</td>
          </tr>
        </tfoot>
      </table>
    </div>
  );
}

// ──────────────────────────────────────────────
// KPI Tab
// ──────────────────────────────────────────────
function KpiGauge({ value, label }: { value: number; label: string }) {
  const color = value >= 80 ? "#059669" : value >= 60 ? "#d97706" : "#dc2626";
  const data = [{ value, fill: color }, { value: 100 - value, fill: "#f1f5f9" }];
  return (
    <div className="flex flex-col items-center">
      <div className="relative w-28 h-28">
        <RadialBarChart width={112} height={112} cx={56} cy={56} innerRadius={36} outerRadius={52} startAngle={180} endAngle={-180} data={data} barSize={12}>
          <RadialBar dataKey="value" cornerRadius={6} background={false}>
            {data.map((d, i) => <Cell key={i} fill={d.fill} />)}
          </RadialBar>
        </RadialBarChart>
        <div className="absolute inset-0 flex flex-col items-center justify-center">
          <span className="text-2xl font-extrabold" style={{ color }}>{value}%</span>
        </div>
      </div>
      <p className="text-xs font-semibold text-slate-600 text-center mt-1">{label}</p>
    </div>
  );
}

function KpiTab() {
  const tableRef = useRef<HTMLDivElement>(null);
  const gaugeRef = useRef<HTMLDivElement>(null);
  const allRef = useRef<HTMLDivElement>(null);


  const allPersons: (PersonRow & { bolme: string; workDays: number })[] = [
    ...XASTE_XIDMETLERI.map((r) => ({ ...r, bolme: "Xəstə xidmətləri", workDays: XS_WORKING_DAYS })),
    ...SIGORTA.map((r) => ({ ...r, bolme: "Sığorta", workDays: SIG_WORKING_DAYS })),
  ].sort((a, b) => b.cem - a.cem);

  const kpiBarData = allPersons
    .filter((r) => r.cem > 0)
    .map((r) => ({
      ad: r.ad.trim().split(" ")[0] + " " + (r.ad.trim().split(" ")[1]?.[0] ?? "") + ".",
      perf: personPerf(r.cem, MAX_SCORE),
      sehv: r.cem,
      bolme: r.bolme,
    }));

  return (
    <div className="space-y-8" ref={allRef}>
      {/* KPI Gauge Cards */}
      <div ref={gaugeRef} className="bg-white rounded-xl border border-slate-200 shadow-sm p-6">
        <div className="flex items-center justify-between mb-5">
          <h2 className="text-base font-bold text-slate-800">Ümumi KPI Nəticələri — May 2026</h2>
          <PDFBtn ref={gaugeRef} file="kpi_gostericiler.pdf" title="KPI Göstəriciləri" />
        </div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-6">
          <div className="flex flex-col items-center gap-2">
            <KpiGauge value={overallPerfPct} label="Ümumi Performans" />
          </div>
          <div className="flex flex-col items-center gap-2">
            <KpiGauge value={xsPerfPct} label="Xəstə xidmətləri" />
          </div>
          <div className="flex flex-col items-center gap-2">
            <KpiGauge value={sigPerfPct} label="Sığorta" />
          </div>
          <div className="flex flex-col items-center gap-2">
            <KpiGauge value={targetPct} label="Hədəf Yerinə Yetirmə" />
          </div>
        </div>

        <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mt-6 pt-5 border-t border-slate-100">
          <KpiStatMini label="Ümumi Səhv" value={String(totalErrors)} sub="qeydiyyat" color="red" />
          <KpiStatMini label="Orta Səhv Nisbəti" value={String(avgError)} sub="işçi başına" color="amber" />
          <KpiStatMini label="Xəstə xidmətləri" value={String(xsTotal)} sub="ümumi səhv" color="blue" />
          <KpiStatMini label="Sığorta" value={String(sigTotal)} sub="ümumi səhv" color="teal" />
        </div>
      </div>

      {/* Per-person KPI bar */}
      <ChartCard title="İŞÇİ ÜZRƏ PERFORMANS (%)" file="kpi_ishci_umumluk.pdf" pdfTitle="KPI — İşçi üzrə performans">
        <ResponsiveContainer width="100%" height={320}>
          <BarChart data={kpiBarData} margin={{ top: 10, right: 20, left: 0, bottom: 90 }}>
            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
            <XAxis dataKey="ad" tick={{ fontSize: 10, fill: "#475569" }} angle={-40} textAnchor="end" interval={0} />
            <YAxis domain={[0, 100]} tick={{ fontSize: 11, fill: "#475569" }} tickFormatter={(v) => `${v}%`} />
            <Tooltip contentStyle={{ borderRadius: 8, fontSize: 12 }} formatter={(v: number, n: string) => [n === "perf" ? `${v}%` : v, n === "perf" ? "Performans" : "Səhv sayı"]} />
            <Legend formatter={(v) => v === "perf" ? "Performans %" : "Səhv sayı"} />
            <Bar dataKey="perf" name="perf" radius={[4, 4, 0, 0]}>
              {kpiBarData.map((d, i) => <Cell key={i} fill={d.perf === 100 ? "#059669" : d.perf >= 70 ? "#d97706" : "#dc2626"} />)}
            </Bar>
          </BarChart>
        </ResponsiveContainer>
      </ChartCard>

      {/* Per-person KPI table */}
      <div ref={tableRef} className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
        <div className="flex items-center justify-between mb-4">
          <h3 className="text-sm font-bold text-slate-700 uppercase tracking-wide">İŞÇİ ÜZRƏ KPI CƏDVƏLİ</h3>
          <PDFBtn ref={tableRef} file="kpi_ishci_cedvel.pdf" title="KPI — İşçi üzrə cədvəl" />
        </div>
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr className="bg-slate-800 text-white">
                <th className="px-3 py-2 text-left font-semibold">#</th>
                <th className="px-3 py-2 text-left font-semibold">Ad və Soyad</th>
                <th className="px-3 py-2 text-left font-semibold">Bölmə</th>
                <th className="px-3 py-2 text-center font-semibold">Ümumi Səhv</th>
                <th className="px-3 py-2 text-center font-semibold">Orta Səhv/Gün</th>
                <th className="px-3 py-2 text-center font-semibold">Performans</th>
                <th className="px-3 py-2 text-center font-semibold">Hədəf Yerinə Yetirmə</th>
                <th className="px-3 py-2 text-center font-semibold">Status</th>
              </tr>
            </thead>
            <tbody>
              {allPersons.map((row, i) => {
                const perf = personPerf(row.cem, MAX_SCORE);
                const p = perfLabel(perf);
                const avgPerDay = row.workDays > 0 ? (row.cem / row.workDays).toFixed(2) : "0.00";
                const target = row.cem === 0 ? 100 : Math.max(0, Math.round(((row.workDays - row.cem) / row.workDays) * 100));
                return (
                  <tr key={i} className={i % 2 === 0 ? "bg-white" : "bg-slate-50"}>
                    <td className="px-3 py-2 text-slate-400 text-xs">{i + 1}</td>
                    <td className="px-3 py-2 font-medium text-slate-800 whitespace-nowrap">{row.ad.trim()}</td>
                    <td className="px-3 py-2 text-slate-600 whitespace-nowrap">{row.bolme}</td>
                    <td className="px-3 py-2 text-center">
                      <span className={`inline-block px-2 py-0.5 rounded-full text-xs font-bold ${row.cem === 0 ? "bg-emerald-100 text-emerald-700" : row.cem >= 5 ? "bg-red-100 text-red-700" : "bg-amber-100 text-amber-700"}`}>
                        {row.cem}
                      </span>
                    </td>
                    <td className="px-3 py-2 text-center text-slate-600">{avgPerDay}</td>
                    <td className="px-3 py-2 text-center">
                      <div className="flex items-center gap-2 justify-center">
                        <div className="w-20 h-2 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className="h-2 rounded-full"
                            style={{ width: `${perf}%`, backgroundColor: perf === 100 ? "#059669" : perf >= 70 ? "#d97706" : "#dc2626" }}
                          />
                        </div>
                        <span className="text-xs font-semibold text-slate-700 w-9">{perf}%</span>
                      </div>
                    </td>
                    <td className="px-3 py-2 text-center text-sm font-semibold text-slate-700">{target}%</td>
                    <td className="px-3 py-2 text-center">
                      <span className={`inline-block px-2 py-0.5 rounded-full text-xs font-bold ${p.bg} ${p.color}`}>{p.label}</span>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      <div className="flex justify-end">
        <PDFBtn ref={allRef} file="kpi_tam_hesabat.pdf" title="KPI tam hesabat" size="md" />
      </div>
    </div>
  );
}

function KpiStatMini({ label, value, sub, color }: { label: string; value: string; sub: string; color: "red" | "amber" | "blue" | "teal" }) {
  const bg = { red: "bg-red-50 border-red-200", amber: "bg-amber-50 border-amber-200", blue: "bg-blue-50 border-blue-200", teal: "bg-teal-50 border-teal-200" };
  const txt = { red: "text-red-700", amber: "text-amber-700", blue: "text-blue-700", teal: "text-teal-700" };
  return (
    <div className={`rounded-lg border p-4 ${bg[color]}`}>
      <p className="text-xs font-semibold text-slate-500">{label}</p>
      <p className={`text-3xl font-extrabold ${txt[color]}`}>{value}</p>
      <p className="text-xs text-slate-400 mt-0.5">{sub}</p>
    </div>
  );
}

// ──────────────────────────────────────────────
// Section (Xəstə xidmətləri / Sığorta)
// ──────────────────────────────────────────────
function Section({ rows, dates, label, prefix }: { rows: PersonRow[]; dates: string[]; label: string; prefix: string }) {
  const bothRef = useRef<HTMLDivElement>(null);
  return (
    <div className="space-y-8">
      <div>
        <h2 className="text-base font-bold text-slate-700 mb-3">Gün üzrə səhv qeydiyyat cədvəli</h2>
        <DayTable rows={rows} dates={dates} />
      </div>
      <div ref={bothRef} className="grid md:grid-cols-2 gap-6">
        <ChartCard title="İŞÇİ ÜZRƏ" file={`${prefix}_ishci.pdf`} pdfTitle={`${label} — İşçi üzrə`}>
          <PersonBarChart rows={rows} label="İşçi üzrə səhv" />
        </ChartCard>
        <ChartCard title="GÜNLÜK DİNAMİKA" file={`${prefix}_gunluk.pdf`} pdfTitle={`${label} — Günlük dinamika`}>
          <DayLineChart rows={rows} dates={dates} />
        </ChartCard>
      </div>
      <div className="flex justify-end">
        <PDFBtn ref={bothRef} file={`${prefix}_butun_qrafik.pdf`} title={`${label} — Bütün qrafiklər`} size="md" />
      </div>
    </div>
  );
}

// ──────────────────────────────────────────────
// Aylıq xülasə
// ──────────────────────────────────────────────
function Summary() {
  const xPersons = buildPersonTotals(XASTE_XIDMETLERI);
  const sPersons = buildPersonTotals(SIGORTA);
  const bolmeData = [
    { bolme: "Xəstə xidmətləri", sayi: xsTotal, nefer: xsActive.length },
    { bolme: "Sığorta", sayi: sigTotal, nefer: sigActive.length },
  ];
  const allRef = useRef<HTMLDivElement>(null);

  return (
    <div className="space-y-8" ref={allRef}>
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
        {[
          { label: "Xəstə xidmətləri — Ümumi", value: xsTotal, color: "bg-blue-600" },
          { label: "Sığorta — Ümumi", value: sigTotal, color: "bg-teal-600" },
          { label: "Xəstə xidmətləri — İşçi", value: xsActive.length, color: "bg-indigo-600" },
          { label: "Sığorta — İşçi", value: sigActive.length, color: "bg-violet-600" },
        ].map((c, i) => (
          <div key={i} className={`${c.color} rounded-xl p-5 text-white shadow-sm`}>
            <p className="text-xs font-semibold uppercase tracking-wide opacity-75">{c.label}</p>
            <p className="text-4xl font-bold mt-1">{c.value}</p>
          </div>
        ))}
      </div>

      <div className="grid md:grid-cols-2 gap-6">
        {[
          { label: "Xəstə xidmətləri", persons: xPersons, total: xsTotal, high: 5, mid: 3 },
          { label: "Sığorta", persons: sPersons, total: sigTotal, high: 3, mid: 2 },
        ].map(({ label, persons, total, high, mid }) => (
          <div key={label} className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
            <h3 className="text-sm font-bold text-slate-600 uppercase tracking-wide mb-4">May cəmi — {label}</h3>
            <table className="w-full text-sm">
              <thead>
                <tr className="border-b border-slate-200">
                  <th className="text-left py-1.5 font-semibold text-slate-700">#</th>
                  <th className="text-left py-1.5 font-semibold text-slate-700">Ad və Soyad</th>
                  <th className="text-right py-1.5 font-semibold text-slate-700">Səhv sayı</th>
                </tr>
              </thead>
              <tbody>
                {persons.map((p, i) => (
                  <tr key={i} className="border-b border-slate-100">
                    <td className="py-1.5 text-slate-400 text-xs">{i + 1}</td>
                    <td className="py-1.5 text-slate-800">{p.ad}</td>
                    <td className="py-1.5 text-right">
                      <span className={`inline-block px-2 py-0.5 rounded-full text-xs font-bold ${p.sayi >= high ? "bg-red-100 text-red-700" : p.sayi >= mid ? "bg-amber-100 text-amber-700" : "bg-blue-100 text-blue-700"}`}>
                        {p.sayi}
                      </span>
                    </td>
                  </tr>
                ))}
                <tr className="bg-slate-50">
                  <td colSpan={2} className="py-2 font-bold text-slate-700">CƏM</td>
                  <td className="py-2 text-right font-bold text-slate-900">{total}</td>
                </tr>
              </tbody>
            </table>
          </div>
        ))}
      </div>

      <ChartCard title="BÖLMƏ MÜQAYİSƏSİ" file="xulase_bolme.pdf" pdfTitle="Aylıq xülasə — Bölmə müqayisəsi">
        <ResponsiveContainer width="100%" height={260}>
          <BarChart data={bolmeData} margin={{ top: 10, right: 30, left: 0, bottom: 10 }}>
            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
            <XAxis dataKey="bolme" tick={{ fontSize: 13, fill: "#475569" }} />
            <YAxis tick={{ fontSize: 12, fill: "#475569" }} allowDecimals={false} />
            <Tooltip contentStyle={{ borderRadius: 8, fontSize: 13 }} formatter={(v: number, name: string) => [v, name === "sayi" ? "Ümumi səhv" : "İşçi sayı"]} />
            <Legend formatter={(v) => v === "sayi" ? "Ümumi səhv" : "İşçi sayı"} />
            <Bar dataKey="sayi" fill="#1d4ed8" radius={[4, 4, 0, 0]} name="sayi" />
            <Bar dataKey="nefer" fill="#0891b2" radius={[4, 4, 0, 0]} name="nefer" />
          </BarChart>
        </ResponsiveContainer>
      </ChartCard>

      <ChartCard title="XƏSTƏ XİDMƏTLƏRİ — İŞÇİ ÜZRƏ" file="xulase_xs_ishci.pdf" pdfTitle="Aylıq xülasə — Xəstə xidmətləri işçi üzrə">
        <PersonBarChart rows={XASTE_XIDMETLERI} label="Səhv sayı" />
      </ChartCard>

      <ChartCard title="SİĞORTA — İŞÇİ ÜZRƏ" file="xulase_sig_ishci.pdf" pdfTitle="Aylıq xülasə — Sığorta işçi üzrə">
        <PersonBarChart rows={SIGORTA} label="Səhv sayı" />
      </ChartCard>

      <div className="flex justify-end">
        <PDFBtn ref={allRef} file="xulase_tam_hesabat.pdf" title="Aylıq xülasə tam hesabat" size="md" />
      </div>
    </div>
  );
}

// ──────────────────────────────────────────────
// Export helpers
// ──────────────────────────────────────────────
function exportExcel() {
  const wb = XLSX.utils.book_new();
  const xH = ["Ad və Soyad", ...XS_DATES, "May cəmi"];
  const xB = XASTE_XIDMETLERI.filter((r) => r.cem > 0).map((r) => [r.ad.trim(), ...r.gunler.map((v) => v ?? 0), r.cem]);
  const xF = ["GÜNLÜK CƏM", ...XS_DATES.map((_, i) => XASTE_XIDMETLERI.reduce((s, r) => s + (r.gunler[i] ?? 0), 0)), xsTotal];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Xəstə xidmətləri — May 2026"], xH, ...xB, xF]), "Xəstə xidmətləri");
  const sH = ["Ad və Soyad", ...SIGORTA_DATES, "May cəmi"];
  const sB = SIGORTA.map((r) => [r.ad.trim(), ...r.gunler.map((v) => v ?? 0), r.cem]);
  const sF = ["GÜNLÜK CƏM", ...SIGORTA_DATES.map((_, i) => SIGORTA.reduce((s, r) => s + (r.gunler[i] ?? 0), 0)), sigTotal];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Sığorta — May 2026"], sH, ...sB, sF]), "Sığorta");
  const kH = [["Ad və Soyad", "Bölmə", "İş günü", "Ümumi Səhv", "Orta Səhv/Gün", "Performans %", "Hədəf Yerinə Yetirmə %", "Status"]];
  const kB = [
    ...XASTE_XIDMETLERI.map((r) => {
      const p = personPerf(r.cem, MAX_SCORE);
      return [r.ad.trim(), "Xəstə xidmətləri", XS_WORKING_DAYS, r.cem, (r.cem / XS_WORKING_DAYS).toFixed(2), p, r.cem === 0 ? 100 : Math.max(0, Math.round(((XS_WORKING_DAYS - r.cem) / XS_WORKING_DAYS) * 100)), perfLabel(p).label];
    }),
    ...SIGORTA.map((r) => {
      const p = personPerf(r.cem, MAX_SCORE);
      return [r.ad.trim(), "Sığorta", SIG_WORKING_DAYS, r.cem, (r.cem / SIG_WORKING_DAYS).toFixed(2), p, r.cem === 0 ? 100 : Math.max(0, Math.round(((SIG_WORKING_DAYS - r.cem) / SIG_WORKING_DAYS) * 100)), perfLabel(p).label];
    }),
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([...kH, ...kB]), "KPI");
  XLSX.writeFile(wb, "Sehv_Qeydiyyat_May_2026.xlsx");
}

function exportTablesPDF() {
  const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a3" });
  doc.setFont("helvetica", "bold"); doc.setFontSize(13);
  doc.text("May 2026 — Ambulator kartlarda sehv aparilmis qeydiyyatlar", 14, 16);
  doc.setFontSize(10); doc.text("Xeste xidmetleri", 14, 26);
  const xH = ["Ad ve Soyad", ...XS_DATES, "CEM"];
  const xB = XASTE_XIDMETLERI.filter((r) => r.cem > 0).map((r) => [r.ad.trim(), ...r.gunler.map((v) => (v ? String(v) : "")), String(r.cem)]);
  xB.push(["GUNLUK CEM", ...XS_DATES.map((_, i) => String(XASTE_XIDMETLERI.reduce((s, r) => s + (r.gunler[i] ?? 0), 0) || "")), String(xsTotal)]);
  autoTable(doc, { head: [xH], body: xB, startY: 30, styles: { fontSize: 7, cellPadding: 1.5 }, headStyles: { fillColor: [30, 64, 175], textColor: 255, fontStyle: "bold" }, alternateRowStyles: { fillColor: [248, 250, 252] } });
  const y2 = (doc as any).lastAutoTable.finalY + 10;
  doc.text("Sigorta", 14, y2);
  const sH = ["Ad ve Soyad", ...SIGORTA_DATES, "CEM"];
  const sB = SIGORTA.map((r) => [r.ad.trim(), ...r.gunler.map((v) => (v ? String(v) : "")), String(r.cem)]);
  sB.push(["GUNLUK CEM", ...SIGORTA_DATES.map((_, i) => String(SIGORTA.reduce((s, r) => s + (r.gunler[i] ?? 0), 0) || "")), String(sigTotal)]);
  autoTable(doc, { head: [sH], body: sB, startY: y2 + 4, styles: { fontSize: 7, cellPadding: 1.5 }, headStyles: { fillColor: [8, 145, 178], textColor: 255, fontStyle: "bold" }, alternateRowStyles: { fillColor: [240, 253, 254] } });
  doc.save("Sehv_Qeydiyyat_May_2026_Cedvel.pdf");
}

// ──────────────────────────────────────────────
// Root
// ──────────────────────────────────────────────
export default function Dashboard() {
  const [tab, setTab] = useState<Tab>("kpi");
  const tabs: { id: Tab; label: string }[] = [
    { id: "kpi", label: "KPI Nəticələri" },
    { id: "xaste", label: "Xəstə xidmətləri" },
    { id: "sigorta", label: "Sığorta" },
    { id: "xulase", label: "Aylıq xülasə" },
  ];

  return (
    <div className="min-h-screen bg-slate-50">
      <header className="bg-slate-900 text-white px-6 py-5 shadow-lg">
        <div className="max-w-[1400px] mx-auto flex items-start justify-between gap-4">
          <div>
            <p className="text-xs font-semibold uppercase tracking-widest text-slate-400 mb-1">May 2026</p>
            <h1 className="text-xl font-bold leading-tight max-w-2xl">
              Eyni gün fərqli Ambulator kartlarda səhv aparılmış qeydiyyatlar
            </h1>
          </div>
          <div className="flex gap-2 shrink-0">
            <button onClick={exportExcel} className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-500 transition text-white text-sm font-semibold px-4 py-2 rounded-lg shadow">
              <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" /></svg>
              Excel
            </button>
            <button onClick={exportTablesPDF} className="flex items-center gap-2 bg-red-800 hover:bg-red-700 transition text-white text-sm font-semibold px-4 py-2 rounded-lg shadow">
              <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" /></svg>
              Cədvəl PDF
            </button>
          </div>
        </div>
      </header>

      <div className="max-w-[1400px] mx-auto px-4 py-6">
        <div className="flex border-b border-slate-200 mb-6 gap-1">
          {tabs.map((t) => (
            <button
              key={t.id}
              onClick={() => setTab(t.id)}
              className={`px-5 py-2.5 text-sm font-semibold rounded-t-lg transition border-b-2 -mb-px ${tab === t.id ? "border-blue-600 text-blue-700 bg-white" : "border-transparent text-slate-500 hover:text-slate-700"}`}
            >
              {t.label}
            </button>
          ))}
        </div>

        {tab === "kpi" && <KpiTab />}
        {tab === "xaste" && <Section rows={XASTE_XIDMETLERI} dates={XS_DATES} label="Xəstə xidmətləri" prefix="xaste" />}
        {tab === "sigorta" && <Section rows={SIGORTA} dates={SIGORTA_DATES} label="Sığorta" prefix="sigorta" />}
        {tab === "xulase" && <Summary />}
      </div>
    </div>
  );
}

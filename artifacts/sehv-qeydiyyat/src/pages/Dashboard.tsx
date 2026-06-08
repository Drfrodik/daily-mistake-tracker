import { useState, useRef } from "react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  LineChart, Line, Legend,
} from "recharts";
import {
  TITLE, XS_DATES, XASTE_XIDMETLERI, SIGORTA_DATES, SIGORTA, type PersonRow,
} from "@/data/data";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import html2canvas from "html2canvas";

type Tab = "xaste" | "sigorta" | "xulase";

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

async function captureAndDownloadPDF(
  containerRef: React.RefObject<HTMLDivElement | null>,
  fileName: string,
  title: string
) {
  if (!containerRef.current) return;
  const canvas = await html2canvas(containerRef.current, {
    scale: 2,
    backgroundColor: "#ffffff",
    useCORS: true,
    logging: false,
  });
  const imgData = canvas.toDataURL("image/png");
  const pdf = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
  const pageW = pdf.internal.pageSize.getWidth();
  const pageH = pdf.internal.pageSize.getHeight();
  const margin = 12;
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(11);
  pdf.setTextColor(30, 64, 175);
  pdf.text("May 2026 — Ambulator kartlarda sehv aparilmis qeydiyyatlar", margin, 12);
  pdf.setFontSize(9);
  pdf.setTextColor(100, 116, 139);
  pdf.text(title, margin, 19);
  const imgW = pageW - margin * 2;
  const imgH = (canvas.height / canvas.width) * imgW;
  const maxH = pageH - 28;
  const finalH = imgH > maxH ? maxH : imgH;
  pdf.addImage(imgData, "PNG", margin, 24, imgW, finalH);
  pdf.save(fileName);
}

function DownloadChartPDFButton({
  containerRef,
  fileName,
  title,
}: {
  containerRef: React.RefObject<HTMLDivElement | null>;
  fileName: string;
  title: string;
}) {
  const [loading, setLoading] = useState(false);
  const handle = async () => {
    setLoading(true);
    await captureAndDownloadPDF(containerRef, fileName, title);
    setLoading(false);
  };
  return (
    <button
      onClick={handle}
      disabled={loading}
      className="flex items-center gap-1.5 bg-red-700 hover:bg-red-600 disabled:opacity-60 transition text-white text-xs font-semibold px-3 py-1.5 rounded-lg shadow"
    >
      {loading ? (
        <svg className="w-3.5 h-3.5 animate-spin" fill="none" viewBox="0 0 24 24">
          <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
          <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8v8H4z" />
        </svg>
      ) : (
        <svg className="w-3.5 h-3.5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
          <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
        </svg>
      )}
      {loading ? "Hazırlanır..." : "PDF yüklə"}
    </button>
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
            <th className="sticky left-0 z-10 bg-slate-800 px-3 py-2 text-left font-semibold min-w-[180px]">
              Ad və Soyad
            </th>
            {dates.map((d) => (
              <th key={d} className="px-2 py-2 text-center font-semibold whitespace-nowrap">
                {d}
              </th>
            ))}
            <th className="px-3 py-2 text-center font-bold bg-slate-900">CƏM</th>
          </tr>
        </thead>
        <tbody>
          {nonEmpty.map((row, ri) => (
            <tr key={ri} className={ri % 2 === 0 ? "bg-white" : "bg-slate-50"}>
              <td className="sticky left-0 z-10 bg-inherit px-3 py-1.5 font-medium text-slate-800 whitespace-nowrap border-r border-slate-200">
                {row.ad.trim()}
              </td>
              {row.gunler.map((v, di) => (
                <td
                  key={di}
                  className={`px-2 py-1.5 text-center font-semibold ${
                    v && v > 0
                      ? v >= 3
                        ? "bg-red-100 text-red-700"
                        : "bg-amber-50 text-amber-700"
                      : "text-slate-300"
                  }`}
                >
                  {v ?? "—"}
                </td>
              ))}
              <td className="px-3 py-1.5 text-center font-bold text-white bg-slate-700">
                {row.cem}
              </td>
            </tr>
          ))}
        </tbody>
        <tfoot>
          <tr className="bg-slate-100 font-bold text-slate-700">
            <td className="sticky left-0 z-10 bg-slate-100 px-3 py-2 border-r border-slate-200">
              GÜNLÜK CƏM
            </td>
            {dayTotals.map((t, i) => (
              <td key={i} className={`px-2 py-2 text-center ${t > 0 ? "text-slate-800" : "text-slate-300"}`}>
                {t > 0 ? t : "—"}
              </td>
            ))}
            <td className="px-3 py-2 text-center font-bold text-white bg-slate-800">
              {nonEmpty.reduce((s, r) => s + r.cem, 0)}
            </td>
          </tr>
        </tfoot>
      </table>
    </div>
  );
}

function PersonBarChart({ rows }: { rows: PersonRow[] }) {
  const data = buildPersonTotals(rows);
  return (
    <ResponsiveContainer width="100%" height={300}>
      <BarChart data={data} margin={{ top: 10, right: 20, left: 0, bottom: 80 }}>
        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
        <XAxis
          dataKey="ad"
          tick={{ fontSize: 11, fill: "#475569" }}
          angle={-35}
          textAnchor="end"
          interval={0}
        />
        <YAxis tick={{ fontSize: 12, fill: "#475569" }} allowDecimals={false} />
        <Tooltip
          contentStyle={{ borderRadius: 8, border: "1px solid #e2e8f0", fontSize: 13 }}
          formatter={(v: number) => [`${v} səhv`, "Səhv sayı"]}
        />
        <Bar dataKey="sayi" radius={[4, 4, 0, 0]}>
          {data.map((_, i) => (
            <rect key={i} fill={COLORS[i % COLORS.length]} />
          ))}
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
        <Tooltip
          contentStyle={{ borderRadius: 8, border: "1px solid #e2e8f0", fontSize: 13 }}
          formatter={(v: number) => [`${v} səhv`, "Günlük cəm"]}
        />
        <Line
          type="monotone"
          dataKey="sayi"
          stroke="#1d4ed8"
          strokeWidth={2.5}
          dot={{ r: 5, fill: "#1d4ed8" }}
          activeDot={{ r: 7 }}
        />
      </LineChart>
    </ResponsiveContainer>
  );
}

function ChartCard({
  title,
  children,
  pdfFileName,
  pdfTitle,
}: {
  title: string;
  children: React.ReactNode;
  pdfFileName: string;
  pdfTitle: string;
}) {
  const ref = useRef<HTMLDivElement>(null);
  return (
    <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
      <div className="flex items-center justify-between mb-4">
        <h3 className="text-sm font-bold text-slate-600 uppercase tracking-wide">{title}</h3>
        <DownloadChartPDFButton containerRef={ref} fileName={pdfFileName} title={pdfTitle} />
      </div>
      <div ref={ref} className="bg-white">
        {children}
      </div>
    </div>
  );
}

function SectionWithCharts({
  rows,
  dates,
  sectionLabel,
  prefix,
}: {
  rows: PersonRow[];
  dates: string[];
  sectionLabel: string;
  prefix: string;
}) {
  const barRef = useRef<HTMLDivElement>(null);
  const lineRef = useRef<HTMLDivElement>(null);
  const bothRef = useRef<HTMLDivElement>(null);

  return (
    <div className="space-y-8">
      <div>
        <h2 className="text-base font-bold text-slate-700 mb-3">
          Gün üzrə səhv qeydiyyat cədvəli
        </h2>
        <DayTable rows={rows} dates={dates} />
      </div>

      <div ref={bothRef} className="grid md:grid-cols-2 gap-6">
        <ChartCard
          title="İşçi üzrə aylıq səhv sayı"
          pdfFileName={`${prefix}_ishci_grafik.pdf`}
          pdfTitle={`${sectionLabel} — İşçi üzrə aylıq səhv sayı`}
        >
          <PersonBarChart rows={rows} />
        </ChartCard>

        <ChartCard
          title="Günlük ümumi səhv dinamikası"
          pdfFileName={`${prefix}_gunluk_grafik.pdf`}
          pdfTitle={`${sectionLabel} — Günlük ümumi səhv dinamikası`}
        >
          <DayLineChart rows={rows} dates={dates} />
        </ChartCard>
      </div>

      <AllChartsPDFButton bothRef={bothRef} prefix={prefix} sectionLabel={sectionLabel} />
    </div>
  );
}

function AllChartsPDFButton({
  bothRef,
  prefix,
  sectionLabel,
}: {
  bothRef: React.RefObject<HTMLDivElement | null>;
  prefix: string;
  sectionLabel: string;
}) {
  const [loading, setLoading] = useState(false);
  const handle = async () => {
    setLoading(true);
    await captureAndDownloadPDF(
      bothRef,
      `${prefix}_butun_qrafiklər.pdf`,
      `${sectionLabel} — Bütün qrafiklər`
    );
    setLoading(false);
  };
  return (
    <div className="flex justify-end">
      <button
        onClick={handle}
        disabled={loading}
        className="flex items-center gap-2 bg-red-700 hover:bg-red-600 disabled:opacity-60 transition text-white text-sm font-semibold px-4 py-2 rounded-lg shadow"
      >
        {loading ? (
          <svg className="w-4 h-4 animate-spin" fill="none" viewBox="0 0 24 24">
            <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
            <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8v8H4z" />
          </svg>
        ) : (
          <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
            <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
          </svg>
        )}
        {loading ? "Hazırlanır..." : "Bütün qrafikləri PDF yüklə"}
      </button>
    </div>
  );
}

function SummarySection() {
  const xTotal = XASTE_XIDMETLERI.reduce((s, r) => s + r.cem, 0);
  const sTotal = SIGORTA.reduce((s, r) => s + r.cem, 0);
  const xPersons = buildPersonTotals(XASTE_XIDMETLERI);
  const sPersons = buildPersonTotals(SIGORTA);
  const combinedData = [
    { bolme: "Xəstə xidmətləri", sayi: xTotal, nefer: XASTE_XIDMETLERI.filter((r) => r.cem > 0).length },
    { bolme: "Sığorta", sayi: sTotal, nefer: SIGORTA.filter((r) => r.cem > 0).length },
  ];

  const statsRef = useRef<HTMLDivElement>(null);
  const tablesRef = useRef<HTMLDivElement>(null);
  const compareRef = useRef<HTMLDivElement>(null);
  const allRef = useRef<HTMLDivElement>(null);

  return (
    <div className="space-y-8" ref={allRef}>
      <div ref={statsRef} className="grid grid-cols-2 gap-5 md:grid-cols-4 bg-white p-4 rounded-xl">
        <StatCard label="Ümumi Xəstə xidmətləri" value={xTotal} color="blue" />
        <StatCard label="Ümumi Sığorta" value={sTotal} color="teal" />
        <StatCard label="Xəstə xidmətlərindəki işçi" value={xPersons.length} color="indigo" />
        <StatCard label="Sığortadakı işçi" value={sPersons.length} color="violet" />
      </div>

      <div ref={tablesRef} className="grid md:grid-cols-2 gap-6">
        <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
          <h3 className="text-sm font-bold text-slate-600 uppercase tracking-wide mb-4">
            May cəmi — Xəstə xidmətləri
          </h3>
          <table className="w-full text-sm">
            <thead>
              <tr className="border-b border-slate-200">
                <th className="text-left py-1.5 font-semibold text-slate-700">#</th>
                <th className="text-left py-1.5 font-semibold text-slate-700">Ad və Soyad</th>
                <th className="text-right py-1.5 font-semibold text-slate-700">Səhv sayı</th>
              </tr>
            </thead>
            <tbody>
              {xPersons.map((p, i) => (
                <tr key={i} className="border-b border-slate-100">
                  <td className="py-1.5 text-slate-400 text-xs">{i + 1}</td>
                  <td className="py-1.5 text-slate-800">{p.ad}</td>
                  <td className="py-1.5 text-right">
                    <span className={`inline-block px-2 py-0.5 rounded-full text-xs font-bold ${p.sayi >= 5 ? "bg-red-100 text-red-700" : p.sayi >= 3 ? "bg-amber-100 text-amber-700" : "bg-blue-100 text-blue-700"}`}>
                      {p.sayi}
                    </span>
                  </td>
                </tr>
              ))}
              <tr className="bg-slate-50">
                <td colSpan={2} className="py-2 font-bold text-slate-700">CƏM</td>
                <td className="py-2 text-right font-bold text-slate-900">{xTotal}</td>
              </tr>
            </tbody>
          </table>
        </div>

        <div className="bg-white rounded-xl border border-slate-200 shadow-sm p-5">
          <h3 className="text-sm font-bold text-slate-600 uppercase tracking-wide mb-4">
            May cəmi — Sığorta
          </h3>
          <table className="w-full text-sm">
            <thead>
              <tr className="border-b border-slate-200">
                <th className="text-left py-1.5 font-semibold text-slate-700">#</th>
                <th className="text-left py-1.5 font-semibold text-slate-700">Ad və Soyad</th>
                <th className="text-right py-1.5 font-semibold text-slate-700">Səhv sayı</th>
              </tr>
            </thead>
            <tbody>
              {sPersons.map((p, i) => (
                <tr key={i} className="border-b border-slate-100">
                  <td className="py-1.5 text-slate-400 text-xs">{i + 1}</td>
                  <td className="py-1.5 text-slate-800">{p.ad}</td>
                  <td className="py-1.5 text-right">
                    <span className={`inline-block px-2 py-0.5 rounded-full text-xs font-bold ${p.sayi >= 3 ? "bg-red-100 text-red-700" : "bg-blue-100 text-blue-700"}`}>
                      {p.sayi}
                    </span>
                  </td>
                </tr>
              ))}
              <tr className="bg-slate-50">
                <td colSpan={2} className="py-2 font-bold text-slate-700">CƏM</td>
                <td className="py-2 text-right font-bold text-slate-900">{sTotal}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <ChartCard
        title="Bölmə müqayisəsi"
        pdfFileName="xulase_bolme_muqayisesi.pdf"
        pdfTitle="Aylıq xülasə — Bölmə müqayisəsi"
      >
        <ResponsiveContainer width="100%" height={260}>
          <BarChart data={combinedData} margin={{ top: 10, right: 30, left: 0, bottom: 10 }}>
            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
            <XAxis dataKey="bolme" tick={{ fontSize: 13, fill: "#475569" }} />
            <YAxis tick={{ fontSize: 12, fill: "#475569" }} allowDecimals={false} />
            <Tooltip contentStyle={{ borderRadius: 8, fontSize: 13 }} formatter={(v: number, name: string) => [v, name === "sayi" ? "Ümumi səhv" : "İşçi sayı"]} />
            <Legend formatter={(v) => (v === "sayi" ? "Ümumi səhv" : "İşçi sayı")} />
            <Bar dataKey="sayi" fill="#1d4ed8" radius={[4, 4, 0, 0]} name="sayi" />
            <Bar dataKey="nefer" fill="#0891b2" radius={[4, 4, 0, 0]} name="nefer" />
          </BarChart>
        </ResponsiveContainer>
      </ChartCard>

      <ChartCard
        title="Xəstə xidmətləri — işçi üzrə"
        pdfFileName="xulase_xaste_ishci.pdf"
        pdfTitle="Aylıq xülasə — Xəstə xidmətləri işçi üzrə"
      >
        <PersonBarChart rows={XASTE_XIDMETLERI} />
      </ChartCard>

      <ChartCard
        title="Sığorta — işçi üzrə"
        pdfFileName="xulase_sigorta_ishci.pdf"
        pdfTitle="Aylıq xülasə — Sığorta işçi üzrə"
      >
        <PersonBarChart rows={SIGORTA} />
      </ChartCard>

      <AllChartsPDFButton bothRef={allRef} prefix="xulase_hamisi" sectionLabel="Aylıq xülasə" />
    </div>
  );
}

function StatCard({ label, value, color }: { label: string; value: number; color: "blue" | "teal" | "indigo" | "violet" }) {
  const styles = { blue: "bg-blue-600", teal: "bg-teal-600", indigo: "bg-indigo-600", violet: "bg-violet-600" };
  return (
    <div className={`${styles[color]} rounded-xl p-5 text-white shadow-sm`}>
      <p className="text-xs font-semibold uppercase tracking-wide opacity-80">{label}</p>
      <p className="text-4xl font-bold mt-1">{value}</p>
    </div>
  );
}

function exportExcel() {
  const wb = XLSX.utils.book_new();
  const xHeader = ["Ad və Soyad", ...XS_DATES, "May cəmi"];
  const xRows = XASTE_XIDMETLERI.filter((r) => r.cem > 0).map((r) => [r.ad.trim(), ...r.gunler.map((v) => v ?? 0), r.cem]);
  const xFooter = ["GÜNLÜK CƏM", ...XS_DATES.map((_, i) => XASTE_XIDMETLERI.reduce((s, r) => s + (r.gunler[i] ?? 0), 0)), XASTE_XIDMETLERI.reduce((s, r) => s + r.cem, 0)];
  const wsX = XLSX.utils.aoa_to_sheet([["May 2026 — Eyni gün fərqli Ambulator kartlarda səhv aparılmış qeydiyyatlar"], ["Xəstə xidmətləri"], xHeader, ...xRows, xFooter]);
  XLSX.utils.book_append_sheet(wb, wsX, "Xəstə xidmətləri");
  const sHeader = ["Ad və Soyad", ...SIGORTA_DATES, "May cəmi"];
  const sRows = SIGORTA.map((r) => [r.ad.trim(), ...r.gunler.map((v) => v ?? 0), r.cem]);
  const sFooter = ["GÜNLÜK CƏM", ...SIGORTA_DATES.map((_, i) => SIGORTA.reduce((s, r) => s + (r.gunler[i] ?? 0), 0)), SIGORTA.reduce((s, r) => s + r.cem, 0)];
  const wsS = XLSX.utils.aoa_to_sheet([["May 2026 — Eyni gün fərqli Ambulator kartlarda səhv aparılmış qeydiyyatlar"], ["Sığorta"], sHeader, ...sRows, sFooter]);
  XLSX.utils.book_append_sheet(wb, wsS, "Sığorta");
  const xSum = [["Ad və Soyad", "Bölmə", "May cəmi Səhv qeydiyyat"]];
  XASTE_XIDMETLERI.filter((r) => r.cem > 0).forEach((r) => xSum.push([r.ad.trim(), "Xəstə xidmətləri", String(r.cem)]));
  SIGORTA.forEach((r) => xSum.push([r.ad.trim(), "Sığorta", String(r.cem)]));
  const wsSum = XLSX.utils.aoa_to_sheet(xSum);
  XLSX.utils.book_append_sheet(wb, wsSum, "Aylıq xülasə");
  XLSX.writeFile(wb, "Sehv_Qeydiyyat_May_2026.xlsx");
}

function exportTablesPDF() {
  const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a3" });
  doc.setFont("helvetica", "bold");
  doc.setFontSize(13);
  doc.text("May 2026 — Ambulator kartlarda sehv aparilmis qeydiyyatlar", 14, 16);
  doc.setFontSize(10);
  doc.text("Xeste xidmetleri", 14, 26);
  const xHeader = ["Ad ve Soyad", ...XS_DATES, "CEM"];
  const xBody = XASTE_XIDMETLERI.filter((r) => r.cem > 0).map((r) => [r.ad.trim(), ...r.gunler.map((v) => (v ? String(v) : "")), String(r.cem)]);
  xBody.push(["GUNLUK CEM", ...XS_DATES.map((_, i) => String(XASTE_XIDMETLERI.reduce((s, r) => s + (r.gunler[i] ?? 0), 0) || "")), String(XASTE_XIDMETLERI.reduce((s, r) => s + r.cem, 0))]);
  autoTable(doc, { head: [xHeader], body: xBody, startY: 30, styles: { fontSize: 7, cellPadding: 1.5 }, headStyles: { fillColor: [30, 64, 175], textColor: 255, fontStyle: "bold" }, alternateRowStyles: { fillColor: [248, 250, 252] } });
  const afterX = (doc as any).lastAutoTable.finalY + 10;
  doc.setFontSize(10);
  doc.text("Sigorta", 14, afterX);
  const sHeader = ["Ad ve Soyad", ...SIGORTA_DATES, "CEM"];
  const sBody = SIGORTA.map((r) => [r.ad.trim(), ...r.gunler.map((v) => (v ? String(v) : "")), String(r.cem)]);
  sBody.push(["GUNLUK CEM", ...SIGORTA_DATES.map((_, i) => String(SIGORTA.reduce((s, r) => s + (r.gunler[i] ?? 0), 0) || "")), String(SIGORTA.reduce((s, r) => s + r.cem, 0))]);
  autoTable(doc, { head: [sHeader], body: sBody, startY: afterX + 4, styles: { fontSize: 7, cellPadding: 1.5 }, headStyles: { fillColor: [8, 145, 178], textColor: 255, fontStyle: "bold" }, alternateRowStyles: { fillColor: [240, 253, 254] } });
  doc.save("Sehv_Qeydiyyat_May_2026_Cedvel.pdf");
}

export default function Dashboard() {
  const [tab, setTab] = useState<Tab>("xaste");
  const tabs: { id: Tab; label: string }[] = [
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
            <button
              onClick={exportExcel}
              className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-500 transition text-white text-sm font-semibold px-4 py-2 rounded-lg shadow"
            >
              <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
              </svg>
              Excel
            </button>
            <button
              onClick={exportTablesPDF}
              className="flex items-center gap-2 bg-red-800 hover:bg-red-700 transition text-white text-sm font-semibold px-4 py-2 rounded-lg shadow"
            >
              <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
              </svg>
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
              className={`px-5 py-2.5 text-sm font-semibold rounded-t-lg transition border-b-2 -mb-px ${
                tab === t.id
                  ? "border-blue-600 text-blue-700 bg-white"
                  : "border-transparent text-slate-500 hover:text-slate-700"
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>

        {tab === "xaste" && (
          <SectionWithCharts
            rows={XASTE_XIDMETLERI}
            dates={XS_DATES}
            sectionLabel="Xəstə xidmətləri"
            prefix="xaste"
          />
        )}
        {tab === "sigorta" && (
          <SectionWithCharts
            rows={SIGORTA}
            dates={SIGORTA_DATES}
            sectionLabel="Sığorta"
            prefix="sigorta"
          />
        )}
        {tab === "xulase" && <SummarySection />}
      </div>
    </div>
  );
}

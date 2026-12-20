import { useRef, useState } from 'react';
import {
  ChevronDown,
  ChevronUp,
  FileDown,
  FileSpreadsheet,
  Link2,
  Loader2,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  COMPANY_INFO,
  type AnalyticalTableReport,
  type BudgetGrowthSettings,
  type IngestionStats,
  type PayrollSettings,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline4Output,
  type Pipeline5Output,
} from '../types/finance';
import { PrintHeader } from './PrintHeader';
import {
  exportAllAnalyticalReportsExcel,
  exportPipeline5Excel,
  exportSingleAnalyticalReportExcel,
} from '../utils/excelExport';
import {
  exportAllAnalyticalReportsPdf,
  exportSingleAnalyticalReportPdf,
} from '../utils/pdfExport';

interface Pipeline5ViewProps {
  p1: Pipeline1Output;
  p2: Pipeline2Output;
  p4: Pipeline4Output;
  p5: Pipeline5Output;
  budgetSettings: BudgetGrowthSettings;
  payrollSettings: PayrollSettings;
  customReports: AnalyticalTableReport[];
  uploadedReports: AnalyticalTableReport[];
  uploadedStats?: IngestionStats;
  yearLabel: string;
  onUpdateBudgetSettings: (patch: Partial<BudgetGrowthSettings>) => void;
  onUploadFile: (file: File) => Promise<void>;
  onClearUploadedReports: () => void;
  onNotify: (msg: string, isError?: boolean) => void;
}

const fmt = (n: number) => Math.round(n).toLocaleString('en-US');

export function Pipeline5View({
  p1,
  p2,
  p4,
  p5,
  budgetSettings,
  payrollSettings,
  customReports,
  uploadedReports,
  uploadedStats,
  yearLabel,
  onUpdateBudgetSettings,
  onUploadFile,
  onClearUploadedReports,
  onNotify,
}: Pipeline5ViewProps) {
  const fileRef = useRef<HTMLInputElement>(null);
  const [expandedTableId, setExpandedTableId] = useState<string | null>(null);
  const [exportingAllPdf, setExportingAllPdf] = useState(false);
  const [exportingPdfId, setExportingPdfId] = useState<string | null>(null);
  const [exportingBudgetExcel, setExportingBudgetExcel] = useState(false);
  const [exportingReportsExcel, setExportingReportsExcel] = useState(false);

  const handleFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    e.target.value = '';
    if (!f) return;
    await onUploadFile(f);
  };

  const hasBudgetData =
    p1.lines.length > 0 || p4.grandTotals.employeeCount > 0 || budgetSettings.capexBudget2027 > 0;
  const allReports = [...uploadedReports, ...customReports, ...p5.reports];

  const handleExportBudget = async () => {
    if (!hasBudgetData) {
      onNotify('لا توجد بيانات موازنة للتصدير بعد. ارفع ملفاً أولاً.', true);
      return;
    }
    setExportingBudgetExcel(true);
    try {
      await exportPipeline5Excel(p1, p2, p4, p5, payrollSettings, budgetSettings, yearLabel || 'المستهدفة');
      onNotify(`تم تصدير خطة الموازنة التقديرية الشاملة ${yearLabel || 'المستهدفة'} بالمعادلات الحية والربط بين الأوراق.`);
    } catch {
      onNotify('تعذر تصدير ملف الموازنة.', true);
    } finally {
      setExportingBudgetExcel(false);
    }
  };

  const handleExportAllReports = async () => {
    const targetReports = uploadedReports.length > 0 ? uploadedReports : allReports;
    if (targetReports.length === 0) {
      onNotify('لا توجد تقارير تحليلية للتصدير بعد. ارفع ملفاً أولاً.', true);
      return;
    }
    setExportingReportsExcel(true);
    try {
      await exportAllAnalyticalReportsExcel(
        targetReports,
        yearLabel || 'المستهدفة',
        uploadedStats?.fileName
      );
      onNotify(`تم تصدير ${targetReports.length} تقريراً تحليلياً في ملف Excel جديد بنجاح.`);
    } catch {
      onNotify('تعذر تصدير ملف التقارير التحليلية.', true);
    } finally {
      setExportingReportsExcel(false);
    }
  };

  const handleExportOne = async (rep: AnalyticalTableReport) => {
    try {
      await exportSingleAnalyticalReportExcel(rep, yearLabel || 'المستهدفة');
      onNotify(`تم تصدير تقرير «${rep.tableTitle}» إلى ملف Excel جديد بنجاح.`);
    } catch {
      onNotify('تعذر تصدير هذا التقرير.', true);
    }
  };

  const handleExportAllPdf = async () => {
    const targetReports = uploadedReports.length > 0 ? uploadedReports : allReports;
    if (!hasBudgetData && targetReports.length === 0) {
      onNotify('لا توجد بيانات موازنة أو تقارير تحليلية لتصديرها إلى PDF. ارفع ملفاً أولاً.', true);
      return;
    }
    setExportingAllPdf(true);
    try {
      await exportAllAnalyticalReportsPdf(
        targetReports,
        p5,
        budgetSettings,
        yearLabel || 'المستهدفة',
        hasBudgetData
      );
      onNotify('تم تصدير الموازنة والتقارير التحليلية كملف PDF بنجاح.');
    } catch {
      onNotify('تعذر إنشاء ملف PDF. حاول مرة أخرى.', true);
    } finally {
      setExportingAllPdf(false);
    }
  };

  const handleExportOnePdf = async (rep: AnalyticalTableReport) => {
    setExportingPdfId(rep.id);
    try {
      await exportSingleAnalyticalReportPdf(rep, yearLabel || 'المستهدفة');
      onNotify(`تم تصدير تقرير «${rep.tableTitle}» كملف PDF بنجاح.`);
    } catch {
      onNotify('تعذر إنشاء ملف PDF لهذا التقرير.', true);
    } finally {
      setExportingPdfId(null);
    }
  };

  return (
    <div className="space-y-6">
      <PrintHeader
        title={`المسار (5): خطة الموازنة التقديرية الشاملة والتقارير التحليلية — ${yearLabel}`}
        periodLabel={yearLabel}
      />

      {/* Growth Targets Control Panel */}
      <div className="no-print bg-white border border-slate-200 rounded-xl p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-[#0B1F3A]">
              خطة الموازنة التقديرية الشاملة {yearLabel} ونسب النمو المستهدفة
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              ارفع أي ملف موازنة أو جداول مالية ليتم توليد تقرير وتحليل كامل لكل جدول وتصديره كملف Excel جديد أو PDF.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={fileRef}
              type="file"
              accept=".xlsx,.xls,.xlsm,.xlsb,.ods,.xltx,.xltm,.xlt,.csv,.tsv,.txt,.xml,.dif,.slk"
              onChange={(e) => void handleFile(e)}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileRef.current?.click()}
              className="px-3 py-1.5 rounded-lg border border-[#0B1F3A] text-[#0B1F3A] text-xs font-bold hover:bg-slate-50 flex items-center gap-1.5 cursor-pointer"
            >
              <Upload className="w-3.5 h-3.5" />
              رفع ملف لتحليل كل جدول
            </button>
            <button
              type="button"
              disabled={exportingReportsExcel}
              onClick={() => void handleExportAllReports()}
              className="px-3 py-1.5 rounded-lg bg-[#C89B3C] text-white text-xs font-bold hover:bg-[#A87A1D] disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1.5 cursor-pointer"
            >
              {exportingReportsExcel ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileSpreadsheet className="w-3.5 h-3.5" />}
              {uploadedReports.length > 0
                ? `تصدير تقارير الملف (${uploadedReports.length}) Excel`
                : 'تصدير جميع التقارير Excel'}
            </button>
            <button
              type="button"
              disabled={exportingBudgetExcel}
              onClick={() => void handleExportBudget()}
              className="px-3 py-1.5 rounded-lg bg-[#059669] text-white text-xs font-bold hover:bg-[#047857] disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1.5 cursor-pointer"
            >
              {exportingBudgetExcel ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileSpreadsheet className="w-3.5 h-3.5" />}
              تصدير الموازنة Excel
            </button>
            <button
              type="button"
              disabled={exportingAllPdf}
              onClick={() => void handleExportAllPdf()}
              className="px-3 py-1.5 rounded-lg bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1.5 cursor-pointer"
            >
              {exportingAllPdf ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileDown className="w-3.5 h-3.5" />}
              {exportingAllPdf ? 'جارٍ تجهيز PDF...' : 'تصدير التقارير PDF'}
            </button>
          </div>
        </div>

        {uploadedStats && (
          <div className="bg-[#ECFDF5] border border-emerald-200 rounded-lg px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="font-bold text-[#047857]">
              تم تحليل الملف «{uploadedStats.fileName}» — {uploadedReports.length} جدول/ورقة ({uploadedStats.rawRowCount} صف) · تم تنظيف {uploadedStats.cleanedNumericCells} خلية رقمية وتجاهل {uploadedStats.ignoredBlankRows} صف فارغ.
            </span>
            <button
              type="button"
              onClick={onClearUploadedReports}
              className="text-[#DC2626] hover:underline font-bold inline-flex items-center gap-1 cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              إزالة تقارير الملف المرفوع
            </button>
          </div>
        )}

        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 pt-2 border-t border-slate-100">
          {[
            { label: 'نمو الإيرادات %', key: 'revenueGrowthPercent' as const },
            { label: 'نمو التكاليف المباشرة %', key: 'directCostGrowthPercent' as const },
            { label: 'نمو المصروفات الإدارية %', key: 'adminExpenseGrowthPercent' as const },
            { label: 'نمو الإهلاك %', key: 'depreciationGrowthPercent' as const },
            { label: 'الضرائب والزكاة %', key: 'taxZakatRatePercent' as const },
          ].map((f) => (
            <div key={f.key}>
              <label className="block text-[11px] font-bold text-[#0B1F3A] mb-1">{f.label}</label>
              <input
                type="number"
                dir="ltr"
                value={budgetSettings[f.key]}
                onChange={(e) => onUpdateBudgetSettings({ [f.key]: Number(e.target.value) || 0 })}
                className="w-full px-2.5 py-1.5 text-xs font-mono font-bold text-center bg-slate-50 border border-slate-200 rounded-lg"
              />
            </div>
          ))}
          <div>
            <label className="block text-[11px] font-bold text-[#0B1F3A] mb-1">النفقات الرأسمالية</label>
            <input
              type="number"
              dir="ltr"
              value={budgetSettings.capexBudget2027}
              onChange={(e) => onUpdateBudgetSettings({ capexBudget2027: Number(e.target.value) || 0 })}
              className="w-full px-2.5 py-1.5 text-xs font-mono font-bold text-center bg-slate-50 border border-slate-200 rounded-lg"
            />
          </div>
        </div>

        <label className="inline-flex items-center gap-2 text-xs font-bold text-[#047857] cursor-pointer">
          <input
            type="checkbox"
            checked={budgetSettings.linkPayrollToPipeline4}
            onChange={(e) => onUpdateBudgetSettings({ linkPayrollToPipeline4: e.target.checked })}
            className="rounded accent-[#059669]"
          />
          <Link2 className="w-3.5 h-3.5" />
          ربط بند مصروفات العاملين تلقائياً بإجمالي التكلفة السنوية الشاملة من جدول العنصر البشري (المسار 4)
        </label>
      </div>

      {/* Main Budget Table */}
      <div className="print-hide-in-single bg-white border border-slate-200 rounded-xl shadow-sm overflow-hidden">
        <div className="px-4 sm:px-5 py-3 bg-slate-50 border-b border-slate-200 text-sm font-extrabold text-[#0B1F3A]">
          جدول الموازنة التقديرية الشاملة (مقارنة بالأساس السنوي)
        </div>
        <div className="table-scroll overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-[#0B1F3A] text-white">
              <tr>
                <th className="px-3 py-2.5 text-right font-bold">البند</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">الأساس السنوي</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">المقدر {yearLabel}</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">مقدار التغير</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">التغير %</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">الأهمية %</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              <tr className="bg-[#F8F0DC]/60 font-bold text-[#0B1F3A]">
                <td colSpan={6} className="px-3 py-1.5">الإيرادات التقديرية</td>
              </tr>
              {p5.revenueLines.map((l) => (
                <tr key={l.id} className="hover:bg-slate-50">
                  <td className="px-3 py-2 pr-6 font-semibold text-[#0B1F3A]">{l.label}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(l.actual2026)}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono font-bold">{fmt(l.budget2027)}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono text-[#047857]">{fmt(l.variance)}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono">{l.changePercent !== null ? `${l.changePercent}%` : '—'}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono text-slate-500">{l.weightPercent}%</td>
                </tr>
              ))}
              <tr className="bg-slate-100 font-extrabold text-[#0B1F3A]">
                <td className="px-3 py-2">إجمالي الإيرادات</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p5.totalRevenue2026)}</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p5.totalRevenue2027)}</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p5.totalRevenue2027 - p5.totalRevenue2026)}</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">{budgetSettings.revenueGrowthPercent}%</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">100%</td>
              </tr>

              <tr className="bg-[#F8F0DC]/60 font-bold text-[#0B1F3A]">
                <td colSpan={6} className="px-3 py-1.5">المصروفات التقديرية وتكلفة العنصر البشري</td>
              </tr>
              {p5.expenseLines.map((l) => (
                <tr key={l.id} className={l.isLinkedFromPayroll ? 'bg-[#ECFDF5]/40' : 'hover:bg-slate-50'}>
                  <td className="px-3 py-2 pr-6 font-semibold text-[#0B1F3A]">{l.label}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(l.actual2026)}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono font-bold">{fmt(l.budget2027)}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(l.variance)}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono">{l.changePercent !== null ? `${l.changePercent}%` : '—'}</td>
                  <td dir="ltr" className="px-3 py-2 text-left font-mono text-slate-500">{l.weightPercent}%</td>
                </tr>
              ))}
              <tr className="bg-slate-100 font-extrabold text-[#0B1F3A]">
                <td className="px-3 py-2">إجمالي المصروفات</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p5.totalExpense2026)}</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p5.totalExpense2027)}</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p5.totalExpense2027 - p5.totalExpense2026)}</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">—</td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono">100%</td>
              </tr>

              <tr className="bg-[#ECFDF5] font-extrabold text-[#047857] border-t-2 border-[#0B1F3A]">
                <td className="px-3 py-2.5">صافي الربح التقديري بعد الضرائب والزكاة</td>
                <td dir="ltr" className="px-3 py-2.5 text-left font-mono">{fmt(p5.netProfit2026)}</td>
                <td className="px-3 py-2.5 text-left font-mono whitespace-nowrap tabular-nums">
                  <span dir="ltr">{fmt(p5.netProfit2027)}</span> {COMPANY_INFO.currency}
                </td>
                <td dir="ltr" className="px-3 py-2.5 text-left font-mono">{fmt(p5.netProfit2027 - p5.netProfit2026)}</td>
                <td colSpan={2}></td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {/* Mandatory Separate Arabic Analytical Reports per Table */}
      <div className="space-y-4">
        <div className="print-hide-in-single flex flex-wrap items-center justify-between gap-2">
          <h3 className="text-base font-extrabold text-[#0B1F3A]">
            التقارير التحليلية المنفصلة لكل جدول ({allReports.length} تقريراً)
          </h3>
          <span className="text-xs text-slate-500">
            يمكنك تصدير كل تقرير على حدة كملف Excel جديد أو طباعته بصيغة PDF
          </span>
        </div>
        {allReports.length === 0 ? (
          <div className="bg-white border-2 border-dashed border-slate-200 rounded-xl p-8 text-center text-xs text-slate-500">
            لا توجد تقارير تحليلية بعد. ارفع ملف Excel أو CSV في هذا المسار (أو في المسارات 1 و2 و4) ليتم تحليل كل جدول وتوليد التقارير وحفظها هنا تلقائياً.
          </div>
        ) : (
        <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
          {allReports.map((rep) => {
            const isTableExpanded = expandedTableId === rep.id;
            const isExportingThisPdf = exportingPdfId === rep.id;
            return (
              <article
                key={rep.id}
                className={`bg-white border rounded-xl p-4 sm:p-5 shadow-sm space-y-3 ${
                  rep.scope === 'uploaded_table'
                    ? 'border-[#C89B3C]/60'
                    : 'border-slate-200'
                }`}
              >
                <div className="border-b border-[#C89B3C]/40 pb-2 flex flex-wrap items-start justify-between gap-2">
                  <div>
                    <h4 className="text-sm font-extrabold text-[#0B1F3A]">{rep.tableTitle}</h4>
                    {rep.sourceFileName && (
                      <div className="text-[10.5px] font-semibold text-[#047857] mt-0.5">
                        مستخرج من الملف: {rep.sourceFileName}
                      </div>
                    )}
                  </div>
                  <div className="no-print flex items-center gap-1.5 shrink-0">
                    <button
                      type="button"
                      onClick={() => void handleExportOne(rep)}
                      className="px-2 py-1 rounded bg-[#ECFDF5] border border-emerald-200 text-[#047857] text-[10.5px] font-bold hover:bg-[#d1fae5] flex items-center gap-1 cursor-pointer"
                      title="تصدير هذا التقرير في ملف Excel جديد"
                    >
                      <FileSpreadsheet className="w-3 h-3" />
                      Excel
                    </button>
                    <button
                      type="button"
                      disabled={isExportingThisPdf}
                      onClick={() => void handleExportOnePdf(rep)}
                      className="px-2 py-1 rounded bg-slate-100 border border-slate-200 text-[#0B1F3A] text-[10.5px] font-bold hover:bg-slate-200 disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1 cursor-pointer"
                      title="تصدير هذا التقرير كملف PDF"
                    >
                      {isExportingThisPdf ? <Loader2 className="w-3 h-3 animate-spin" /> : <FileDown className="w-3 h-3" />}
                      PDF
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                  {rep.kpis.map((k, i) => (
                    <div key={i} className="bg-slate-50 border border-slate-100 rounded-lg p-2">
                      <div className="text-[10px] text-slate-500 font-semibold">{k.label}</div>
                      <div className="text-xs font-extrabold text-[#0B1F3A] mt-0.5 tabular-nums">{k.value}</div>
                    </div>
                  ))}
                </div>

                <p className="text-xs text-slate-700 leading-relaxed">{rep.narrative}</p>

                {rep.topDrivers.length > 0 && (
                  <div className="text-xs space-y-1">
                    <div className="font-bold text-[#0B1F3A]">أبرز المحركات والمؤشرات:</div>
                    <ul className="space-y-0.5 text-slate-600 pr-3">
                      {rep.topDrivers.map((d, i) => (
                        <li key={i}>• {d}</li>
                      ))}
                    </ul>
                  </div>
                )}

                {rep.auditNotesAndRecommendations.length > 0 && (
                  <div className="bg-[#F8F0DC]/45 rounded-lg p-2.5 text-xs space-y-1">
                    <div className="font-bold text-[#8C6A1D]">ملاحظات التدقيق والتوصيات:</div>
                    <ul className="space-y-0.5 text-slate-700 pr-3">
                      {rep.auditNotesAndRecommendations.map((n, i) => (
                        <li key={i}>• {n}</li>
                      ))}
                    </ul>
                  </div>
                )}

                {rep.tableData && rep.tableData.rows.length > 0 && (
                  <div className="pt-1">
                    <button
                      type="button"
                      onClick={() => setExpandedTableId(isTableExpanded ? null : rep.id)}
                      className="no-print text-xs font-bold text-[#0B1F3A] hover:text-[#8C6A1D] inline-flex items-center gap-1 cursor-pointer"
                    >
                      {isTableExpanded ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
                      {isTableExpanded
                        ? 'إخفاء بيانات الجدول'
                        : `عرض بيانات الجدول (${rep.tableData.rows.length} صف)`}
                    </button>

                    {isTableExpanded && (
                      <div className="mt-2 table-scroll overflow-x-auto border border-slate-200 rounded-lg max-h-[280px]">
                        <table className="w-full text-[11px]">
                          <thead className="bg-[#0B1F3A] text-white sticky top-0">
                            <tr>
                              {rep.tableData.headers.map((h, hIdx) => (
                                <th key={hIdx} className="px-2 py-1.5 text-right whitespace-nowrap font-bold">
                                  {h}
                                </th>
                              ))}
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {rep.tableData.rows.slice(0, 100).map((row, rIdx) => (
                              <tr key={rIdx} className="hover:bg-slate-50">
                                {row.map((cell, cIdx) => (
                                  <td
                                    key={cIdx}
                                    className="px-2 py-1 whitespace-nowrap text-slate-700"
                                  >
                                    {typeof cell === 'number'
                                      ? cell.toLocaleString('en-US')
                                      : String(cell ?? '')}
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </div>
                )}
              </article>
            );
          })}
        </div>
        )}
      </div>
    </div>
  );
}

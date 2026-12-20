import { useRef, useState } from 'react';
import {
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FileDown,
  FileSpreadsheet,
  Loader2,
  Plus,
  Trash2,
  Upload,
  XCircle,
} from 'lucide-react';
import {
  COMPANY_INFO,
  INCOME_CATEGORY_LABELS,
  type IncomeCategory,
  type IncomeStatementLine,
  type IngestionStats,
  type Pipeline1Output,
  type RawSheetPreview,
  type TemplateMeta,
} from '../types/finance';
import { PrintHeader } from './PrintHeader';
import { SideBySideComparison } from './SideBySideComparison';
import { exportPipeline1Excel } from '../utils/excelExport';
import { exportPipeline1Pdf } from '../utils/pdfExport';

interface Pipeline1ViewProps {
  p1: Pipeline1Output;
  periodLabel: string;
  onPeriodChange: (v: string) => void;
  onUpdateLine: (id: string, patch: Partial<IncomeStatementLine>) => void;
  onAddLine: (line: IncomeStatementLine) => void;
  onDeleteLine: (id: string) => void;
  onUploadFile: (file: File) => Promise<void>;
  rawSheets?: RawSheetPreview[];
  stats?: IngestionStats;
  returnTemplateMeta?: TemplateMeta;
  onGetTemplateBuffer?: () => Promise<ArrayBuffer | null>;
  onNotify: (msg: string, isError?: boolean) => void;
}

const fmt = (n: number) => n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export function Pipeline1View({
  p1,
  periodLabel,
  onPeriodChange,
  onUpdateLine,
  onAddLine,
  onDeleteLine,
  onUploadFile,
  rawSheets,
  stats,
  returnTemplateMeta,
  onGetTemplateBuffer,
  onNotify,
}: Pipeline1ViewProps) {
  const [expandedCat, setExpandedCat] = useState<string | null>(null);
  const [showCompare, setShowCompare] = useState(true);
  const [exportingExcel, setExportingExcel] = useState(false);
  const [exportingPdf, setExportingPdf] = useState(false);
  const fileRef = useRef<HTMLInputElement>(null);

  const handleFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    e.target.value = '';
    if (!f) return;
    await onUploadFile(f);
  };

  const handleExport = async () => {
    if (p1.lines.length === 0) {
      onNotify('لا توجد بيانات قائمة دخل للتصدير بعد. ارفع ملفاً أولاً.', true);
      return;
    }
    setExportingExcel(true);
    try {
      const tplBuf = onGetTemplateBuffer ? await onGetTemplateBuffer() : null;
      await exportPipeline1Excel(p1, periodLabel || 'الفترة الحالية', tplBuf);
      onNotify(
        tplBuf
          ? 'تم تصدير راجعة قائمة الدخل بنفس نموذجك المحفوظ وإدراج كافة البنود الإضافية.'
          : 'تم تصدير راجعة قائمة الدخل كملف Excel بالمعادلات الحية بنجاح.'
      );
    } catch {
      onNotify('تعذر تصدير ملف Excel.', true);
    } finally {
      setExportingExcel(false);
    }
  };

  const handleExportPdf = async () => {
    if (p1.lines.length === 0) {
      onNotify('لا توجد بيانات قائمة دخل لتصديرها إلى PDF. ارفع ملفاً أولاً.', true);
      return;
    }
    setExportingPdf(true);
    try {
      await exportPipeline1Pdf(p1, periodLabel || 'الفترة الحالية');
      onNotify('تم تصدير راجعة قائمة الدخل كملف PDF بنجاح.');
    } catch {
      onNotify('تعذر إنشاء ملف PDF. حاول مرة أخرى.', true);
    } finally {
      setExportingPdf(false);
    }
  };

  const originalTable = (
    <div className="space-y-2.5">
      <div className="table-scroll overflow-x-auto border border-slate-200 rounded-lg max-h-[460px]">
        <table className="w-full text-xs">
          <thead className="bg-slate-700 text-white sticky top-0">
            <tr>
              <th className="px-2 py-2 text-right">البند</th>
              <th className="px-2 py-2 text-right">التصنيف</th>
              <th className="px-2 py-2 text-left">الشهر الحالي</th>
              <th className="px-2 py-2 text-left">السابق</th>
              <th className="px-2 py-2 text-center w-8"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {p1.lines.length === 0 ? (
              <tr>
                <td colSpan={5} className="px-4 py-8 text-center text-xs text-slate-500">
                  لا توجد بنود قائمة دخل بعد. ارفع ملف Excel أو CSV أو أضف بنداً يدوياً.
                </td>
              </tr>
            ) : (
              p1.lines.map((line) => (
              <tr key={line.id} className="hover:bg-slate-50">
                <td className="px-1.5 py-1.5 min-w-[115px]">
                  <input
                    type="text"
                    value={line.label}
                    onChange={(e) => onUpdateLine(line.id, { label: e.target.value })}
                    className="w-full bg-transparent border-b border-transparent focus:border-[#C89B3C] focus:outline-none text-[11px] font-semibold text-[#0B1F3A]"
                  />
                </td>
                <td className="px-1.5 py-1.5">
                  <select
                    value={line.category}
                    onChange={(e) => onUpdateLine(line.id, { category: e.target.value as IncomeCategory })}
                    className="bg-slate-50 border border-slate-200 rounded px-1 py-1 text-[10.5px] max-w-[115px]"
                  >
                    {Object.entries(INCOME_CATEGORY_LABELS).map(([k, v]) => (
                      <option key={k} value={k}>
                        {v}
                      </option>
                    ))}
                  </select>
                </td>
                <td className="px-1 py-1.5">
                  <input
                    type="number"
                    dir="ltr"
                    value={line.currentAmount}
                    onChange={(e) => onUpdateLine(line.id, { currentAmount: Number(e.target.value) || 0 })}
                    className="w-[88px] bg-slate-50 border border-slate-200 rounded px-1.5 py-1 text-left font-mono text-[10.5px]"
                  />
                </td>
                <td className="px-1 py-1.5">
                  <input
                    type="number"
                    dir="ltr"
                    value={line.previousAmount}
                    onChange={(e) => onUpdateLine(line.id, { previousAmount: Number(e.target.value) || 0 })}
                    className="w-[82px] bg-slate-50 border border-slate-200 rounded px-1.5 py-1 text-left font-mono text-[10.5px]"
                  />
                </td>
                <td className="px-1 py-1.5 text-center">
                  <button
                    type="button"
                    onClick={() => onDeleteLine(line.id)}
                    className="text-slate-400 hover:text-[#DC2626] cursor-pointer"
                    title="حذف البند"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </td>
              </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
      <button
        type="button"
        onClick={() =>
          onAddLine({
            id: `inc-${Date.now()}`,
            label: 'بند جديد',
            category: 'operating_revenue',
            currentAmount: 0,
            previousAmount: 0,
          })
        }
        className="px-3 py-1.5 rounded-lg border border-dashed border-slate-300 text-xs font-bold text-[#0B1F3A] hover:border-[#C89B3C] inline-flex items-center gap-1.5 cursor-pointer"
      >
        <Plus className="w-3.5 h-3.5" />
        إضافة بند لقائمة الدخل
      </button>
    </div>
  );

  const outputTable = (
    <div className="space-y-3">
      <div className="table-scroll overflow-x-auto border border-slate-200 rounded-lg">
        <table className="w-full text-xs">
          <thead className="bg-[#0B1F3A] text-white">
            <tr>
              <th className="px-3 py-2.5 text-right font-bold">بند الراجعة الشهرية</th>
              <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">الشهر الحالي</th>
              <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">رأسي %</th>
              <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">التغير %</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {p1.grouped.map((g) => (
              <tr key={g.category} className="hover:bg-slate-50">
                <td className="px-3 py-2">
                  <button
                    type="button"
                    onClick={() => setExpandedCat(expandedCat === g.category ? null : g.category)}
                    className="flex items-center gap-1.5 font-semibold text-[#0B1F3A] cursor-pointer text-right"
                  >
                    {expandedCat === g.category ? (
                      <ChevronUp className="w-3.5 h-3.5 text-[#8C6A1D] shrink-0" />
                    ) : (
                      <ChevronDown className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                    )}
                    <span>{g.labelAr}</span>
                    <span className="text-[10px] text-slate-400 tabular-nums">({g.items.length})</span>
                  </button>
                  {expandedCat === g.category && g.items.length > 0 && (
                    <ul className="mt-1.5 pr-5 space-y-0.5 text-[11px] text-slate-600">
                      {g.items.map((it) => (
                        <li key={it.id} className="flex items-center justify-between gap-2">
                          <span>• {it.label}</span>
                          <span dir="ltr" className="font-mono tabular-nums">
                            {fmt(it.currentAmount)}
                          </span>
                        </li>
                      ))}
                    </ul>
                  )}
                </td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums whitespace-nowrap font-semibold">
                  {fmt(g.currentAmount)}
                </td>
                <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums whitespace-nowrap text-slate-600">
                  {g.verticalPercent.toFixed(2)}%
                </td>
                <td
                  dir="ltr"
                  className={`px-3 py-2 text-left font-mono tabular-nums whitespace-nowrap font-semibold ${
                    g.momChangePercent === null
                      ? 'text-slate-400'
                      : g.momChangePercent >= 0
                        ? 'text-[#047857]'
                        : 'text-[#DC2626]'
                  }`}
                >
                  {g.momChangePercent === null ? '—' : `${g.momChangePercent > 0 ? '+' : ''}${g.momChangePercent.toFixed(2)}%`}
                </td>
              </tr>
            ))}

            {/* Calculated Totals */}
            <tr className="bg-[#F8F0DC] font-extrabold text-[#0B1F3A]">
              <td className="px-3 py-2">إجمالي الإيرادات</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p1.totalRevenues)}</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono">100.00%</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono">
                {p1.revenueMomPercent !== null ? `${p1.revenueMomPercent}%` : '—'}
              </td>
            </tr>
            <tr className="bg-slate-100 font-bold text-[#0B1F3A]">
              <td className="px-3 py-2">مجمل الربح / الدخل التشغيلي</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p1.grossProfit)}</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono" colSpan={2}></td>
            </tr>
            <tr className="bg-slate-100 font-bold text-[#0B1F3A]">
              <td className="px-3 py-2">إجمالي المصروفات التشغيلية والإدارية</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p1.totalOpexAndAdmin)}</td>
              <td colSpan={2}></td>
            </tr>
            <tr className="bg-slate-100 font-bold text-[#0B1F3A]">
              <td className="px-3 py-2">صافي الربح قبل الضرائب والزكاة</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p1.profitBeforeTax)}</td>
              <td colSpan={2}></td>
            </tr>
            <tr className="bg-[#ECFDF5] font-extrabold text-[#047857] border-t-2 border-[#0B1F3A]">
              <td className="px-3 py-2.5">صافي الربح النهائي</td>
              <td dir="ltr" className="px-3 py-2.5 text-left font-mono tabular-nums">{fmt(p1.netProfit)}</td>
              <td dir="ltr" className="px-3 py-2.5 text-left font-mono">
                {p1.totalRevenues > 0 ? `${((p1.netProfit / p1.totalRevenues) * 100).toFixed(2)}%` : '—'}
              </td>
              <td dir="ltr" className="px-3 py-2.5 text-left font-mono">
                {p1.netProfitMomPercent !== null ? `${p1.netProfitMomPercent}%` : '—'}
              </td>
            </tr>
          </tbody>
        </table>
      </div>

      {/* Mandatory Conversion Check */}
      {p1.lines.length > 0 ? (
        <div
          className={`rounded-lg px-3.5 py-2.5 text-xs font-bold flex items-center justify-between gap-2 border ${
            p1.isReconciled
              ? 'bg-[#ECFDF5] text-[#047857] border-emerald-200'
              : 'bg-[#FEF2F2] text-[#DC2626] border-red-200'
          }`}
        >
          <span className="flex items-center gap-1.5">
            {p1.isReconciled ? <CheckCircle2 className="w-4 h-4" /> : <XCircle className="w-4 h-4" />}
            فحص مطابقة التحويل (الناتج - قائمة الدخل الأصلية)
          </span>
          <span className="tabular-nums whitespace-nowrap">
            <span dir="ltr" className="font-mono">{fmt(p1.reconciliationDiff)}</span>{' '}
            {COMPANY_INFO.currency}
          </span>
        </div>
      ) : (
        <div className="rounded-lg px-3.5 py-2.5 text-xs font-semibold text-slate-500 bg-slate-50 border border-slate-200 text-center">
          ارفع ملف قائمة الدخل لعرض الراجعة المحوّلة وفحص المطابقة.
        </div>
      )}
    </div>
  );

  return (
    <div className="space-y-5">
      <PrintHeader
        title="المسار (1): الرواجع الشهرية للبنك المركزي — الإيرادات والمصروفات"
        periodLabel={periodLabel}
      />

      {/* Action Toolbar */}
      <div className="no-print bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3 shadow-sm">
        <div>
          <h2 className="text-sm sm:text-base font-extrabold text-[#0B1F3A]">
            تحويل قائمة الدخل ➔ الرواجع الشهرية للبنك المركزي
          </h2>
          <p className="text-xs text-slate-600 mt-0.5">
            عدّل أي خلية أو ارفع ملف Excel/CSV جديد ليُعاد احتساب الراجعة والتحليل الرأسي والتغير الشهري لحظياً.
          </p>
          {returnTemplateMeta && (
            <div className="mt-1 text-[11px] font-bold text-[#047857]">
              مرتبط بنموذج التصدير المحفوظ: «{returnTemplateMeta.fileName}»
            </div>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <input
            type="text"
            value={periodLabel}
            onChange={(e) => onPeriodChange(e.target.value)}
            placeholder="الشهر والسنة"
            aria-label="الشهر والسنة"
            className="w-32 px-2.5 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded-lg"
          />
          <input ref={fileRef} type="file" accept=".xlsx,.xls,.xlsm,.xlsb,.ods,.xltx,.xltm,.xlt,.csv,.tsv,.txt,.xml,.dif,.slk" onChange={(e) => void handleFile(e)} className="hidden" />
          <button
            type="button"
            onClick={() => fileRef.current?.click()}
            className="px-3 py-1.5 rounded-lg border border-[#0B1F3A] text-[#0B1F3A] text-xs font-bold hover:bg-slate-50 flex items-center gap-1.5 cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5" />
            رفع ملف
          </button>
          <button
            type="button"
            onClick={() => setShowCompare((v) => !v)}
            className="px-3 py-1.5 rounded-lg border border-slate-200 text-xs font-bold text-[#0B1F3A] hover:bg-slate-50 cursor-pointer"
          >
            {showCompare ? 'عرض الناتج فقط' : 'مقارنة جنباً إلى جنب'}
          </button>
          <button
            type="button"
            disabled={exportingExcel}
            onClick={() => void handleExport()}
            className="px-3 py-1.5 rounded-lg bg-[#059669] text-white text-xs font-bold hover:bg-[#047857] disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1.5 cursor-pointer"
          >
            {exportingExcel ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileSpreadsheet className="w-3.5 h-3.5" />}
            {exportingExcel ? 'جارٍ التصدير...' : 'تصدير Excel'}
          </button>
          <button
            type="button"
            disabled={exportingPdf}
            onClick={() => void handleExportPdf()}
            className="px-3 py-1.5 rounded-lg bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1.5 cursor-pointer"
          >
            {exportingPdf ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileDown className="w-3.5 h-3.5" />}
            {exportingPdf ? 'جارٍ تجهيز PDF...' : 'تصدير PDF'}
          </button>
        </div>
      </div>

      {showCompare ? (
        <SideBySideComparison
          originalTitle="الملف الأصلي / بنود قائمة الدخل (قابلة للتعديل)"
          outputTitle="الرواجع الشهرية الناتجة (الإيرادات والمصروفات)"
          rawSheets={rawSheets}
          stats={stats}
          originalFallback={originalTable}
          outputContent={outputTable}
        />
      ) : (
        <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 shadow-sm">{outputTable}</div>
      )}
    </div>
  );
}

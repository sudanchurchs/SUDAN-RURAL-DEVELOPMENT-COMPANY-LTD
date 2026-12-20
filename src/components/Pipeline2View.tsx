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
  BALANCE_CATEGORY_LABELS,
  COMPANY_INFO,
  type BalanceCategory,
  type BalanceSheetLine,
  type IngestionStats,
  type Pipeline2Output,
  type RawSheetPreview,
  type TemplateMeta,
} from '../types/finance';
import { PrintHeader } from './PrintHeader';
import { SideBySideComparison } from './SideBySideComparison';
import { exportPipeline2Excel } from '../utils/excelExport';
import { exportPipeline2Pdf } from '../utils/pdfExport';

interface Pipeline2ViewProps {
  p2: Pipeline2Output;
  periodLabel: string;
  onPeriodChange: (v: string) => void;
  onUpdateLine: (id: string, patch: Partial<BalanceSheetLine>) => void;
  onAddLine: (line: BalanceSheetLine) => void;
  onDeleteLine: (id: string) => void;
  onUploadFile: (file: File) => Promise<void>;
  rawSheets?: RawSheetPreview[];
  stats?: IngestionStats;
  returnTemplateMeta?: TemplateMeta;
  onGetTemplateBuffer?: () => Promise<ArrayBuffer | null>;
  onNotify: (msg: string, isError?: boolean) => void;
}

const fmt = (n: number) =>
  n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export function Pipeline2View({
  p2,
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
}: Pipeline2ViewProps) {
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
    if (p2.lines.length === 0) {
      onNotify('لا توجد بيانات ميزانية للتصدير بعد. ارفع ملفاً أولاً.', true);
      return;
    }
    setExportingExcel(true);
    try {
      const tplBuf = onGetTemplateBuffer ? await onGetTemplateBuffer() : null;
      await exportPipeline2Excel(p2, periodLabel || 'الفترة الحالية', tplBuf);
      onNotify(
        tplBuf
          ? 'تم تصدير راجعة المركز المالي بنفس نموذجك المحفوظ وإدراج كافة البنود الإضافية.'
          : 'تم تصدير راجعة المركز المالي كملف Excel بالمعادلات الحية بنجاح.'
      );
    } catch {
      onNotify('تعذر تصدير ملف Excel.', true);
    } finally {
      setExportingExcel(false);
    }
  };

  const handleExportPdf = async () => {
    if (p2.lines.length === 0) {
      onNotify('لا توجد بيانات ميزانية لتصديرها إلى PDF. ارفع ملفاً أولاً.', true);
      return;
    }
    setExportingPdf(true);
    try {
      await exportPipeline2Pdf(p2, periodLabel || 'الفترة الحالية');
      onNotify('تم تصدير راجعة المركز المالي كملف PDF بنجاح.');
    } catch {
      onNotify('تعذر إنشاء ملف PDF. حاول مرة أخرى.', true);
    } finally {
      setExportingPdf(false);
    }
  };

  const pct = (value: number) =>
    p2.totalAssets > 0 ? `${((value / p2.totalAssets) * 100).toFixed(2)}%` : '—';

  const renderCategoryRow = (
    category: BalanceCategory,
    label: string,
    amount: number,
    isContra = false
  ) => {
    const items = p2.lines.filter((l) => l.category === category);
    const isExpanded = expandedCat === category;
    return (
      <tr key={category} className="hover:bg-slate-50">
        <td className="px-3 py-2">
          <button
            type="button"
            onClick={() => setExpandedCat(isExpanded ? null : category)}
            className={`flex items-center gap-1.5 font-semibold cursor-pointer text-right ${
              isContra ? 'text-[#DC2626]' : 'text-[#0B1F3A]'
            }`}
          >
            {isExpanded ? (
              <ChevronUp className="w-3.5 h-3.5 text-[#8C6A1D] shrink-0" />
            ) : (
              <ChevronDown className="w-3.5 h-3.5 text-slate-400 shrink-0" />
            )}
            <span>{label}</span>
            <span className="text-[10px] text-slate-400 tabular-nums">({items.length})</span>
          </button>
          {isExpanded && items.length > 0 && (
            <ul className="mt-1.5 pr-5 space-y-0.5 text-[11px] text-slate-600">
              {items.map((it) => (
                <li key={it.id} className="flex items-center justify-between gap-2">
                  <span>• {it.label}</span>
                  <span dir="ltr" className="font-mono tabular-nums">
                    {fmt(it.amount)}
                  </span>
                </li>
              ))}
            </ul>
          )}
        </td>
        <td
          dir="ltr"
          className={`px-3 py-2 text-left font-mono tabular-nums whitespace-nowrap font-semibold ${
            isContra ? 'text-[#DC2626]' : ''
          }`}
        >
          {isContra ? `(${fmt(Math.abs(amount))})` : fmt(amount)}
        </td>
        <td
          dir="ltr"
          className="px-3 py-2 text-left font-mono tabular-nums whitespace-nowrap text-slate-600"
        >
          {pct(isContra ? -Math.abs(amount) : amount)}
        </td>
      </tr>
    );
  };

  const originalTable = (
    <div className="space-y-2.5">
      <div className="table-scroll overflow-x-auto border border-slate-200 rounded-lg max-h-[460px]">
        <table className="w-full text-xs">
          <thead className="bg-slate-700 text-white sticky top-0">
            <tr>
              <th className="px-2 py-2 text-right">البند</th>
              <th className="px-2 py-2 text-right">الكتلة</th>
              <th className="px-2 py-2 text-left">الرصيد</th>
              <th className="px-2 py-2 w-8"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {p2.lines.length === 0 ? (
              <tr>
                <td colSpan={4} className="px-4 py-8 text-center text-xs text-slate-500">
                  لا توجد بنود ميزانية بعد. ارفع ملف Excel أو CSV أو أضف بنداً يدوياً.
                </td>
              </tr>
            ) : (
              p2.lines.map((l) => (
              <tr key={l.id} className="hover:bg-slate-50">
                <td className="px-2 py-1.5 min-w-[140px]">
                  <input
                    type="text"
                    value={l.label}
                    onChange={(e) => onUpdateLine(l.id, { label: e.target.value })}
                    className="w-full bg-transparent border-b border-transparent focus:border-[#C89B3C] focus:outline-none text-xs font-semibold"
                  />
                </td>
                <td className="px-2 py-1.5">
                  <select
                    value={l.category}
                    onChange={(e) => onUpdateLine(l.id, { category: e.target.value as BalanceCategory })}
                    className="bg-slate-50 border border-slate-200 rounded px-1.5 py-1 text-[11px] max-w-[155px]"
                  >
                    {Object.entries(BALANCE_CATEGORY_LABELS).map(([k, v]) => (
                      <option key={k} value={k}>
                        {v}
                      </option>
                    ))}
                  </select>
                </td>
                <td className="px-2 py-1.5">
                  <input
                    type="number"
                    dir="ltr"
                    value={l.amount}
                    onChange={(e) => onUpdateLine(l.id, { amount: Number(e.target.value) || 0 })}
                    className="w-28 bg-slate-50 border border-slate-200 rounded px-2 py-1 text-left font-mono text-[11px]"
                  />
                </td>
                <td className="px-1 py-1.5 text-center">
                  <button
                    type="button"
                    onClick={() => onDeleteLine(l.id)}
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
            id: `bs-${Date.now()}`,
            label: 'بند ميزانية جديد',
            category: 'other_asset',
            amount: 0,
          })
        }
        className="px-3 py-1.5 rounded-lg border border-dashed border-slate-300 text-xs font-bold text-[#0B1F3A] hover:border-[#C89B3C] inline-flex items-center gap-1.5 cursor-pointer"
      >
        <Plus className="w-3.5 h-3.5" />
        إضافة بند للميزانية
      </button>
    </div>
  );

  const outputTable = (
    <div className="space-y-3">
      {/* 3 Financial Ratios */}
      <div className="grid grid-cols-3 gap-2.5 text-center">
        <div className="bg-slate-50 border border-slate-200 rounded-lg p-2.5">
          <div className="text-[11px] text-slate-500 font-semibold">نسبة التداول</div>
          <div dir="ltr" className="text-sm font-extrabold text-[#0B1F3A] mt-0.5 tabular-nums">
            {p2.currentRatio !== null ? `${p2.currentRatio.toFixed(2)}x` : '—'}
          </div>
        </div>
        <div className="bg-slate-50 border border-slate-200 rounded-lg p-2.5">
          <div className="text-[11px] text-slate-500 font-semibold">نسبة المديونية</div>
          <div dir="ltr" className="text-sm font-extrabold text-[#0B1F3A] mt-0.5 tabular-nums">
            {p2.debtRatioPercent.toFixed(2)}%
          </div>
        </div>
        <div className="bg-slate-50 border border-slate-200 rounded-lg p-2.5">
          <div className="text-[11px] text-slate-500 font-semibold">الملكية للأصول</div>
          <div dir="ltr" className="text-sm font-extrabold text-[#047857] mt-0.5 tabular-nums">
            {p2.equityToAssetsPercent.toFixed(2)}%
          </div>
        </div>
      </div>

      {/* Structured Central Bank of Sudan Return Table — Matches Pipeline 1 Design */}
      <div className="table-scroll overflow-x-auto border border-slate-200 rounded-lg">
        <table className="w-full text-xs">
          <thead className="bg-[#0B1F3A] text-white">
            <tr>
              <th className="px-3 py-2.5 text-right font-bold">بند الراجعة الشهرية — المركز المالي</th>
              <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">القيمة</th>
              <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">رأسي %</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            <tr className="bg-[#F8F0DC] font-extrabold text-[#0B1F3A]">
              <td className="px-3 py-1.5" colSpan={3}>أولاً: الأصول</td>
            </tr>
            {renderCategoryRow('current_asset_cash', 'النقدية بالخزينة والبنوك', p2.cashAndBanks)}
            {renderCategoryRow('current_asset_cb', 'الأرصدة لدى البنك المركزي', p2.centralBankBalances)}
            {renderCategoryRow('current_asset_receivables', 'المدينون والذمم', p2.receivables)}
            {renderCategoryRow('investment_asset', 'الاستثمارات والتمويل', p2.investments)}
            <tr className="bg-slate-100 font-bold text-[#0B1F3A]">
              <td className="px-3 py-2">إجمالي الأصول المتداولة</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p2.totalCurrentAssets)}</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{pct(p2.totalCurrentAssets)}</td>
            </tr>
            {renderCategoryRow('fixed_asset_gross', 'الأصول الثابتة بالتكلفة', p2.grossFixedAssets)}
            {renderCategoryRow('accumulated_depreciation', 'يُطرح: مجمع الإهلاك', p2.accumulatedDepreciation, true)}
            <tr className="bg-slate-100 font-bold text-[#0B1F3A]">
              <td className="px-3 py-2">صافي الأصول الثابتة</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p2.netFixedAssets)}</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{pct(p2.netFixedAssets)}</td>
            </tr>
            {renderCategoryRow('other_asset', 'أصول أخرى', p2.otherAssets)}
            <tr className="bg-[#ECFDF5] font-extrabold text-[#047857] border-t-2 border-[#0B1F3A]">
              <td className="px-3 py-2.5">إجمالي الأصول</td>
              <td dir="ltr" className="px-3 py-2.5 text-left font-mono tabular-nums">{fmt(p2.totalAssets)}</td>
              <td dir="ltr" className="px-3 py-2.5 text-left font-mono">100.00%</td>
            </tr>

            <tr className="bg-[#F8F0DC] font-extrabold text-[#0B1F3A]">
              <td className="px-3 py-1.5" colSpan={3}>ثانياً: الخصوم / الالتزامات</td>
            </tr>
            {renderCategoryRow('current_liability', 'الدائنون والالتزامات قصيرة الأجل', p2.currentLiabilities)}
            {renderCategoryRow('provisions_liability', 'المخصصات', p2.provisionsLiabilities)}
            {renderCategoryRow('long_term_liability', 'التزامات طويلة الأجل', p2.longTermLiabilities)}
            {renderCategoryRow('other_liability', 'خصوم أخرى', p2.otherLiabilities)}
            <tr className="bg-slate-100 font-bold text-[#0B1F3A]">
              <td className="px-3 py-2">إجمالي الخصوم</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p2.totalLiabilities)}</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{pct(p2.totalLiabilities)}</td>
            </tr>

            <tr className="bg-[#F8F0DC] font-extrabold text-[#0B1F3A]">
              <td className="px-3 py-1.5" colSpan={3}>ثالثاً: حقوق الملكية</td>
            </tr>
            {renderCategoryRow('capital', 'رأس المال المدفوع', p2.paidUpCapital)}
            {renderCategoryRow('reserves', 'الاحتياطيات القانونية والعامة', p2.reserves)}
            {renderCategoryRow('retained_earnings', 'الأرباح المرحلة', p2.retainedEarnings)}
            {renderCategoryRow('period_profit', 'أرباح / خسائر الفترة الحالية', p2.periodProfit)}
            <tr className="bg-slate-100 font-bold text-[#0B1F3A]">
              <td className="px-3 py-2">إجمالي حقوق الملكية</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{fmt(p2.totalEquity)}</td>
              <td dir="ltr" className="px-3 py-2 text-left font-mono tabular-nums">{pct(p2.totalEquity)}</td>
            </tr>
            <tr className="bg-[#F8F0DC] font-extrabold text-[#0B1F3A] border-t-2 border-[#0B1F3A]">
              <td className="px-3 py-2.5">إجمالي الخصوم وحقوق الملكية</td>
              <td dir="ltr" className="px-3 py-2.5 text-left font-mono tabular-nums">{fmt(p2.totalLiabilitiesAndEquity)}</td>
              <td dir="ltr" className="px-3 py-2.5 text-left font-mono tabular-nums">{pct(p2.totalLiabilitiesAndEquity)}</td>
            </tr>
          </tbody>
        </table>
      </div>

      {/* Mandatory Balance Check Banner — Matches Pipeline 1 */}
      {p2.lines.length > 0 ? (
        <div
          className={`rounded-lg px-3.5 py-2.5 text-xs font-bold flex items-center justify-between gap-2 border ${
            p2.isBalanced
              ? 'bg-[#ECFDF5] text-[#047857] border-emerald-200'
              : 'bg-[#FEF2F2] text-[#DC2626] border-red-200'
          }`}
        >
          <span className="flex items-center gap-1.5">
            {p2.isBalanced ? <CheckCircle2 className="w-4 h-4" /> : <XCircle className="w-4 h-4" />}
            {p2.isBalanced
              ? 'فحص مطابقة التوازن المحاسبي (الأصول - الخصوم وحقوق الملكية)'
              : 'تنبيه حرج: الميزانية غير متوازنة!'}
          </span>
          <span className="tabular-nums whitespace-nowrap">
            <span dir="ltr" className="font-mono">{fmt(p2.balanceDiff)}</span>{' '}
            {COMPANY_INFO.currency}
          </span>
        </div>
      ) : (
        <div className="rounded-lg px-3.5 py-2.5 text-xs font-semibold text-slate-500 bg-slate-50 border border-slate-200 text-center">
          ارفع ملف الميزانية / المركز المالي لعرض الراجعة المحوّلة وفحص التوازن.
        </div>
      )}
    </div>
  );

  return (
    <div className="space-y-5">
      <PrintHeader
        title="المسار (2): الرواجع الشهرية للبنك المركزي — المركز المالي"
        periodLabel={periodLabel}
      />

      <div className="no-print bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3 shadow-sm">
        <div>
          <h2 className="text-sm sm:text-base font-extrabold text-[#0B1F3A]">
            تحويل الميزانية / المركز المالي ➔ الرواجع الشهرية للبنك المركزي
          </h2>
          <p className="text-xs text-slate-600 mt-0.5">
            ارفع ملف الميزانية أو المركز المالي (Excel/CSV) ليتم تصنيفه تلقائياً بنفس تصميم راجعة بنك السودان مع التحليل الرأسي والتصدير.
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
          originalTitle="الملف الأصلي / بنود الميزانية العمومية (قابلة للتعديل)"
          outputTitle="الرواجع الشهرية الناتجة (المركز المالي)"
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

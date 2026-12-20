import { useRef, useState } from 'react';
import {
  CheckCircle2,
  FileSpreadsheet,
  Plus,
  Printer,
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
} from '../types/finance';
import { PrintHeader } from './PrintHeader';
import { SideBySideComparison } from './SideBySideComparison';
import { exportPipeline2Excel } from '../utils/excelExport';

interface Pipeline2ViewProps {
  p2: Pipeline2Output;
  periodLabel: string;
  onUpdateLine: (id: string, patch: Partial<BalanceSheetLine>) => void;
  onAddLine: (line: BalanceSheetLine) => void;
  onDeleteLine: (id: string) => void;
  onUploadFile: (file: File) => Promise<void>;
  rawSheets?: RawSheetPreview[];
  stats?: IngestionStats;
  onNotify: (msg: string, isError?: boolean) => void;
}

const fmt = (n: number) => n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export function Pipeline2View({
  p2,
  periodLabel,
  onUpdateLine,
  onAddLine,
  onDeleteLine,
  onUploadFile,
  rawSheets,
  stats,
  onNotify,
}: Pipeline2ViewProps) {
  const [showCompare, setShowCompare] = useState(true);
  const fileRef = useRef<HTMLInputElement>(null);

  const handleFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    e.target.value = '';
    if (!f) return;
    await onUploadFile(f);
  };

  const handleExport = async () => {
    try {
      await exportPipeline2Excel(p2, periodLabel);
      onNotify('تم تصدير راجعة المركز المالي بالمعادلات الحية بنجاح.');
    } catch {
      onNotify('تعذر تصدير ملف Excel.', true);
    }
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
            {p2.lines.map((l) => (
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
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </td>
              </tr>
            ))}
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
      {/* Audit Balance Check Banner */}
      <div
        className={`rounded-lg px-4 py-3 text-xs font-extrabold flex flex-wrap items-center justify-between gap-2 border ${
          p2.isBalanced
            ? 'bg-[#ECFDF5] text-[#047857] border-emerald-300'
            : 'bg-[#FEF2F2] text-[#DC2626] border-red-300'
        }`}
      >
        <span className="flex items-center gap-2">
          {p2.isBalanced ? <CheckCircle2 className="w-4 h-4" /> : <XCircle className="w-4 h-4" />}
          {p2.isBalanced
            ? 'معادلة التوازن المحاسبي: متوازن ومطابق تماماً'
            : 'تنبيه حرج: الميزانية غير متوازنة!'}
        </span>
        <span className="tabular-nums whitespace-nowrap">
          الفرق: <span dir="ltr" className="font-mono">{fmt(p2.balanceDiff)}</span>{' '}
          {COMPANY_INFO.currency}
        </span>
      </div>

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

      {/* Structured CB Return Table */}
      <div className="table-scroll overflow-x-auto border border-slate-200 rounded-lg">
        <table className="w-full text-xs">
          <thead className="bg-[#0B1F3A] text-white">
            <tr>
              <th className="px-3 py-2 text-right font-bold">البند / الكتلة</th>
              <th className="px-3 py-2 text-left font-bold whitespace-nowrap">القيمة</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            <tr className="bg-[#F8F0DC]/60 font-bold text-[#0B1F3A]"><td className="px-3 py-1.5" colSpan={2}>أولاً: الأصول</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">النقدية بالخزينة والبنوك</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.cashAndBanks)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">الأرصدة لدى البنك المركزي</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.centralBankBalances)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">المدينون والذمم</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.receivables)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">الاستثمارات والتمويل</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.investments)}</td></tr>
            <tr className="bg-slate-100 font-bold"><td className="px-3 py-1.5">إجمالي الأصول المتداولة</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.totalCurrentAssets)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">الأصول الثابتة بالتكلفة</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.grossFixedAssets)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6 text-[#DC2626]">يُطرح: مجمع الإهلاك</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono text-[#DC2626]">({fmt(p2.accumulatedDepreciation)})</td></tr>
            <tr className="bg-slate-100 font-bold"><td className="px-3 py-1.5">صافي الأصول الثابتة</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.netFixedAssets)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">أصول أخرى</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.otherAssets)}</td></tr>
            <tr className="bg-[#ECFDF5] font-extrabold text-[#0B1F3A] border-t-2 border-[#0B1F3A]"><td className="px-3 py-2">إجمالي الأصول</td><td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p2.totalAssets)}</td></tr>

            <tr className="bg-[#F8F0DC]/60 font-bold text-[#0B1F3A]"><td className="px-3 py-1.5" colSpan={2}>ثانياً: الخصوم / الالتزامات</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">الدائنون والالتزامات قصيرة الأجل</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.currentLiabilities)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">المخصصات</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.provisionsLiabilities)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">التزامات طويلة الأجل</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.longTermLiabilities)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">خصوم أخرى</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.otherLiabilities)}</td></tr>
            <tr className="bg-slate-100 font-bold"><td className="px-3 py-1.5">إجمالي الخصوم</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.totalLiabilities)}</td></tr>

            <tr className="bg-[#F8F0DC]/60 font-bold text-[#0B1F3A]"><td className="px-3 py-1.5" colSpan={2}>ثالثاً: حقوق الملكية</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">رأس المال المدفوع</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.paidUpCapital)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">الاحتياطيات القانونية والعامة</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.reserves)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">الأرباح المرحلة</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.retainedEarnings)}</td></tr>
            <tr><td className="px-3 py-1.5 pr-6">أرباح / خسائر الفترة الحالية</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.periodProfit)}</td></tr>
            <tr className="bg-slate-100 font-bold"><td className="px-3 py-1.5">إجمالي حقوق الملكية</td><td dir="ltr" className="px-3 py-1.5 text-left font-mono">{fmt(p2.totalEquity)}</td></tr>
            <tr className="bg-[#F8F0DC] font-extrabold text-[#0B1F3A] border-t-2 border-[#0B1F3A]"><td className="px-3 py-2">إجمالي الخصوم وحقوق الملكية</td><td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(p2.totalLiabilitiesAndEquity)}</td></tr>
          </tbody>
        </table>
      </div>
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
            تحويل الميزانية العمومية ➔ الرواجع الشهرية للبنك المركزي
          </h2>
          <p className="text-xs text-slate-600 mt-0.5">
            تصنيف آلي للأصول والخصوم وحقوق الملكية مع فحص التوازن والنسب المالية لحظياً.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={(e) => void handleFile(e)} className="hidden" />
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
            onClick={() => void handleExport()}
            className="px-3 py-1.5 rounded-lg bg-[#059669] text-white text-xs font-bold hover:bg-[#047857] flex items-center gap-1.5 cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            تصدير Excel (معادلات)
          </button>
          <button
            type="button"
            onClick={() => window.print()}
            className="px-3 py-1.5 rounded-lg bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] flex items-center gap-1.5 cursor-pointer"
          >
            <Printer className="w-3.5 h-3.5" />
            طباعة PDF
          </button>
        </div>
      </div>

      {showCompare ? (
        <SideBySideComparison
          originalTitle="بنود الميزانية العمومية الأصلية (قابلة للتعديل)"
          outputTitle="راجعة المركز المالي وفحص التوازن"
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

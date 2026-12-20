import { useState } from 'react';
import {
  CheckCircle2,
  FileDown,
  FileSpreadsheet,
  GitMerge,
  Loader2,
  XCircle,
} from 'lucide-react';
import {
  COMPANY_INFO,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline3Output,
} from '../types/finance';
import { PrintHeader } from './PrintHeader';
import { exportPipeline3Excel } from '../utils/excelExport';
import { exportPipeline3Pdf } from '../utils/pdfExport';

interface Pipeline3ViewProps {
  p1: Pipeline1Output;
  p2: Pipeline2Output;
  p3: Pipeline3Output;
  periodLabel: string;
  openingAccumDepr: number | null;
  onOpeningAccumDeprChange: (v: number | null) => void;
  onSyncProfitToBalance: () => void;
  onSyncPayrollToIncome: () => void;
  onNotify: (msg: string, isError?: boolean) => void;
}

const fmt = (n: number) => n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export function Pipeline3View({
  p1,
  p2,
  p3,
  periodLabel,
  openingAccumDepr,
  onOpeningAccumDeprChange,
  onSyncProfitToBalance,
  onSyncPayrollToIncome,
  onNotify,
}: Pipeline3ViewProps) {
  const hasData = p1.lines.length > 0 || p2.lines.length > 0;
  const [exportingExcel, setExportingExcel] = useState(false);
  const [exportingPdf, setExportingPdf] = useState(false);

  const handleExport = async () => {
    if (!hasData) {
      onNotify('لا توجد قوائم مالية مرفوعة للتصدير بعد. ارفع ملف قائمة الدخل أو الميزانية أولاً.', true);
      return;
    }
    setExportingExcel(true);
    try {
      await exportPipeline3Excel(p1, p2, p3, periodLabel || 'الفترة الحالية');
      onNotify('تم تصدير ملف الرواجع الشامل للبنك المركزي كملف Excel بنجاح.');
    } catch {
      onNotify('تعذر تصدير ملف Excel.', true);
    } finally {
      setExportingExcel(false);
    }
  };

  const handleExportPdf = async () => {
    if (!hasData) {
      onNotify('لا توجد قوائم مالية مرفوعة لتصديرها إلى PDF. ارفع ملف قائمة الدخل أو الميزانية أولاً.', true);
      return;
    }
    setExportingPdf(true);
    try {
      await exportPipeline3Pdf(p1, p2, p3, periodLabel || 'الفترة الحالية');
      onNotify('تم تصدير ملف الرواجع الشامل وتقرير المطابقة كملف PDF بنجاح.');
    } catch {
      onNotify('تعذر إنشاء ملف PDF. حاول مرة أخرى.', true);
    } finally {
      setExportingPdf(false);
    }
  };

  return (
    <div className="space-y-5">
      <PrintHeader
        title="المسار (3): ملف الرواجع الشامل للبنك المركزي وتقرير المطابقة والتدقيق"
        periodLabel={periodLabel}
      />

      <div className="no-print bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3 shadow-sm">
        <div className="flex items-start gap-3">
          <div className="w-10 h-10 rounded-lg bg-[#0B1F3A] flex items-center justify-center shrink-0">
            <GitMerge className="w-5 h-5 text-[#C89B3C]" />
          </div>
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-[#0B1F3A]">
              دمج قائمة الدخل + الميزانية العمومية + تقرير المطابقة الإلزامي
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              يتحقق آلياً من تطابق صافي الربح، مجمع الإهلاك، وإجمالي المرتبات بين جميع المسارات.
            </p>
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            disabled={exportingExcel}
            onClick={() => void handleExport()}
            className="px-3 py-2 rounded-lg bg-[#059669] text-white text-xs font-bold hover:bg-[#047857] disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1.5 cursor-pointer"
          >
            {exportingExcel ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileSpreadsheet className="w-3.5 h-3.5" />}
            {exportingExcel ? 'جارٍ التصدير...' : 'تصدير الرواجع Excel'}
          </button>
          <button
            type="button"
            disabled={exportingPdf}
            onClick={() => void handleExportPdf()}
            className="px-3 py-2 rounded-lg bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] disabled:opacity-60 disabled:cursor-not-allowed flex items-center gap-1.5 cursor-pointer"
          >
            {exportingPdf ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <FileDown className="w-3.5 h-3.5" />}
            {exportingPdf ? 'جارٍ تجهيز PDF...' : 'تصدير PDF'}
          </button>
        </div>
      </div>

      {/* Summary KPI + Quick Sync Controls */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div
          className={`rounded-xl p-4 border shadow-sm ${
            !hasData
              ? 'bg-slate-50 border-slate-200 text-slate-600'
              : p3.allMatched
                ? 'bg-[#ECFDF5] border-emerald-300 text-[#047857]'
                : 'bg-[#FFFBEB] border-amber-300 text-[#B45309]'
          }`}
        >
          <div className="text-xs font-semibold">حالة المطابقة الإجمالية</div>
          <div className="mt-1 text-lg font-extrabold flex items-center gap-2">
            {hasData && (p3.allMatched ? <CheckCircle2 className="w-5 h-5" /> : <XCircle className="w-5 h-5" />)}
            <span>
              {!hasData
                ? 'بانتظار رفع الملفات'
                : p3.allMatched
                  ? 'مطابقة كاملة 100%'
                  : `${p3.matchedCount} مطابق / ${p3.unmatchedCount} يحتاج تسوية`}
            </span>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-sm space-y-1.5">
          <label htmlFor="open-depr" className="block text-xs font-bold text-[#0B1F3A]">
            الرصيد الافتتاحي لمجمع الإهلاك (اختياري)
          </label>
          <input
            id="open-depr"
            type="number"
            dir="ltr"
            value={openingAccumDepr ?? ''}
            onChange={(e) => {
              if (e.target.value === '') {
                onOpeningAccumDeprChange(null);
                return;
              }
              const parsed = Number(e.target.value);
              onOpeningAccumDeprChange(Number.isFinite(parsed) ? parsed : null);
            }}
            placeholder="أدخل الرصيد الافتتاحي"
            className="w-full px-3 py-1.5 text-xs font-mono bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#C89B3C]"
          />
        </div>

        <div className="no-print bg-white border border-slate-200 rounded-xl p-4 shadow-sm flex flex-col justify-center gap-2">
          <button
            type="button"
            onClick={onSyncProfitToBalance}
            className="w-full py-1.5 px-3 rounded-lg bg-[#F8F0DC] hover:bg-[#f0e2be] text-[#0B1F3A] text-xs font-bold border border-[#C89B3C]/40 cursor-pointer"
          >
            ترحيل صافي ربح قائمة الدخل إلى الميزانية
          </button>
          <button
            type="button"
            onClick={onSyncPayrollToIncome}
            className="w-full py-1.5 px-3 rounded-lg border border-slate-200 hover:bg-slate-50 text-[#0B1F3A] text-xs font-bold cursor-pointer"
          >
            مزامنة بند المرتبات في الدخل مع المسار (4)
          </button>
        </div>
      </div>

      {/* Mandatory Cross-Statement Reconciliation Table */}
      <div className="bg-white border border-slate-200 rounded-xl shadow-sm overflow-hidden">
        <div className="px-4 sm:px-5 py-3.5 border-b border-slate-200 bg-slate-50">
          <h3 className="text-sm font-extrabold text-[#0B1F3A]">جدول حالة المطابقة الإلزامي بين القوائم</h3>
        </div>
        <div className="table-scroll overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-[#0B1F3A] text-white">
              <tr>
                <th className="px-3 py-2.5 text-right font-bold">اسم الفحص</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">القيمة الأولى (المصدر)</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">القيمة المقابلة (الميزانية/الراجعة)</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">الفرق</th>
                <th className="px-3 py-2.5 text-center font-bold whitespace-nowrap">الحالة</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {!hasData ? (
                <tr>
                  <td colSpan={5} className="px-4 py-8 text-center text-xs text-slate-500">
                    لا توجد بيانات مرفوعة للمطابقة بعد. ارفع ملف قائمة الدخل و/أو الميزانية العمومية لبدء فحص التطابق التلقائي.
                  </td>
                </tr>
              ) : (
                p3.checks.map((chk) => (
                <tr key={chk.id} className="hover:bg-slate-50">
                  <td className="px-3 py-3">
                    <div className="font-bold text-[#0B1F3A]">{chk.name}</div>
                    <div className="text-[11px] text-slate-500 mt-0.5">{chk.note}</div>
                  </td>
                  <td className="px-3 py-3 text-left whitespace-nowrap">
                    <div className="text-[10px] text-slate-400">{chk.sourceLabel}</div>
                    <div dir="ltr" className="font-mono font-bold text-[#0B1F3A]">
                      {fmt(chk.sourceValue)}
                    </div>
                  </td>
                  <td className="px-3 py-3 text-left whitespace-nowrap">
                    <div className="text-[10px] text-slate-400">{chk.targetLabel}</div>
                    <div dir="ltr" className="font-mono font-bold text-[#0B1F3A]">
                      {fmt(chk.targetValue)}
                    </div>
                  </td>
                  <td
                    className={`px-3 py-3 text-left font-mono font-extrabold whitespace-nowrap tabular-nums ${
                      chk.isMatched ? 'text-[#047857]' : 'text-[#DC2626]'
                    }`}
                  >
                    <span dir="ltr">{fmt(chk.diff)}</span> {COMPANY_INFO.currency}
                  </td>
                  <td className="px-3 py-3 text-center whitespace-nowrap">
                    <span
                      className={`inline-flex items-center gap-1 px-2.5 py-1 rounded text-[11px] font-bold ${
                        chk.isMatched
                          ? 'bg-[#ECFDF5] text-[#047857]'
                          : 'bg-[#FEF2F2] text-[#DC2626]'
                      }`}
                    >
                      {chk.isMatched ? <CheckCircle2 className="w-3.5 h-3.5" /> : <XCircle className="w-3.5 h-3.5" />}
                      {chk.isMatched ? 'مطابق' : 'غير مطابق'}
                    </span>
                  </td>
                </tr>
              ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Combined Snapshot Summary */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-sm space-y-2 text-xs">
          <h4 className="font-extrabold text-[#0B1F3A] border-b border-slate-100 pb-2">ملخص راجعة الإيرادات والمصروفات</h4>
          <div className="flex justify-between"><span>إجمالي الإيرادات</span><span dir="ltr" className="font-mono font-bold">{fmt(p1.totalRevenues)}</span></div>
          <div className="flex justify-between"><span>مجمل الربح</span><span dir="ltr" className="font-mono font-bold">{fmt(p1.grossProfit)}</span></div>
          <div className="flex justify-between"><span>المصروفات التشغيلية والإدارية</span><span dir="ltr" className="font-mono font-bold">{fmt(p1.totalOpexAndAdmin)}</span></div>
          <div className="flex justify-between pt-2 border-t border-slate-200 font-extrabold text-[#047857]"><span>صافي الربح النهائي</span><span dir="ltr" className="font-mono">{fmt(p1.netProfit)}</span></div>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4 shadow-sm space-y-2 text-xs">
          <h4 className="font-extrabold text-[#0B1F3A] border-b border-slate-100 pb-2">ملخص راجعة المركز المالي</h4>
          <div className="flex justify-between"><span>إجمالي الأصول المتداولة</span><span dir="ltr" className="font-mono font-bold">{fmt(p2.totalCurrentAssets)}</span></div>
          <div className="flex justify-between"><span>صافي الأصول الثابتة</span><span dir="ltr" className="font-mono font-bold">{fmt(p2.netFixedAssets)}</span></div>
          <div className="flex justify-between"><span>إجمالي الخصوم</span><span dir="ltr" className="font-mono font-bold">{fmt(p2.totalLiabilities)}</span></div>
          <div className="flex justify-between pt-2 border-t border-slate-200 font-extrabold text-[#0B1F3A]"><span>إجمالي الأصول / الخصوم والملكية</span><span dir="ltr" className="font-mono">{fmt(p2.totalAssets)}</span></div>
        </div>
      </div>
    </div>
  );
}

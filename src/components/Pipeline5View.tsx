import { FileSpreadsheet, Printer, Link2 } from 'lucide-react';
import {
  COMPANY_INFO,
  type AnalyticalTableReport,
  type BudgetGrowthSettings,
  type PayrollSettings,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline4Output,
  type Pipeline5Output,
} from '../types/finance';
import { PrintHeader } from './PrintHeader';
import { exportPipeline5Excel } from '../utils/excelExport';

interface Pipeline5ViewProps {
  p1: Pipeline1Output;
  p2: Pipeline2Output;
  p4: Pipeline4Output;
  p5: Pipeline5Output;
  budgetSettings: BudgetGrowthSettings;
  payrollSettings: PayrollSettings;
  customReports: AnalyticalTableReport[];
  yearLabel: string;
  onUpdateBudgetSettings: (patch: Partial<BudgetGrowthSettings>) => void;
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
  yearLabel,
  onUpdateBudgetSettings,
  onNotify,
}: Pipeline5ViewProps) {
  const handleExport = async () => {
    try {
      await exportPipeline5Excel(p1, p2, p4, p5, payrollSettings, budgetSettings, yearLabel);
      onNotify(`تم تصدير خطة الموازنة التقديرية الشاملة ${yearLabel} بالمعادلات الحية والربط بين الأوراق.`);
    } catch {
      onNotify('تعذر تصدير ملف الموازنة.', true);
    }
  };

  const allReports = [...customReports, ...p5.reports];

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
              مربوطة تلقائياً بجدول العنصر البشري (المسار 4) وتولّد تقريراً تحليلياً منفصلاً لكل جدول.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => void handleExport()}
              className="px-3 py-1.5 rounded-lg bg-[#059669] text-white text-xs font-bold hover:bg-[#047857] flex items-center gap-1.5 cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              تصدير الموازنة Excel (معادلات)
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="px-3 py-1.5 rounded-lg bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] flex items-center gap-1.5 cursor-pointer"
            >
              <Printer className="w-3.5 h-3.5" />
              طباعة التقارير التحليلية PDF
            </button>
          </div>
        </div>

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
      <div className="bg-white border border-slate-200 rounded-xl shadow-sm overflow-hidden">
        <div className="px-4 sm:px-5 py-3 bg-slate-50 border-b border-slate-200 text-sm font-extrabold text-[#0B1F3A]">
          جدول الموازنة التقديرية الشاملة (مقارنة بالفعلي 2026)
        </div>
        <div className="table-scroll overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-[#0B1F3A] text-white">
              <tr>
                <th className="px-3 py-2.5 text-right font-bold">البند</th>
                <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">الفعلي 2026 (سنوي)</th>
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
        <h3 className="text-base font-extrabold text-[#0B1F3A]">
          التقارير التحليلية المنفصلة لكل جدول ({allReports.length} تقريراً)
        </h3>
        <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
          {allReports.map((rep) => (
            <article
              key={rep.id}
              className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 shadow-sm space-y-3"
            >
              <div className="border-b border-[#C89B3C]/40 pb-2 flex items-center justify-between gap-2">
                <h4 className="text-sm font-extrabold text-[#0B1F3A]">{rep.tableTitle}</h4>
                <span className="text-[10px] font-bold text-[#8C6A1D] whitespace-nowrap">تقرير تحليلي</span>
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
            </article>
          ))}
        </div>
      </div>
    </div>
  );
}

import {
  ArrowLeft,
  BarChart3,
  CheckCircle2,
  GitMerge,
  Landmark,
  Receipt,
  Users,
  AlertTriangle,
} from 'lucide-react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Legend,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import {
  COMPANY_INFO,
  type ActiveTab,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline3Output,
  type Pipeline4Output,
  type Pipeline5Output,
} from '../types/finance';

interface HubOverviewViewProps {
  p1: Pipeline1Output;
  p2: Pipeline2Output;
  p3: Pipeline3Output;
  p4: Pipeline4Output;
  p5: Pipeline5Output;
  ratePercent: number;
  targetYear: string;
  onNavigate: (tab: ActiveTab) => void;
}

const fmtM = (n: number) => `${(n / 1_000_000).toFixed(2)}`;

export function HubOverviewView({
  p1,
  p2,
  p3,
  p4,
  p5,
  ratePercent,
  targetYear,
  onNavigate,
}: HubOverviewViewProps) {
  const budgetChartData = [
    {
      name: 'الإيرادات',
      '2026 الفعلي': Math.round(p5.totalRevenue2026 / 1_000_000),
      [targetYear]: Math.round(p5.totalRevenue2027 / 1_000_000),
    },
    {
      name: 'المصروفات',
      '2026 الفعلي': Math.round(p5.totalExpense2026 / 1_000_000),
      [targetYear]: Math.round(p5.totalExpense2027 / 1_000_000),
    },
    {
      name: 'صافي الربح',
      '2026 الفعلي': Math.round(p5.netProfit2026 / 1_000_000),
      [targetYear]: Math.round(p5.netProfit2027 / 1_000_000),
    },
  ];

  const branchChartData = p4.humanCapitalTable.map((hc) => ({
    name: hc.branch.replace(/^ولاية\s+/, ''),
    'التكلفة السنوية (مليون)': Number((hc.comprehensiveAnnualCost / 1_000_000).toFixed(2)),
  }));

  const cards: {
    tab: ActiveTab;
    num: string;
    title: string;
    desc: string;
    kpi: string;
    statusOk: boolean;
    statusText: string;
    icon: typeof Receipt;
  }[] = [
    {
      tab: 'pipeline1',
      num: '1',
      title: 'قائمة الدخل ← الرواجع الشهرية',
      desc: 'تصنيف الإيرادات والمصروفات، التحليل الرأسي، والتغير الشهري ومطابقة الصافي.',
      kpi: `صافي الربح: ${fmtM(p1.netProfit)} مليون ${COMPANY_INFO.currency}`,
      statusOk: p1.isReconciled,
      statusText: p1.isReconciled ? 'مطابق (0.00)' : `فرق: ${p1.reconciliationDiff}`,
      icon: Receipt,
    },
    {
      tab: 'pipeline2',
      num: '2',
      title: 'الميزانية ← المركز المالي',
      desc: 'كتل الأصول والخصوم وحقوق الملكية مع فحص التوازن والنسب المالية.',
      kpi: `الأصول: ${fmtM(p2.totalAssets)} مليون ${COMPANY_INFO.currency}`,
      statusOk: p2.isBalanced,
      statusText: p2.isBalanced ? 'متوازن ومطابق' : `عدم توازن: ${p2.balanceDiff}`,
      icon: Landmark,
    },
    {
      tab: 'pipeline3',
      num: '3',
      title: 'الدمج والمطابقة الإلزامية',
      desc: 'ربط قائمة الدخل بالميزانية وجدول الرواتب في ملف شامل واحد للبنك المركزي.',
      kpi: `${p3.matchedCount} من ${p3.checks.length} فحوصات مطابقة`,
      statusOk: p3.allMatched,
      statusText: p3.allMatched ? 'مطابقة كاملة' : `${p3.unmatchedCount} يحتاج مراجعة`,
      icon: GitMerge,
    },
    {
      tab: 'pipeline4',
      num: '4',
      title: `المرتبات ← ${targetYear} والعنصر البشري`,
      desc: '19 عموداً إلزامياً مع خلية Rate_Cell، بدل اللبس، وتقارير الولايات المنفصلة.',
      kpi: `${p4.grandTotals.employeeCount} موظف · نسبة ${ratePercent}%`,
      statusOk: p4.auditIssues.length === 0,
      statusText:
        p4.auditIssues.length === 0 ? 'تدقيق سليم' : `${p4.auditIssues.length} ملاحظة تدقيق`,
      icon: Users,
    },
    {
      tab: 'pipeline5',
      num: '5',
      title: `خطة الموازنة الشاملة ${targetYear}`,
      desc: 'ربط العنصر البشري تلقائياً مع التقارير التحليلية المنفصلة لكل جدول.',
      kpi: `صافي مقدر: ${fmtM(p5.netProfit2027)} مليون ${COMPANY_INFO.currency}`,
      statusOk: p5.netProfit2027 >= 0,
      statusText: `${p5.reports.length} تقارير تحليلية جاهزة`,
      icon: BarChart3,
    },
  ];

  return (
    <div className="space-y-6">
      {/* Executive KPI Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-white border border-slate-200 border-r-4 border-r-[#0B1F3A] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">إجمالي الأصول (المركز المالي)</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {fmtM(p2.totalAssets)}
            </span>
            <span className="text-xs font-bold text-slate-500">مليون {COMPANY_INFO.currency}</span>
          </div>
          <div className="mt-1 text-[11px] font-bold text-[#047857]">
            {p2.isBalanced ? 'متوازن ومطابق تماماً' : `فرق توازن: ${p2.balanceDiff}`}
          </div>
        </div>

        <div className="bg-white border border-slate-200 border-r-4 border-r-[#059669] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">صافي الربح الشهري (الراجعة)</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {fmtM(p1.netProfit)}
            </span>
            <span className="text-xs font-bold text-slate-500">مليون {COMPANY_INFO.currency}</span>
          </div>
          <div className="mt-1 text-[11px] font-bold text-[#047857]">
            الإيرادات: <span dir="ltr" className="tabular-nums">{fmtM(p1.totalRevenues)}</span> مليون
          </div>
        </div>

        <div className="bg-white border border-slate-200 border-r-4 border-r-[#C89B3C] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">التكلفة السنوية للعنصر البشري</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {fmtM(p4.grandTotals.comprehensiveAnnualCost)}
            </span>
            <span className="text-xs font-bold text-slate-500">مليون {COMPANY_INFO.currency}</span>
          </div>
          <div className="mt-1 text-[11px] font-bold text-[#8C6A1D]">
            {p4.grandTotals.employeeCount} موظف · زيادة مطبقة: <span dir="ltr">{ratePercent}%</span>
          </div>
        </div>

        <div className="bg-white border border-slate-200 border-r-4 border-r-[#0B1F3A] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">صافي ربح موازنة {targetYear}</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {fmtM(p5.netProfit2027)}
            </span>
            <span className="text-xs font-bold text-slate-500">مليون {COMPANY_INFO.currency}</span>
          </div>
          <div className="mt-1 text-[11px] font-bold text-slate-500">
            حالة المطابقة: <span className={p3.allMatched ? 'text-[#047857]' : 'text-[#B45309]'}>{p3.matchedCount}/{p3.checks.length} مطابق</span>
          </div>
        </div>
      </div>

      {/* 5 Transformation Pipeline Cards */}
      <div>
        <h2 className="text-sm sm:text-base font-extrabold text-[#0B1F3A] mb-3">
          مسارات التحويل والمعالجة المالية الخمسة
        </h2>
        <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
          {cards.map((c) => {
            const Icon = c.icon;
            return (
              <button
                key={c.tab}
                type="button"
                onClick={() => onNavigate(c.tab)}
                className="text-right bg-white border border-slate-200 hover:border-[#C89B3C] rounded-xl p-5 shadow-sm transition-all flex flex-col justify-between gap-4 cursor-pointer group"
              >
                <div className="space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2.5">
                      <span className="w-8 h-8 rounded-lg bg-[#0B1F3A] text-[#C89B3C] font-extrabold text-sm flex items-center justify-center shrink-0">
                        {c.num}
                      </span>
                      <Icon className="w-4 h-4 text-[#0B1F3A]" />
                    </div>
                    <span
                      className={`inline-flex items-center gap-1 text-[11px] font-bold ${
                        c.statusOk ? 'text-[#047857]' : 'text-[#B45309]'
                      }`}
                    >
                      {c.statusOk ? (
                        <CheckCircle2 className="w-3.5 h-3.5" />
                      ) : (
                        <AlertTriangle className="w-3.5 h-3.5" />
                      )}
                      {c.statusText}
                    </span>
                  </div>
                  <h3 className="text-sm sm:text-base font-extrabold text-[#0B1F3A]">
                    {c.title}
                  </h3>
                  <p className="text-xs text-slate-600 leading-relaxed">{c.desc}</p>
                </div>

                <div className="pt-3 border-t border-slate-100 flex items-center justify-between gap-2 text-xs">
                  <span className="font-bold text-[#0B1F3A]">{c.kpi}</span>
                  <span className="text-[#8C6A1D] font-bold inline-flex items-center gap-1 group-hover:translate-x-[-2px] transition-transform">
                    فتح المسار
                    <ArrowLeft className="w-3.5 h-3.5" />
                  </span>
                </div>
              </button>
            );
          })}
        </div>
      </div>

      {/* Executive Charts */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 shadow-sm">
          <h3 className="text-sm font-extrabold text-[#0B1F3A] mb-3">
            مقارنة الفعلي 2026 مع موازنة {targetYear} (مليون {COMPANY_INFO.currency})
          </h3>
          <div className="h-64 w-full" dir="ltr">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={budgetChartData} margin={{ top: 10, right: 16, left: 0, bottom: 5 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                <XAxis dataKey="name" tick={{ fontSize: 12, fill: '#0B1F3A' }} />
                <YAxis tick={{ fontSize: 11, fill: '#475569' }} />
                <Tooltip />
                <Legend wrapperStyle={{ fontSize: 12 }} />
                <Bar dataKey="2026 الفعلي" fill="#0B1F3A" radius={[4, 4, 0, 0]} />
                <Bar dataKey={targetYear} fill="#C89B3C" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 shadow-sm">
          <h3 className="text-sm font-extrabold text-[#0B1F3A] mb-3">
            التكلفة السنوية الشاملة للمرتبات حسب الفرع (مليون {COMPANY_INFO.currency})
          </h3>
          <div className="h-64 w-full" dir="ltr">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={branchChartData} margin={{ top: 10, right: 16, left: 0, bottom: 5 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                <XAxis dataKey="name" tick={{ fontSize: 12, fill: '#0B1F3A' }} />
                <YAxis tick={{ fontSize: 11, fill: '#475569' }} />
                <Tooltip />
                <Bar dataKey="التكلفة السنوية (مليون)" fill="#059669" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>
    </div>
  );
}

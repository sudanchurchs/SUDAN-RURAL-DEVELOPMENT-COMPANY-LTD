import {
  ArrowLeft,
  BarChart3,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  GitMerge,
  Landmark,
  Receipt,
  Trash2,
  Upload,
  Users,
  AlertTriangle,
  HardDrive,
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
  type TemplateMeta,
  type TemplateSlotId,
} from '../types/finance';
import type { SavedUploadedFileMeta, UploadPipelineId } from '../utils/storageEngine';
import { TemplateLibraryPanel } from './TemplateLibraryPanel';

interface HubOverviewViewProps {
  p1: Pipeline1Output;
  p2: Pipeline2Output;
  p3: Pipeline3Output;
  p4: Pipeline4Output;
  p5: Pipeline5Output;
  ratePercent: number;
  targetYear: string;
  uploadedFiles: SavedUploadedFileMeta[];
  uploadedReportsCount: number;
  templates: TemplateMeta[];
  onUploadTemplate: (slot: TemplateSlotId, file: File) => Promise<void>;
  onDownloadTemplate: (slot: TemplateSlotId) => Promise<void>;
  onDeleteTemplate: (slot: TemplateSlotId) => Promise<void>;
  onDownloadSavedFile: (id: string) => void;
  onDeleteSavedFile: (id: string) => void;
  onNavigate: (tab: ActiveTab) => void;
}

const fmtM = (n: number) => `${(n / 1_000_000).toFixed(2)}`;

const fmtBytes = (bytes: number) => {
  if (!Number.isFinite(bytes) || bytes <= 0) return '—';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
};

const PIPELINE_LABEL: Record<UploadPipelineId, string> = {
  pipeline1: 'المسار (1) — قائمة الدخل',
  pipeline2: 'المسار (2) — الميزانية',
  pipeline4: 'المسار (4) — المرتبات',
  pipeline5: 'المسار (5) — الموازنة والتحليل',
};

export function HubOverviewView({
  p1,
  p2,
  p3,
  p4,
  p5,
  ratePercent,
  targetYear,
  uploadedFiles,
  uploadedReportsCount,
  templates,
  onUploadTemplate,
  onDownloadTemplate,
  onDeleteTemplate,
  onDownloadSavedFile,
  onDeleteSavedFile,
  onNavigate,
}: HubOverviewViewProps) {
  const hasP1 = p1.lines.length > 0;
  const hasP2 = p2.lines.length > 0;
  const hasP4 = p4.grandTotals.employeeCount > 0;
  const hasAnyFinancial = hasP1 || hasP2 || hasP4;
  const totalReports = uploadedReportsCount + p5.reports.length;
  const yearLabel = targetYear.trim() || 'المستهدفة';

  const budgetChartData = [
    {
      name: 'الإيرادات',
      'الأساس السنوي': Math.round(p5.totalRevenue2026 / 1_000_000),
      [yearLabel]: Math.round(p5.totalRevenue2027 / 1_000_000),
    },
    {
      name: 'المصروفات',
      'الأساس السنوي': Math.round(p5.totalExpense2026 / 1_000_000),
      [yearLabel]: Math.round(p5.totalExpense2027 / 1_000_000),
    },
    {
      name: 'صافي الربح',
      'الأساس السنوي': Math.round(p5.netProfit2026 / 1_000_000),
      [yearLabel]: Math.round(p5.netProfit2027 / 1_000_000),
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
    hasData: boolean;
    statusOk: boolean;
    statusText: string;
    icon: typeof Receipt;
  }[] = [
    {
      tab: 'pipeline1',
      num: '1',
      title: 'قائمة الدخل ← الرواجع الشهرية',
      desc: 'تصنيف الإيرادات والمصروفات، التحليل الرأسي، والتغير الشهري ومطابقة الصافي.',
      kpi: hasP1
        ? `صافي الربح: ${fmtM(p1.netProfit)} مليون ${COMPANY_INFO.currency}`
        : 'بانتظار رفع ملف قائمة الدخل',
      hasData: hasP1,
      statusOk: hasP1 && p1.isReconciled,
      statusText: !hasP1
        ? 'فارغ'
        : p1.isReconciled
          ? 'مطابق (0.00)'
          : `فرق: ${p1.reconciliationDiff}`,
      icon: Receipt,
    },
    {
      tab: 'pipeline2',
      num: '2',
      title: 'الميزانية ← المركز المالي',
      desc: 'كتل الأصول والخصوم وحقوق الملكية مع فحص التوازن والنسب المالية.',
      kpi: hasP2
        ? `الأصول: ${fmtM(p2.totalAssets)} مليون ${COMPANY_INFO.currency}`
        : 'بانتظار رفع ملف الميزانية',
      hasData: hasP2,
      statusOk: hasP2 && p2.isBalanced,
      statusText: !hasP2
        ? 'فارغ'
        : p2.isBalanced
          ? 'متوازن ومطابق'
          : `عدم توازن: ${p2.balanceDiff}`,
      icon: Landmark,
    },
    {
      tab: 'pipeline3',
      num: '3',
      title: 'الدمج والمطابقة الإلزامية',
      desc: 'ربط قائمة الدخل بالميزانية وجدول الرواتب في ملف شامل واحد للبنك المركزي.',
      kpi: hasAnyFinancial
        ? `${p3.matchedCount} من ${p3.checks.length} فحوصات مطابقة`
        : 'بانتظار رفع الملفات للمطابقة',
      hasData: hasAnyFinancial,
      statusOk: hasAnyFinancial && p3.allMatched,
      statusText: !hasAnyFinancial
        ? 'فارغ'
        : p3.allMatched
          ? 'مطابقة كاملة'
          : `${p3.unmatchedCount} يحتاج مراجعة`,
      icon: GitMerge,
    },
    {
      tab: 'pipeline4',
      num: '4',
      title: targetYear.trim()
        ? `المرتبات ← ${targetYear} والعنصر البشري`
        : 'المرتبات والعنصر البشري',
      desc: '19 عموداً إلزامياً مع خلية Rate_Cell، بدل اللبس، وتقارير الولايات المنفصلة.',
      kpi: hasP4
        ? `${p4.grandTotals.employeeCount} موظف · نسبة ${ratePercent}%`
        : 'بانتظار رفع ملف المرتبات',
      hasData: hasP4,
      statusOk: hasP4 && p4.auditIssues.length === 0,
      statusText: !hasP4
        ? 'فارغ'
        : p4.auditIssues.length === 0
          ? 'تدقيق سليم'
          : `${p4.auditIssues.length} ملاحظة تدقيق`,
      icon: Users,
    },
    {
      tab: 'pipeline5',
      num: '5',
      title: targetYear.trim()
        ? `خطة الموازنة الشاملة ${targetYear}`
        : 'الموازنة والتقارير التحليلية',
      desc: 'رفع ملفات الموازنة وتوليد تقارير تحليلية منفصلة لكل جدول مع التصدير Excel/PDF.',
      kpi:
        totalReports > 0
          ? `${totalReports} تقارير تحليلية محفوظة`
          : 'بانتظار رفع ملف للتحليل',
      hasData: totalReports > 0,
      statusOk: totalReports > 0,
      statusText: totalReports > 0 ? `${totalReports} تقرير جاهز` : 'فارغ',
      icon: BarChart3,
    },
  ];

  return (
    <div className="space-y-6">
      {/* Executive Empty Welcome Banner when no files uploaded yet */}
      {!hasAnyFinancial && uploadedFiles.length === 0 && totalReports === 0 && (
        <div className="bg-white border-2 border-dashed border-[#C89B3C]/60 rounded-xl p-6 text-center space-y-3 shadow-sm">
          <div className="w-12 h-12 mx-auto rounded-full bg-[#F8F0DC] flex items-center justify-center">
            <Upload className="w-6 h-6 text-[#8C6A1D]" />
          </div>
          <h2 className="text-base font-extrabold text-[#0B1F3A]">
            النظام فارغ تماماً وجاهز لاستقبال ملفاتك
          </h2>
          <p className="text-xs text-slate-600 max-w-xl mx-auto leading-relaxed">
            تم مسح جميع الملفات والبيانات التجريبية. اختر أي مسار أدناه لرفع ملف Excel أو CSV حقيقي؛
            سيُحفظ الملف الأصلي وجميع النتائج والتقارير المستخرجة منه تلقائياً داخل المتصفح وتبقى محفوظة حتى بعد إغلاق الصفحة أو تحديثها.
          </p>
        </div>
      )}

      {/* Executive KPI Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-white border border-slate-200 border-r-4 border-r-[#0B1F3A] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">إجمالي الأصول (المركز المالي)</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {hasP2 ? fmtM(p2.totalAssets) : '—'}
            </span>
            {hasP2 && (
              <span className="text-xs font-bold text-slate-500">مليون {COMPANY_INFO.currency}</span>
            )}
          </div>
          <div
            className={`mt-1 text-[11px] font-bold ${
              !hasP2 ? 'text-slate-400' : p2.isBalanced ? 'text-[#047857]' : 'text-[#DC2626]'
            }`}
          >
            {!hasP2
              ? 'لم يُرفع ملف ميزانية بعد'
              : p2.isBalanced
                ? 'متوازن ومطابق تماماً'
                : `فرق توازن: ${p2.balanceDiff}`}
          </div>
        </div>

        <div className="bg-white border border-slate-200 border-r-4 border-r-[#059669] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">صافي الربح الشهري (الراجعة)</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {hasP1 ? fmtM(p1.netProfit) : '—'}
            </span>
            {hasP1 && (
              <span className="text-xs font-bold text-slate-500">مليون {COMPANY_INFO.currency}</span>
            )}
          </div>
          <div className={`mt-1 text-[11px] font-bold ${hasP1 ? 'text-[#047857]' : 'text-slate-400'}`}>
            {hasP1 ? (
              <>
                الإيرادات: <span dir="ltr" className="tabular-nums">{fmtM(p1.totalRevenues)}</span> مليون
              </>
            ) : (
              'لم يُرفع ملف قائمة دخل بعد'
            )}
          </div>
        </div>

        <div className="bg-white border border-slate-200 border-r-4 border-r-[#C89B3C] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">التكلفة السنوية للعنصر البشري</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {hasP4 ? fmtM(p4.grandTotals.comprehensiveAnnualCost) : '—'}
            </span>
            {hasP4 && (
              <span className="text-xs font-bold text-slate-500">مليون {COMPANY_INFO.currency}</span>
            )}
          </div>
          <div className={`mt-1 text-[11px] font-bold ${hasP4 ? 'text-[#8C6A1D]' : 'text-slate-400'}`}>
            {hasP4 ? (
              <>
                {p4.grandTotals.employeeCount} موظف · زيادة مطبقة: <span dir="ltr">{ratePercent}%</span>
              </>
            ) : (
              'لم يُرفع ملف مرتبات بعد'
            )}
          </div>
        </div>

        <div className="bg-white border border-slate-200 border-r-4 border-r-[#0B1F3A] rounded-xl p-4 shadow-sm">
          <div className="text-xs font-semibold text-slate-500">الملفات والتقارير المحفوظة</div>
          <div className="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
            <span dir="ltr" className="text-xl font-extrabold text-[#0B1F3A] tabular-nums">
              {uploadedFiles.length}
            </span>
            <span className="text-xs font-bold text-slate-500">ملف مرفوع</span>
          </div>
          <div className="mt-1 text-[11px] font-bold text-slate-500">
            التقارير المحفوظة: <span className="text-[#047857] tabular-nums">{totalReports}</span>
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
                        !c.hasData
                          ? 'text-slate-400'
                          : c.statusOk
                            ? 'text-[#047857]'
                            : 'text-[#B45309]'
                      }`}
                    >
                      {c.hasData &&
                        (c.statusOk ? (
                          <CheckCircle2 className="w-3.5 h-3.5" />
                        ) : (
                          <AlertTriangle className="w-3.5 h-3.5" />
                        ))}
                      {c.statusText}
                    </span>
                  </div>
                  <h3 className="text-sm sm:text-base font-extrabold text-[#0B1F3A]">
                    {c.title}
                  </h3>
                  <p className="text-xs text-slate-600 leading-relaxed">{c.desc}</p>
                </div>

                <div className="pt-3 border-t border-slate-100 flex items-center justify-between gap-2 text-xs">
                  <span className={`font-bold ${c.hasData ? 'text-[#0B1F3A]' : 'text-slate-400'}`}>
                    {c.kpi}
                  </span>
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

      {/* Reference Templates Library (Income, Balance, Central Bank Returns, Payroll) */}
      <TemplateLibraryPanel
        templates={templates}
        onUploadTemplate={onUploadTemplate}
        onDownloadTemplate={onDownloadTemplate}
        onDeleteTemplate={onDeleteTemplate}
      />

      {/* Saved Uploaded Files Archive */}
      <div className="bg-white border border-slate-200 rounded-xl shadow-sm overflow-hidden">
        <div className="px-4 sm:px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          <h3 className="text-sm font-extrabold text-[#0B1F3A] flex items-center gap-2">
            <HardDrive className="w-4 h-4 text-[#8C6A1D]" />
            أرشيف الملفات المرفوعة والمحفوظة ({uploadedFiles.length})
          </h3>
          <span className="text-[11px] font-bold text-[#047857]">
            محفوظة محلياً في قاعدة بيانات المتصفح (IndexedDB)
          </span>
        </div>

        {uploadedFiles.length === 0 ? (
          <div className="p-6 text-center text-xs text-slate-500">
            لا توجد ملفات مرفوعة حتى الآن. عند رفع أي ملف Excel أو CSV سيظهر هنا تلقائياً مع إمكانية إعادة تحميله في أي وقت.
          </div>
        ) : (
          <div className="table-scroll overflow-x-auto">
            <table className="w-full text-xs">
              <thead className="bg-[#0B1F3A] text-white">
                <tr>
                  <th className="px-3 py-2.5 text-right font-bold">اسم الملف</th>
                  <th className="px-3 py-2.5 text-right font-bold">المسار</th>
                  <th className="px-3 py-2.5 text-right font-bold">ملخص الاستخراج</th>
                  <th className="px-3 py-2.5 text-left font-bold whitespace-nowrap">الحجم</th>
                  <th className="px-3 py-2.5 text-right font-bold whitespace-nowrap">تاريخ الحفظ</th>
                  <th className="px-3 py-2.5 text-center font-bold whitespace-nowrap">إجراءات</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {uploadedFiles.map((file) => (
                  <tr key={file.id} className="hover:bg-slate-50">
                    <td className="px-3 py-2.5 font-bold text-[#0B1F3A]">
                      <span className="inline-flex items-center gap-1.5">
                        <FileSpreadsheet className="w-3.5 h-3.5 text-[#059669] shrink-0" />
                        <span>{file.fileName}</span>
                      </span>
                    </td>
                    <td className="px-3 py-2.5 text-slate-600 whitespace-nowrap">
                      {PIPELINE_LABEL[file.pipeline] ?? file.pipeline}
                    </td>
                    <td className="px-3 py-2.5 text-[#047857] font-semibold">
                      {file.summary}
                    </td>
                    <td dir="ltr" className="px-3 py-2.5 text-left font-mono text-slate-500 whitespace-nowrap">
                      {fmtBytes(file.fileSize)}
                    </td>
                    <td className="px-3 py-2.5 text-slate-500 whitespace-nowrap">
                      {file.uploadedAt}
                    </td>
                    <td className="px-3 py-2.5 text-center whitespace-nowrap">
                      <div className="inline-flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => onDownloadSavedFile(file.id)}
                          className="px-2 py-1 rounded bg-[#ECFDF5] border border-emerald-200 text-[#047857] font-bold hover:bg-[#d1fae5] inline-flex items-center gap-1 cursor-pointer"
                          title="تنزيل الملف الأصلي المحفوظ"
                        >
                          <Download className="w-3 h-3" />
                          تنزيل
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteSavedFile(file.id)}
                          className="px-2 py-1 rounded bg-[#FEF2F2] border border-red-200 text-[#DC2626] font-bold hover:bg-red-100 inline-flex items-center gap-1 cursor-pointer"
                          title="حذف الملف من الأرشيف"
                        >
                          <Trash2 className="w-3 h-3" />
                          حذف
                        </button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Executive Charts — only rendered once real data is uploaded */}
      {(hasP1 || hasP4) && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {hasP1 && (
            <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 shadow-sm">
              <h3 className="text-sm font-extrabold text-[#0B1F3A] mb-3">
                مقارنة الأساس السنوي مع موازنة {yearLabel} (مليون {COMPANY_INFO.currency})
              </h3>
              <div className="h-64 w-full" dir="ltr">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={budgetChartData} margin={{ top: 10, right: 16, left: 0, bottom: 5 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                    <XAxis dataKey="name" tick={{ fontSize: 12, fill: '#0B1F3A' }} />
                    <YAxis tick={{ fontSize: 11, fill: '#475569' }} />
                    <Tooltip />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="الأساس السنوي" fill="#0B1F3A" radius={[4, 4, 0, 0]} />
                    <Bar dataKey={yearLabel} fill="#C89B3C" radius={[4, 4, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}

          {hasP4 && (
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
          )}
        </div>
      )}
    </div>
  );
}

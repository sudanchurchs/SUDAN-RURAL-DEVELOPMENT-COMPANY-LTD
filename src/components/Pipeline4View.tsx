import { useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  FileDown,
  FileSpreadsheet,
  Loader2,
  Plus,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  COMPANY_INFO,
  type CustomPayrollColumn,
  type IngestionStats,
  type PayrollEmployeeRaw,
  type PayrollSettings,
  type Pipeline4Output,
  type RawSheetPreview,
  type TemplateMeta,
} from '../types/finance';
import { PrintHeader } from './PrintHeader';
import { exportPipeline4Excel } from '../utils/excelExport';
import { exportPipeline4Pdf } from '../utils/pdfExport';

interface Pipeline4ViewProps {
  p4: Pipeline4Output;
  settings: PayrollSettings;
  yearLabel: string;
  onYearChange: (y: string) => void;
  onUpdateSettings: (patch: Partial<PayrollSettings>) => void;
  onUpdateEmployee: (id: string, patch: Partial<PayrollEmployeeRaw>) => void;
  onAddEmployee: (emp: PayrollEmployeeRaw) => void;
  onDeleteEmployee: (id: string) => void;
  onAddCustomColumn: (col: CustomPayrollColumn) => void;
  onRemoveCustomColumn: (id: string) => void;
  onUploadFile: (file: File) => Promise<void>;
  rawSheets?: RawSheetPreview[];
  stats?: IngestionStats;
  payrollTemplateMeta?: TemplateMeta;
  onGetTemplateBuffer?: () => Promise<ArrayBuffer | null>;
  onNotify: (msg: string, isError?: boolean) => void;
}

const fmt = (n: number) => Math.round(n).toLocaleString('en-US');

export function Pipeline4View({
  p4,
  settings,
  yearLabel,
  onYearChange,
  onUpdateSettings,
  onUpdateEmployee,
  onAddEmployee,
  onDeleteEmployee,
  onAddCustomColumn,
  onRemoveCustomColumn,
  onUploadFile,
  stats,
  payrollTemplateMeta,
  onGetTemplateBuffer,
  onNotify,
}: Pipeline4ViewProps) {
  const [branchFilter, setBranchFilter] = useState<string>('all');
  const [newColLabel, setNewColLabel] = useState('');
  const [newColFormula, setNewColFormula] = useState('');
  const [newColBranch, setNewColBranch] = useState('all');
  const [showAddCol, setShowAddCol] = useState(false);
  const [exportingExcel, setExportingExcel] = useState(false);
  const [exportingPdf, setExportingPdf] = useState(false);
  const fileRef = useRef<HTMLInputElement>(null);

  const visibleGroups =
    branchFilter === 'all'
      ? p4.branchGroups
      : p4.branchGroups.filter((g) => g.branch === branchFilter);

  const handleFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    e.target.value = '';
    if (!f) return;
    await onUploadFile(f);
  };

  const hasEmployees = p4.grandTotals.employeeCount > 0;

  const handleExport = async () => {
    if (!hasEmployees) {
      onNotify('لا توجد بيانات موظفين للتصدير بعد. ارفع ملف المرتبات أولاً.', true);
      return;
    }
    setExportingExcel(true);
    try {
      const tplBuf = onGetTemplateBuffer ? await onGetTemplateBuffer() : null;
      await exportPipeline4Excel(p4, settings, yearLabel || 'المعدلة', tplBuf);
      onNotify(
        tplBuf
          ? `تم تصدير جدول مرتبات ${yearLabel || 'المعدلة'} بنفس نموذجك المحفوظ مع كافة الأعمدة الإضافية.`
          : `تم تصدير جدول مرتبات ${yearLabel || 'المعدلة'} وجدول العنصر البشري كملف Excel بالمعادلات الحية.`
      );
    } catch {
      onNotify('تعذر تصدير ملف Excel.', true);
    } finally {
      setExportingExcel(false);
    }
  };

  const handleExportPdf = async () => {
    if (!hasEmployees) {
      onNotify('لا توجد بيانات موظفين لتصديرها إلى PDF. ارفع ملف المرتبات أولاً.', true);
      return;
    }
    setExportingPdf(true);
    try {
      await exportPipeline4Pdf(p4, settings, yearLabel || 'المعدلة');
      onNotify(`تم تصدير ملف المرتبات المعدل (${yearLabel || 'المعدلة'}) كملف PDF بنجاح.`);
    } catch {
      onNotify('تعذر إنشاء ملف PDF. حاول مرة أخرى.', true);
    } finally {
      setExportingPdf(false);
    }
  };

  const handleCreateCol = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newColLabel.trim() || !newColFormula.trim()) {
      onNotify('أدخل اسم العمود والمعادلة أو القيمة الثابتة.', true);
      return;
    }
    onAddCustomColumn({
      id: `col-${Date.now()}`,
      label: newColLabel.trim(),
      formula: newColFormula.trim(),
      branchFilter: newColBranch === 'all' ? undefined : newColBranch,
      includeInMonthly: true,
    });
    setNewColLabel('');
    setNewColFormula('');
    setNewColBranch('all');
    setShowAddCol(false);
    onNotify(`تم إضافة عمود «${newColLabel.trim()}» وإعادة الحساب لحظياً.`);
  };

  return (
    <div className="space-y-5">
      <PrintHeader
        title={`المسار (4): جدول المرتبات والمزايا وجدول العنصر البشري — ${yearLabel}`}
        subtitle={`نسبة التعديل (Rate_Cell): ${settings.ratePercent}% · بدل اللبس: ${settings.clothingMonths} شهور`}
        periodLabel={yearLabel}
      />

      {/* Prominent Central Control Bar (Rate_Cell + Scope + Clothing + Export) */}
      <div className="no-print bg-white border-2 border-[#C89B3C]/60 rounded-xl p-4 sm:p-5 shadow-sm space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-[#0B1F3A]">
              خلية التحكم المركزية (Rate_Cell) وإعدادات المرتبات — {yearLabel}
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              أي تعديل هنا يُعيد حساب جميع الموظفين، الفروع، جدول العنصر البشري، وموازنة {yearLabel} لحظياً.
            </p>
            {payrollTemplateMeta && (
              <div className="mt-1 text-[11px] font-bold text-[#047857]">
                مرتبط بنموذج المرتبات المحفوظ: «{payrollTemplateMeta.fileName}»
              </div>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input ref={fileRef} type="file" accept=".xlsx,.xls,.xlsm,.xlsb,.ods,.xltx,.xltm,.xlt,.csv,.tsv,.txt,.xml,.dif,.slk" onChange={(e) => void handleFile(e)} className="hidden" />
            <button
              type="button"
              onClick={() => fileRef.current?.click()}
              className="px-3 py-1.5 rounded-lg border border-[#0B1F3A] text-[#0B1F3A] text-xs font-bold hover:bg-slate-50 flex items-center gap-1.5 cursor-pointer"
            >
              <Upload className="w-3.5 h-3.5" />
              رفع ملف مرتبات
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

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 pt-2 border-t border-slate-100">
          {/* Rate_Cell */}
          <div>
            <label htmlFor="rate-cell" className="block text-[11px] font-bold text-[#0B1F3A] mb-1">
              نسبة الزيادة / التعديل (Rate_Cell)
            </label>
            <div dir="ltr" className="flex items-center bg-[#ECFDF5] border-2 border-[#059669] rounded-lg px-2.5 py-1.5">
              <input
                id="rate-cell"
                type="number"
                step="0.5"
                value={settings.ratePercent}
                onChange={(e) => onUpdateSettings({ ratePercent: Number(e.target.value) || 0 })}
                className="w-full bg-transparent text-sm font-extrabold text-[#047857] text-center focus:outline-none tabular-nums"
              />
              <span className="text-sm font-extrabold text-[#047857] pl-1">%</span>
            </div>
          </div>

          {/* Apply Scope */}
          <div>
            <label className="block text-[11px] font-bold text-[#0B1F3A] mb-1">نطاق التطبيق</label>
            <select
              value={settings.applyScope}
              onChange={(e) =>
                onUpdateSettings({
                  applyScope: e.target.value as PayrollSettings['applyScope'],
                })
              }
              className="w-full px-2.5 py-2 text-xs font-bold bg-slate-50 border border-slate-200 rounded-lg"
            >
              <option value="basic_and_linked">الأساسي والبدلات النسبية</option>
              <option value="total_gross">على إجمالي المرتب بالكامل</option>
            </select>
          </div>

          {/* Clothing Months */}
          <div>
            <label htmlFor="clothing-months" className="block text-[11px] font-bold text-[#0B1F3A] mb-1">
              مضاعف بدل اللبس (شهور)
            </label>
            <input
              id="clothing-months"
              type="number"
              step="0.5"
              min="0"
              dir="ltr"
              value={settings.clothingMonths}
              onChange={(e) => onUpdateSettings({ clothingMonths: Math.max(0, Number(e.target.value) || 0) })}
              className="w-full px-3 py-1.5 text-sm font-bold text-center bg-slate-50 border border-slate-200 rounded-lg font-mono"
            />
          </div>

          {/* Target Year */}
          <div>
            <label htmlFor="payroll-year" className="block text-[11px] font-bold text-[#0B1F3A] mb-1">
              سنة الجدول (مفتوحة)
            </label>
            <input
              id="payroll-year"
              type="text"
              value={yearLabel}
              onChange={(e) => onYearChange(e.target.value)}
              placeholder="السنة"
              className="w-full px-3 py-1.5 text-sm font-bold text-center bg-slate-50 border border-slate-200 rounded-lg"
            />
          </div>

          {/* Branch Filter */}
          <div>
            <label className="block text-[11px] font-bold text-[#0B1F3A] mb-1">تصفية الولاية / الفرع</label>
            <select
              value={branchFilter}
              onChange={(e) => setBranchFilter(e.target.value)}
              className="w-full px-2.5 py-2 text-xs font-bold bg-slate-50 border border-slate-200 rounded-lg"
            >
              <option value="all">جميع الولايات ({p4.branchGroups.length})</option>
              {p4.branchGroups.map((g) => (
                <option key={g.branch} value={g.branch}>
                  {g.branch} ({g.rows.length})
                </option>
              ))}
            </select>
          </div>
        </div>

        {/* Add Custom Column & Add Employee Actions */}
        <div className="flex flex-wrap items-center gap-2 pt-1">
          <button
            type="button"
            onClick={() => setShowAddCol((v) => !v)}
            className="px-3 py-1.5 rounded-lg bg-[#F8F0DC] border border-[#C89B3C]/40 text-[#0B1F3A] text-xs font-bold hover:bg-[#f0e2be] inline-flex items-center gap-1.5 cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            إضافة عمود / بدل ديناميكي
          </button>
          <button
            type="button"
            onClick={() =>
              onAddEmployee({
                id: `emp-${Date.now()}`,
                branch: branchFilter === 'all' ? (p4.branchGroups[0]?.branch ?? 'عام') : branchFilter,
                name: 'موظف جديد',
                grade: '',
                basic: 0,
                hospitality: 0,
                housing: 0,
                professional: 0,
                mileage: 0,
                costOfLiving: 0,
                expenses: 0,
                childrenAllowance: 0,
                familyAllowance: 0,
                extraAllowances: 0,
                annualBonus: 0,
              })
            }
            className="px-3 py-1.5 rounded-lg border border-slate-200 text-[#0B1F3A] text-xs font-bold hover:bg-slate-50 inline-flex items-center gap-1.5 cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            إضافة موظف
          </button>

          {settings.customColumns.map((col) => (
            <span
              key={col.id}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded bg-slate-100 text-[11px] font-bold text-[#0B1F3A]"
            >
              {col.label}: <span dir="ltr" className="font-mono text-[#047857]">{col.formula}</span>
              {col.branchFilter && <span className="text-slate-500">({col.branchFilter})</span>}
              <button
                type="button"
                onClick={() => onRemoveCustomColumn(col.id)}
                className="text-slate-400 hover:text-[#DC2626] cursor-pointer"
              >
                ×
              </button>
            </span>
          ))}
        </div>

        {showAddCol && (
          <form onSubmit={handleCreateCol} className="bg-slate-50 border border-slate-200 rounded-lg p-3 grid grid-cols-1 sm:grid-cols-4 gap-2 items-end">
            <div>
              <label className="block text-[11px] font-bold mb-1">اسم العمود</label>
              <input
                type="text"
                value={newColLabel}
                onChange={(e) => setNewColLabel(e.target.value)}
                placeholder="مثال: بدل اتصالات"
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold mb-1">القيمة أو المعادلة</label>
              <input
                type="text"
                dir="ltr"
                value={newColFormula}
                onChange={(e) => setNewColFormula(e.target.value)}
                placeholder="15000 أو basic * 0.1"
                className="w-full px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-200 rounded"
              />
            </div>
            <div>
              <label className="block text-[11px] font-bold mb-1">تطبيق على</label>
              <select
                value={newColBranch}
                onChange={(e) => setNewColBranch(e.target.value)}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded"
              >
                <option value="all">جميع الفروع</option>
                {p4.branchGroups.map((g) => (
                  <option key={g.branch} value={g.branch}>{g.branch}</option>
                ))}
              </select>
            </div>
            <button
              type="submit"
              className="py-1.5 px-3 rounded bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] cursor-pointer"
            >
              إضافة وحساب فوراً
            </button>
          </form>
        )}

        {stats && (
          <div className="text-[11px] text-[#047857] bg-[#ECFDF5] rounded px-3 py-1.5 font-semibold">
            تم استيراد «{stats.fileName}»: {stats.rawRowCount} صف · تم تنظيف {stats.cleanedNumericCells} خلية رقمية وتجاهل {stats.ignoredBlankRows} صف فارغ.
          </div>
        )}
      </div>

      {/* Audit Check Banner */}
      {hasEmployees && (
        <div
          className={`rounded-xl px-4 py-3 text-xs font-bold flex flex-wrap items-center justify-between gap-2 border ${
            p4.auditIssues.length === 0 && !p4.grandTotals.hasRoundingVariance
              ? 'bg-[#ECFDF5] text-[#047857] border-emerald-200'
              : 'bg-[#FFFBEB] text-[#B45309] border-amber-200'
          }`}
        >
          <span className="flex items-center gap-2">
            {p4.auditIssues.length === 0 && !p4.grandTotals.hasRoundingVariance ? (
              <CheckCircle2 className="w-4 h-4" />
            ) : (
              <AlertTriangle className="w-4 h-4" />
            )}
            فحص التطابق الأفقي والعمودي: فرق التقريب ={' '}
            <span dir="ltr" className="font-mono">{p4.grandTotals.horizontalVerticalDiff}</span> {COMPANY_INFO.currency}
          </span>
          <span>
            الملاحظات الشاذة: {p4.auditIssues.length}
          </span>
        </div>
      )}

      {/* Full 19-Column Mandatory Payroll Table */}
      <div className="bg-white border border-slate-200 rounded-xl shadow-sm overflow-hidden">
        <div className="table-scroll overflow-x-auto">
          <table className="w-full text-[11px]">
            <thead className="bg-[#0B1F3A] text-white">
              <tr>
                <th className="px-2 py-2.5 text-center whitespace-nowrap">م</th>
                <th className="px-2.5 py-2.5 text-right whitespace-nowrap min-w-[160px]">الاسم</th>
                <th className="px-2 py-2.5 text-right whitespace-nowrap">الدرجة</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">الأساسي</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">العلاوة</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">الأساسي بعد العلاوة</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">الضيافة</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">السكن</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">المهنية</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">الميل</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">غلاء المعيشة</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">المصاريف</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">الأطفال</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">العائلية</th>
                <th className="px-2 py-2.5 text-left whitespace-nowrap">إضافية</th>
                {settings.customColumns.map((col) => (
                  <th key={col.id} className="px-2 py-2.5 text-left whitespace-nowrap bg-[#16345C]">
                    {col.label}
                  </th>
                ))}
                <th className="px-2.5 py-2.5 text-left whitespace-nowrap bg-[#047857]">جملة الشهري</th>
                <th className="px-2.5 py-2.5 text-left whitespace-nowrap">الإجمالي السنوي</th>
                <th className="px-2.5 py-2.5 text-left whitespace-nowrap">بدل اللبس</th>
                <th className="px-2.5 py-2.5 text-left whitespace-nowrap bg-[#8C6A1D]">التكلفة الشاملة</th>
                <th className="no-print px-2 py-2.5 text-center whitespace-nowrap"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {visibleGroups.length === 0 ? (
                <tr>
                  <td colSpan={20 + settings.customColumns.length} className="px-4 py-10 text-center text-xs text-slate-500">
                    لا توجد بيانات مرتبات مرفوعة بعد. ارفع ملف المرتبات (Excel/CSV) ليتم تطبيق النسبة وتوليد الجداول وحفظها تلقائياً.
                  </td>
                </tr>
              ) : (
                visibleGroups.map((bg) => (
                  <BranchSection
                    key={bg.branch}
                    group={bg}
                    customColumns={settings.customColumns}
                    onUpdateEmployee={onUpdateEmployee}
                    onDeleteEmployee={onDeleteEmployee}
                  />
                ))
              )}

              {/* Grand Total Row */}
              <tr className="bg-[#0B1F3A] text-white font-extrabold">
                <td className="px-2 py-2.5 text-center">—</td>
                <td className="px-2.5 py-2.5 whitespace-nowrap">الإجمالي العام ({p4.grandTotals.employeeCount} موظف)</td>
                <td className="px-2 py-2.5">—</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.basic)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.increment)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.basicAfterIncrement)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.hospitality)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.housing)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.professional)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.mileage)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.costOfLiving)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.expenses)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.childrenAllowance)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.familyAllowance)}</td>
                <td dir="ltr" className="px-2 py-2.5 text-left font-mono">{fmt(p4.grandTotals.extraAllowances)}</td>
                {settings.customColumns.map((col) => (
                  <td key={col.id} dir="ltr" className="px-2 py-2.5 text-left font-mono">
                    {fmt(p4.grandTotals.customTotals[col.id] ?? 0)}
                  </td>
                ))}
                <td dir="ltr" className="px-2.5 py-2.5 text-left font-mono bg-[#047857]">{fmt(p4.grandTotals.monthlyTotal)}</td>
                <td dir="ltr" className="px-2.5 py-2.5 text-left font-mono">{fmt(p4.grandTotals.annualTotal)}</td>
                <td dir="ltr" className="px-2.5 py-2.5 text-left font-mono">{fmt(p4.grandTotals.clothingAllowance)}</td>
                <td dir="ltr" className="px-2.5 py-2.5 text-left font-mono bg-[#8C6A1D]">{fmt(p4.grandTotals.comprehensiveAnnualCost)}</td>
                <td className="no-print"></td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {/* Auto-Generated Human Capital Table (جدول العنصر البشري — الموازنة التقديرية) */}
      <div className="bg-white border border-slate-200 rounded-xl shadow-sm overflow-hidden">
        <div className="px-4 sm:px-5 py-3 bg-[#F8F0DC] border-b border-[#C89B3C]/40 flex flex-wrap items-center justify-between gap-2">
          <h3 className="text-sm font-extrabold text-[#0B1F3A]">
            جدول العنصر البشري — مُرحَّل تلقائياً إلى الموازنة التقديرية {yearLabel}
          </h3>
          <span className="text-xs font-bold text-[#047857]">مربوط لحظياً بالمسار (5)</span>
        </div>
        <div className="table-scroll overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-[#0B1F3A] text-white">
              <tr>
                <th className="px-3 py-2.5 text-right font-bold">الولاية / الفرع</th>
                <th className="px-3 py-2.5 text-center font-bold">العدد</th>
                <th className="px-3 py-2.5 text-left font-bold">المرتب الشهري</th>
                <th className="px-3 py-2.5 text-left font-bold">الإجمالي السنوي</th>
                <th className="px-3 py-2.5 text-left font-bold">بدل اللبس</th>
                <th className="px-3 py-2.5 text-left font-bold">المكافآت السنوية</th>
                <th className="px-3 py-2.5 text-left font-bold">التكلفة السنوية الشاملة</th>
                <th className="px-3 py-2.5 text-left font-bold">النسبة %</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {p4.humanCapitalTable.length === 0 ? (
                <tr>
                  <td colSpan={8} className="px-4 py-6 text-center text-xs text-slate-500">
                    سيظهر ملخص العنصر البشري هنا تلقائياً فور رفع ملف المرتبات.
                  </td>
                </tr>
              ) : (
                p4.humanCapitalTable.map((hc) => (
                  <tr key={hc.branch} className="hover:bg-slate-50">
                    <td className="px-3 py-2 font-bold text-[#0B1F3A]">{hc.branch}</td>
                    <td className="px-3 py-2 text-center tabular-nums">{hc.employeeCount}</td>
                    <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(hc.monthlyPayroll)}</td>
                    <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(hc.annualPayroll)}</td>
                    <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(hc.clothingAllowance)}</td>
                    <td dir="ltr" className="px-3 py-2 text-left font-mono">{fmt(hc.annualBonus)}</td>
                    <td dir="ltr" className="px-3 py-2 text-left font-mono font-extrabold text-[#047857]">{fmt(hc.comprehensiveAnnualCost)}</td>
                    <td dir="ltr" className="px-3 py-2 text-left font-mono text-slate-600">{hc.sharePercent.toFixed(1)}%</td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Anomaly Issues List if any */}
      {p4.auditIssues.length > 0 && (
        <div className="bg-white border border-amber-200 rounded-xl p-4 space-y-2">
          <h4 className="text-xs font-extrabold text-[#B45309]">ملاحظات التدقيق الآلي للمرتبات</h4>
          <ul className="space-y-1 text-xs text-slate-700">
            {p4.auditIssues.map((iss) => (
              <li key={iss.id} className="flex flex-wrap items-center gap-2">
                <span className={`font-bold ${iss.severity === 'error' ? 'text-[#DC2626]' : 'text-[#B45309]'}`}>
                  [{iss.branch} — {iss.employeeName}]
                </span>
                <span>{iss.issue}</span>
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
}

function BranchSection({
  group,
  customColumns,
  onUpdateEmployee,
  onDeleteEmployee,
}: {
  group: Pipeline4Output['branchGroups'][number];
  customColumns: CustomPayrollColumn[];
  onUpdateEmployee: (id: string, patch: Partial<PayrollEmployeeRaw>) => void;
  onDeleteEmployee: (id: string) => void;
}) {
  const colSpan = 20 + customColumns.length;
  return (
    <>
      <tr className="bg-[#C89B3C]/25 border-t-2 border-[#C89B3C]">
        <td colSpan={colSpan} className="px-3 py-1.5 font-extrabold text-[#0B1F3A] text-xs">
          الفرع / الولاية: {group.branch} ({group.rows.length} موظف)
        </td>
      </tr>
      {group.rows.map((r, i) => (
        <tr key={r.raw.id} className="hover:bg-slate-50">
          <td className="px-2 py-1.5 text-center text-slate-500 tabular-nums">{i + 1}</td>
          <td className="px-2 py-1.5">
            <input
              type="text"
              value={r.raw.name}
              onChange={(e) => onUpdateEmployee(r.raw.id, { name: e.target.value })}
              className="w-full min-w-[140px] bg-transparent font-semibold text-[#0B1F3A] focus:outline-none focus:border-b focus:border-[#C89B3C]"
            />
          </td>
          <td className="px-2 py-1.5 whitespace-nowrap text-slate-600">{r.raw.grade}</td>
          <td className="px-1.5 py-1.5">
            <input
              type="number"
              dir="ltr"
              value={r.raw.basic}
              onChange={(e) => onUpdateEmployee(r.raw.id, { basic: Number(e.target.value) || 0 })}
              className="w-20 bg-slate-50 border border-slate-200 rounded px-1.5 py-0.5 text-left font-mono"
            />
          </td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono text-[#047857]">{fmt(r.increment)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono font-bold">{fmt(r.basicAfterIncrement)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.hospitality)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.housing)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.professional)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.mileage)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.costOfLiving)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.expenses)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.childrenAllowance)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.familyAllowance)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.extraAllowances)}</td>
          {customColumns.map((cc) => (
            <td key={cc.id} dir="ltr" className="px-2 py-1.5 text-left font-mono bg-slate-50 font-semibold">
              {fmt(r.customValues[cc.id] ?? 0)}
            </td>
          ))}
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono font-extrabold text-[#047857] bg-[#ECFDF5]/60">{fmt(r.monthlyTotal)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.annualTotal)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono">{fmt(r.clothingAllowance)}</td>
          <td dir="ltr" className="px-2 py-1.5 text-left font-mono font-extrabold text-[#0B1F3A] bg-[#F8F0DC]/40">{fmt(r.comprehensiveAnnualCost)}</td>
          <td className="no-print px-2 py-1.5 text-center">
            <button
              type="button"
              onClick={() => onDeleteEmployee(r.raw.id)}
              className="text-slate-400 hover:text-[#DC2626] cursor-pointer"
              title="حذف الموظف"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          </td>
        </tr>
      ))}
      {/* Branch Subtotal */}
      <tr className="bg-[#F8F0DC] font-extrabold text-[#0B1F3A]">
        <td className="px-2 py-2 text-center">—</td>
        <td className="px-2 py-2 whitespace-nowrap">إجمالي {group.branch}</td>
        <td className="px-2 py-2">—</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.basic)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.increment)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.basicAfterIncrement)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.hospitality)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.housing)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.professional)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.mileage)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.costOfLiving)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.expenses)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.childrenAllowance)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.familyAllowance)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.extraAllowances)}</td>
        {customColumns.map((cc) => (
          <td key={cc.id} dir="ltr" className="px-2 py-2 text-left font-mono">
            {fmt(group.totals.customTotals[cc.id] ?? 0)}
          </td>
        ))}
        <td dir="ltr" className="px-2 py-2 text-left font-mono text-[#047857]">{fmt(group.totals.monthlyTotal)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.annualTotal)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.clothingAllowance)}</td>
        <td dir="ltr" className="px-2 py-2 text-left font-mono">{fmt(group.totals.comprehensiveAnnualCost)}</td>
        <td className="no-print"></td>
      </tr>
    </>
  );
}

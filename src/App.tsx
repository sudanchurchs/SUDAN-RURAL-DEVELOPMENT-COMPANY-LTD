import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  CheckCircle2,
  Database,
  GitMerge,
  Landmark,
  LayoutDashboard,
  Menu,
  Receipt,
  Trash2,
  Users,
  X,
} from 'lucide-react';
import {
  COMPANY_INFO,
  EMPTY_BUDGET_SETTINGS,
  EMPTY_PAYROLL_SETTINGS,
  TEMPLATE_SLOT_INFO,
  type ActiveTab,
  type AnalyticalTableReport,
  type AssistantMessage,
  type BalanceSheetLine,
  type BudgetGrowthSettings,
  type CustomPayrollColumn,
  type GasConfig,
  type IncomeStatementLine,
  type IngestionStats,
  type PayrollEmployeeRaw,
  type PayrollSettings,
  type RawSheetPreview,
  type TemplateMeta,
  type TemplateSlotId,
} from './types/finance';
import {
  computePipeline1,
  computePipeline2,
  computePipeline3,
  computePipeline4,
  computePipeline5,
} from './utils/financialEngine';
import {
  ingestBalanceSheetFile,
  ingestBudgetAndAnalyzeFile,
  ingestIncomeStatementFile,
  ingestPayrollFile,
} from './utils/ingestionEngine';
import {
  exportPipeline1Excel,
  exportPipeline2Excel,
  exportPipeline3Excel,
  exportPipeline4Excel,
  exportPipeline5Excel,
} from './utils/excelExport';
import {
  exportAllAnalyticalReportsPdf,
  exportPipeline1Pdf,
  exportPipeline2Pdf,
  exportPipeline3Pdf,
  exportPipeline4Pdf,
} from './utils/pdfExport';
import {
  clearAllStoredData,
  deleteTemplateRecord,
  deleteUploadedFile,
  downloadTemplateFile,
  downloadUploadedFile,
  getTemplateRecord,
  listTemplates,
  listUploadedFiles,
  loadWorkspace,
  purgeLegacySampleStorage,
  saveTemplateRecord,
  saveUploadedFile,
  saveWorkspace,
  type SavedUploadedFileMeta,
  type UploadPipelineId,
  type WorkspaceSnapshot,
} from './utils/storageEngine';
import { parseTemplateFile } from './utils/templateEngine';
import { CompanyLogo } from './components/CompanyLogo';
import { HubOverviewView } from './components/HubOverviewView';
import { Pipeline1View } from './components/Pipeline1View';
import { Pipeline2View } from './components/Pipeline2View';
import { Pipeline3View } from './components/Pipeline3View';
import { Pipeline4View } from './components/Pipeline4View';
import { Pipeline5View } from './components/Pipeline5View';
import { GoogleSheetsView } from './components/GoogleSheetsView';
import { SmartAssistantBar } from './components/SmartAssistantBar';

const NAV_ITEMS: { id: ActiveTab; label: string; badge?: string; icon: typeof LayoutDashboard }[] = [
  { id: 'hub', label: 'لوحة المسارات الخمسة', icon: LayoutDashboard },
  { id: 'pipeline1', label: 'قائمة الدخل ← الراجعة', badge: '1', icon: Receipt },
  { id: 'pipeline2', label: 'الميزانية ← المركز المالي', badge: '2', icon: Landmark },
  { id: 'pipeline3', label: 'الدمج والمطابقة الشاملة', badge: '3', icon: GitMerge },
  { id: 'pipeline4', label: 'المرتبات والعنصر البشري', badge: '4', icon: Users },
  { id: 'pipeline5', label: 'الموازنة والتقارير التحليلية', badge: '5', icon: BarChart3 },
  { id: 'sheets', label: 'ربط Google Sheet', icon: Database },
];

interface ToastState {
  message: string;
  isError: boolean;
}

interface AssistantAction {
  type: string;
  payload?: Record<string, unknown>;
}

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>('hub');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const [periodLabel, setPeriodLabel] = useState<string>('');
  const [targetYear, setTargetYear] = useState<string>('');

  const [incomeLines, setIncomeLines] = useState<IncomeStatementLine[]>([]);
  const [p1OriginalNetProfit, setP1OriginalNetProfit] = useState<number | null>(null);
  const [balanceLines, setBalanceLines] = useState<BalanceSheetLine[]>([]);
  const [employees, setEmployees] = useState<PayrollEmployeeRaw[]>([]);
  const [payrollSettings, setPayrollSettings] = useState<PayrollSettings>(EMPTY_PAYROLL_SETTINGS);
  const [budgetSettings, setBudgetSettings] = useState<BudgetGrowthSettings>(EMPTY_BUDGET_SETTINGS);
  const [openingAccumDepr, setOpeningAccumDepr] = useState<number | null>(null);
  const [gasConfig, setGasConfig] = useState<GasConfig>({ webAppUrl: '' });

  // Raw upload previews & cleaning statistics for Side-by-Side Comparison (persisted in IndexedDB)
  const [p1Raw, setP1Raw] = useState<{ sheets: RawSheetPreview[]; stats: IngestionStats } | null>(null);
  const [p2Raw, setP2Raw] = useState<{ sheets: RawSheetPreview[]; stats: IngestionStats } | null>(null);
  const [p4Raw, setP4Raw] = useState<{ sheets: RawSheetPreview[]; stats: IngestionStats } | null>(null);
  const [p5Stats, setP5Stats] = useState<IngestionStats | undefined>(undefined);
  const [uploadedReports, setUploadedReports] = useState<AnalyticalTableReport[]>([]);
  const [customReports, setCustomReports] = useState<AnalyticalTableReport[]>([]);
  const [uploadedFiles, setUploadedFiles] = useState<SavedUploadedFileMeta[]>([]);
  const [templates, setTemplates] = useState<TemplateMeta[]>([]);

  const [messages, setMessages] = useState<AssistantMessage[]>([]);
  const [assistantLoading, setAssistantLoading] = useState(false);
  const [isTestingGas, setIsTestingGas] = useState(false);
  const [isSyncingGas, setIsSyncingGas] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  const [hydrated, setHydrated] = useState(false);
  const isClearingRef = useRef(false);

  // Lock background page scroll completely while mobile sidebar drawer is open
  // (works on Android Chrome, iOS Safari, and desktop wheel/touchpad)
  useEffect(() => {
    if (!mobileMenuOpen) return;
    if (window.matchMedia('(min-width: 1024px)').matches) return;

    const html = document.documentElement;
    const body = document.body;
    const scrollY = window.scrollY;

    const prevBodyPosition = body.style.position;
    const prevBodyTop = body.style.top;
    const prevBodyLeft = body.style.left;
    const prevBodyRight = body.style.right;
    const prevBodyWidth = body.style.width;
    const prevBodyOverflow = body.style.overflow;
    const prevHtmlOverflow = html.style.overflow;

    html.classList.add('mobile-drawer-open');
    body.classList.add('mobile-drawer-open');
    html.style.overflow = 'hidden';
    body.style.overflow = 'hidden';
    body.style.position = 'fixed';
    body.style.top = `-${scrollY}px`;
    body.style.left = '0';
    body.style.right = '0';
    body.style.width = '100%';

    const handleResize = () => {
      if (window.matchMedia('(min-width: 1024px)').matches) {
        setMobileMenuOpen(false);
      }
    };
    window.addEventListener('resize', handleResize);

    return () => {
      window.removeEventListener('resize', handleResize);
      html.classList.remove('mobile-drawer-open');
      body.classList.remove('mobile-drawer-open');
      html.style.overflow = prevHtmlOverflow;
      body.style.overflow = prevBodyOverflow;
      body.style.position = prevBodyPosition;
      body.style.top = prevBodyTop;
      body.style.left = prevBodyLeft;
      body.style.right = prevBodyRight;
      body.style.width = prevBodyWidth;
      window.scrollTo(0, scrollY);
    };
  }, [mobileMenuOpen]);

  // One-time cleanup of legacy cached demo data + hydrate user's real saved workspace from IndexedDB
  useEffect(() => {
    let active = true;
    (async () => {
      purgeLegacySampleStorage();
      const [snapshot, filesMeta, savedTemplates] = await Promise.all([
        loadWorkspace(),
        listUploadedFiles(),
        listTemplates(),
      ]);
      if (!active) return;
      if (snapshot) {
        setPeriodLabel(snapshot.periodLabel);
        setTargetYear(snapshot.targetYear);
        setIncomeLines(snapshot.incomeLines);
        setP1OriginalNetProfit(snapshot.p1OriginalNetProfit);
        setBalanceLines(snapshot.balanceLines);
        setEmployees(snapshot.employees);
        setPayrollSettings({ ...EMPTY_PAYROLL_SETTINGS, ...snapshot.payrollSettings });
        setBudgetSettings({ ...EMPTY_BUDGET_SETTINGS, ...snapshot.budgetSettings });
        setOpeningAccumDepr(snapshot.openingAccumDepr);
        setGasConfig(snapshot.gasConfig);
        setP1Raw(snapshot.p1Raw);
        setP2Raw(snapshot.p2Raw);
        setP4Raw(snapshot.p4Raw);
        setP5Stats(snapshot.p5Stats ?? undefined);
        setUploadedReports(snapshot.uploadedReports);
        setCustomReports(snapshot.customReports);
        setMessages(snapshot.messages);
      }
      setUploadedFiles(filesMeta);
      setTemplates(savedTemplates);
      setHydrated(true);
    })();
    return () => {
      active = false;
    };
  }, []);

  const buildSnapshot = (overrides?: Partial<WorkspaceSnapshot>): WorkspaceSnapshot => ({
    periodLabel,
    targetYear,
    incomeLines,
    p1OriginalNetProfit,
    balanceLines,
    employees,
    payrollSettings,
    budgetSettings,
    openingAccumDepr,
    gasConfig,
    p1Raw,
    p2Raw,
    p4Raw,
    p5Stats: p5Stats ?? null,
    uploadedReports,
    customReports,
    messages,
    updatedAt: new Date().toISOString(),
    ...overrides,
  });

  // Persist every change automatically to IndexedDB (only AFTER hydration completes)
  useEffect(() => {
    if (!hydrated || isClearingRef.current) return;
    const timer = window.setTimeout(() => {
      void saveWorkspace(buildSnapshot());
    }, 120);
    return () => window.clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    hydrated,
    periodLabel,
    targetYear,
    incomeLines,
    p1OriginalNetProfit,
    balanceLines,
    employees,
    payrollSettings,
    budgetSettings,
    openingAccumDepr,
    gasConfig,
    p1Raw,
    p2Raw,
    p4Raw,
    p5Stats,
    uploadedReports,
    customReports,
    messages,
  ]);

  // Live reactive computation across ALL 5 pipelines!
  const p1 = useMemo(
    () => computePipeline1(incomeLines, p1OriginalNetProfit ?? undefined),
    [incomeLines, p1OriginalNetProfit]
  );
  const p2 = useMemo(() => computePipeline2(balanceLines), [balanceLines]);
  const p4 = useMemo(
    () => computePipeline4(employees, payrollSettings),
    [employees, payrollSettings]
  );
  const p3 = useMemo(
    () => computePipeline3(p1, p2, p4.grandTotals.monthlyTotal, openingAccumDepr),
    [p1, p2, p4.grandTotals.monthlyTotal, openingAccumDepr]
  );
  const p5 = useMemo(
    () => computePipeline5(p1, p2, p4, budgetSettings, payrollSettings, targetYear),
    [p1, p2, p4, budgetSettings, payrollSettings, targetYear]
  );

  const notify = (message: string, isError = false) => {
    setToast({ message, isError });
    window.setTimeout(() => {
      setToast((curr) => (curr?.message === message ? null : curr));
    }, 4500);
  };

  const archiveUploadedFile = async (
    file: File,
    rawBuffer: ArrayBuffer,
    pipeline: UploadPipelineId,
    stats: IngestionStats,
    summary: string
  ): Promise<boolean> => {
    const record = {
      id: `file-${Date.now()}-${Math.floor(Math.random() * 10000)}`,
      pipeline,
      fileName: file.name,
      fileSize: file.size || rawBuffer.byteLength,
      mimeType: file.type || 'application/octet-stream',
      uploadedAt: new Date().toLocaleString('ar-SD'),
      summary,
      stats,
      data: rawBuffer,
    };
    const saved = await saveUploadedFile(record);
    if (saved) {
      const filesMeta = await listUploadedFiles();
      setUploadedFiles(filesMeta);
    }
    return saved;
  };

  // Upload handlers for real Excel / CSV files — immediately saves raw file + extracted outputs to IndexedDB
  const handleUploadP1 = async (file: File) => {
    try {
      const rawBuffer = await file.arrayBuffer();
      const res = await ingestIncomeStatementFile(file);
      const nextRaw = { sheets: res.rawSheets, stats: res.stats };
      setIncomeLines(res.lines);
      setP1OriginalNetProfit(null);
      setP1Raw(nextRaw);
      const [fileSaved, wsSaved] = await Promise.all([
        archiveUploadedFile(file, rawBuffer, 'pipeline1', res.stats, `${res.lines.length} بند قائمة دخل`),
        saveWorkspace(buildSnapshot({ incomeLines: res.lines, p1OriginalNetProfit: null, p1Raw: nextRaw })),
      ]);
      if (fileSaved && wsSaved) {
        notify(`تم استيراد وحفظ «${file.name}» (${res.lines.length} بند) وتحويله إلى راجعة شهرية.`);
      } else {
        notify(`تم استيراد قائمة الدخل (${res.lines.length} بند).`);
      }
    } catch (err: unknown) {
      notify(err instanceof Error ? err.message : 'تعذر قراءة ملف قائمة الدخل.', true);
    }
  };

  const handleUploadP2 = async (file: File) => {
    try {
      const rawBuffer = await file.arrayBuffer();
      const res = await ingestBalanceSheetFile(file);
      const nextRaw = { sheets: res.rawSheets, stats: res.stats };
      setBalanceLines(res.lines);
      setP2Raw(nextRaw);
      const [fileSaved, wsSaved] = await Promise.all([
        archiveUploadedFile(file, rawBuffer, 'pipeline2', res.stats, `${res.lines.length} بند مركز مالي`),
        saveWorkspace(buildSnapshot({ balanceLines: res.lines, p2Raw: nextRaw })),
      ]);
      if (fileSaved && wsSaved) {
        notify(`تم استيراد وحفظ «${file.name}» (${res.lines.length} بند) وفحص التوازن.`);
      } else {
        notify(`تم استيراد الميزانية العمومية (${res.lines.length} بند).`);
      }
    } catch (err: unknown) {
      notify(err instanceof Error ? err.message : 'تعذر قراءة ملف الميزانية العمومية.', true);
    }
  };

  const handleUploadP4 = async (file: File) => {
    try {
      const rawBuffer = await file.arrayBuffer();
      const res = await ingestPayrollFile(file);
      const nextRaw = { sheets: res.rawSheets, stats: res.stats };
      // Merge any newly discovered extra numeric columns without duplicating existing labels
      const existingLabels = new Set(
        payrollSettings.customColumns.map((c) => c.label.trim().toLowerCase())
      );
      const newDiscovered = res.discoveredColumns.filter(
        (dc) => !existingLabels.has(dc.label.trim().toLowerCase())
      );
      const mergedSettings: PayrollSettings =
        newDiscovered.length > 0
          ? {
              ...payrollSettings,
              customColumns: [...payrollSettings.customColumns, ...newDiscovered],
            }
          : payrollSettings;
      setEmployees(res.employees);
      setPayrollSettings(mergedSettings);
      setP4Raw(nextRaw);
      const [fileSaved, wsSaved] = await Promise.all([
        archiveUploadedFile(
          file,
          rawBuffer,
          'pipeline4',
          res.stats,
          `${res.employees.length} موظف${newDiscovered.length > 0 ? ` · +${newDiscovered.length} عمود إضافي` : ''}`
        ),
        saveWorkspace(
          buildSnapshot({
            employees: res.employees,
            payrollSettings: mergedSettings,
            p4Raw: nextRaw,
          })
        ),
      ]);
      const extraMsg =
        newDiscovered.length > 0
          ? ` وتمت إضافة ${newDiscovered.length} عموداً إضافياً تلقائياً.`
          : '';
      if (fileSaved && wsSaved) {
        notify(`تم استيراد وحفظ «${file.name}» (${res.employees.length} موظف)${extraMsg}`);
      } else {
        notify(`تم استيراد جداول المرتبات (${res.employees.length} موظف)${extraMsg}`);
      }
    } catch (err: unknown) {
      notify(err instanceof Error ? err.message : 'تعذر قراءة ملف المرتبات.', true);
    }
  };

  const handleUploadP5 = async (file: File) => {
    try {
      const rawBuffer = await file.arrayBuffer();
      const res = await ingestBudgetAndAnalyzeFile(file);
      // Append newly analyzed tables so previously uploaded analytical files stay saved too!
      const mergedReports = [...res.reports, ...uploadedReports];
      setUploadedReports(mergedReports);
      setP5Stats(res.stats);
      const [fileSaved, wsSaved] = await Promise.all([
        archiveUploadedFile(file, rawBuffer, 'pipeline5', res.stats, `${res.reports.length} تقرير تحليلي`),
        saveWorkspace(buildSnapshot({ uploadedReports: mergedReports, p5Stats: res.stats })),
      ]);
      if (fileSaved && wsSaved) {
        notify(`تم تحليل وحفظ «${file.name}» وتوليد ${res.reports.length} تقريراً تحليلياً جاهزاً للتصدير.`);
      } else {
        notify(`تم تحليل «${file.name}» وتوليد ${res.reports.length} تقريراً تحليلياً.`);
      }
    } catch (err: unknown) {
      notify(err instanceof Error ? err.message : 'تعذر قراءة وتحليل الملف المرفوع.', true);
    }
  };

  const handleDownloadSavedFile = async (id: string) => {
    try {
      const ok = await downloadUploadedFile(id);
      if (ok) {
        notify('تم تنزيل الملف الأصلي المحفوظ.');
      } else {
        notify('تعذر العثور على الملف في التخزين المحلي.', true);
      }
    } catch {
      notify('تعذر تنزيل الملف.', true);
    }
  };

  const handleDeleteSavedFile = async (id: string) => {
    try {
      const ok = await deleteUploadedFile(id);
      if (ok) {
        const filesMeta = await listUploadedFiles();
        setUploadedFiles(filesMeta);
        notify('تم حذف الملف من الأرشيف المحلي.');
      } else {
        notify('تعذر حذف الملف.', true);
      }
    } catch {
      notify('تعذر حذف الملف.', true);
    }
  };

  const handleClearAllData = async () => {
    if (!confirmClearAll) {
      setConfirmClearAll(true);
      window.setTimeout(() => setConfirmClearAll(false), 5000);
      return;
    }
    isClearingRef.current = true;
    setConfirmClearAll(false);
    await clearAllStoredData();
    setPeriodLabel('');
    setTargetYear('');
    setIncomeLines([]);
    setP1OriginalNetProfit(null);
    setBalanceLines([]);
    setEmployees([]);
    setPayrollSettings(EMPTY_PAYROLL_SETTINGS);
    setBudgetSettings(EMPTY_BUDGET_SETTINGS);
    setOpeningAccumDepr(null);
    setP1Raw(null);
    setP2Raw(null);
    setP4Raw(null);
    setP5Stats(undefined);
    setUploadedReports([]);
    setCustomReports([]);
    setUploadedFiles([]);
    setTemplates([]);
    setMessages([]);
    window.setTimeout(() => {
      isClearingRef.current = false;
    }, 200);
    notify('تم مسح جميع الملفات والبيانات والنماذج المحفوظة بالكامل — النظام الآن فارغ تماماً.');
  };

  // Reference template library handlers (stored permanently in IndexedDB)
  const handleUploadTemplate = async (slot: TemplateSlotId, file: File) => {
    try {
      const record = await parseTemplateFile(file, slot);
      const ok = await saveTemplateRecord(record);
      if (!ok) {
        notify('تعذر حفظ النموذج في التخزين المحلي للمتصفح.', true);
        return;
      }
      const refreshed = await listTemplates();
      setTemplates(refreshed);
      const extraNote =
        record.extraItems.length > 0
          ? ` وتم اكتشاف ${record.extraItems.length} بند/عمود إضافي سيُحفظ تلقائياً.`
          : '';
      if (gasConfig.webAppUrl) {
        try {
          await callGasProxy(gasConfig.webAppUrl, 'POST', 'saveTemplate', {
            template: {
              slot: record.slot,
              fileName: record.fileName,
              sheetNames: record.sheetNames,
              rowCount: record.rowCount,
              colCount: record.colCount,
              extraItems: record.extraItems,
              uploadedAt: record.uploadedAt,
            },
          });
        } catch {
          // Non-blocking: template is already saved in site files & IndexedDB
        }
      }
      notify(`تم حفظ «${TEMPLATE_SLOT_INFO[slot].title}» في ملفات النظام من «${file.name}»${extraNote}`);
    } catch (err: unknown) {
      notify(err instanceof Error ? err.message : 'تعذر قراءة ملف النموذج.', true);
    }
  };

  const handleDownloadTemplate = async (slot: TemplateSlotId) => {
    try {
      const ok = await downloadTemplateFile(slot);
      if (ok) notify('تم تنزيل ملف النموذج المحفوظ.');
      else notify('تعذر العثور على النموذج.', true);
    } catch {
      notify('تعذر تنزيل النموذج.', true);
    }
  };

  const handleDeleteTemplate = async (slot: TemplateSlotId) => {
    try {
      const ok = await deleteTemplateRecord(slot);
      if (ok) {
        setTemplates(await listTemplates());
        notify(`تم حذف «${TEMPLATE_SLOT_INFO[slot].title}».`);
      }
    } catch {
      notify('تعذر حذف النموذج.', true);
    }
  };

  const getTemplateBuffer = async (slot: TemplateSlotId): Promise<ArrayBuffer | null> => {
    const rec = await getTemplateRecord(slot);
    return rec ? rec.data : null;
  };

  const handleSyncProfitToBalance = () => {
    setBalanceLines((prev) => {
      const hasProfit = prev.some((l) => l.category === 'period_profit');
      if (hasProfit) {
        return prev.map((l) =>
          l.category === 'period_profit' ? { ...l, amount: p1.netProfit } : l
        );
      }
      return [
        ...prev,
        {
          id: `bs-profit-${Date.now()}`,
          label: 'صافي ربح الفترة الحالية',
          category: 'period_profit',
          amount: p1.netProfit,
        },
      ];
    });
    notify('تم ترحيل صافي ربح قائمة الدخل إلى بند أرباح الفترة في الميزانية العمومية.');
  };

  const handleSyncPayrollToIncome = () => {
    setIncomeLines((prev) => {
      const hasPay = prev.some((l) => l.category === 'payroll_expense');
      if (hasPay) {
        let updatedFirst = false;
        return prev.map((l) => {
          if (l.category === 'payroll_expense' && !updatedFirst) {
            updatedFirst = true;
            return { ...l, currentAmount: p4.grandTotals.monthlyTotal };
          }
          return l;
        });
      }
      return [
        ...prev,
        {
          id: `inc-pay-${Date.now()}`,
          label: 'المرتبات والأجور والبدلات الشهرية',
          category: 'payroll_expense',
          currentAmount: p4.grandTotals.monthlyTotal,
          previousAmount: 0,
        },
      ];
    });
    notify('تمت مزامنة بند المرتبات في قائمة الدخل مع جملة المرتب الشهري في المسار (4).');
  };

  // Google Sheets / Apps Script proxy calls (with direct HTTPS fallback for static hosting such as GitHub Pages)
  const callGasProxy = async (
    webAppUrl: string,
    method: 'GET' | 'POST',
    action: string,
    payload?: Record<string, unknown>
  ) => {
    const allowedGet = new Set(['ping', 'list']);
    const allowedPost = new Set(['ping', 'saveDocument']);
    if ((method === 'GET' && !allowedGet.has(action)) || (method === 'POST' && !allowedPost.has(action))) {
      throw new Error('الإجراء المطلوب غير مدعوم.');
    }

    let safeUrl: URL;
    try {
      safeUrl = new URL(webAppUrl.trim());
    } catch {
      throw new Error('رابط Google Apps Script غير صالح.');
    }
    if (
      safeUrl.protocol !== 'https:' ||
      safeUrl.username ||
      safeUrl.password ||
      safeUrl.port ||
      safeUrl.hostname.toLowerCase() !== 'script.google.com'
    ) {
      throw new Error('يجب أن يبدأ الرابط بـ https://script.google.com/ فقط.');
    }

    let shouldUseDirect = false;
    try {
      const res = await fetch('/api/gas-proxy', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ webAppUrl: safeUrl.toString(), method, action, payload }),
      });
      const contentType = res.headers.get('content-type') || '';
      if (res.status === 404 || res.status === 405 || !contentType.includes('application/json')) {
        shouldUseDirect = true;
      } else {
        const data = await res.json();
        if (!res.ok || data.ok === false) {
          throw new Error(data.error || 'تعذر الاتصال بـ Google Sheet.');
        }
        return data;
      }
    } catch (err: unknown) {
      if (err instanceof TypeError) {
        shouldUseDirect = true;
      } else {
        throw err;
      }
    }

    if (!shouldUseDirect) {
      throw new Error('تعذر الاتصال بـ Google Sheet.');
    }

    // Direct request works from static hosts (e.g., GitHub Pages) when Apps Script is deployed as "Anyone"
    let directRes: Response;
    if (method === 'GET') {
      safeUrl.searchParams.set('action', action);
      directRes = await fetch(safeUrl.toString(), { method: 'GET', redirect: 'follow' });
    } else {
      const postBody =
        payload && typeof payload === 'object' ? { ...payload, action } : { action };
      directRes = await fetch(safeUrl.toString(), {
        method: 'POST',
        // text/plain avoids CORS preflight on Google Apps Script Web Apps
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(postBody),
        redirect: 'follow',
      });
    }

    const rawText = await directRes.text();
    if (!directRes.ok) {
      throw new Error(`تعذر الاتصال بـ Google Apps Script (رمز الاستجابة ${directRes.status}).`);
    }
    let directData: Record<string, unknown>;
    try {
      directData = JSON.parse(rawText) as Record<string, unknown>;
    } catch {
      throw new Error('الاستجابة ليست بصيغة JSON. تأكد من نشر السكريبت بصلاحية Who has access: Anyone.');
    }
    if (directData.ok === false) {
      throw new Error(typeof directData.error === 'string' ? directData.error : 'تعذر الاتصال بـ Google Sheet.');
    }
    return directData;
  };

  const handleTestGas = async (url: string) => {
    setIsTestingGas(true);
    try {
      const data = await callGasProxy(url, 'GET', 'ping');
      setGasConfig((prev) => ({
        ...prev,
        webAppUrl: url,
        connectedSheetName: typeof data.sheetName === 'string' ? data.sheetName : prev.connectedSheetName,
        connectedSheetUrl: typeof data.sheetUrl === 'string' ? data.sheetUrl : prev.connectedSheetUrl,
      }));
      notify(`تم الاتصال بنجاح بملف: ${data.sheetName || 'Google Sheet'}`);
    } catch (err: unknown) {
      notify(err instanceof Error ? err.message : 'فشل اختبار الاتصال.', true);
    } finally {
      setIsTestingGas(false);
    }
  };

  const handleSyncSummaryToSheet = async () => {
    if (!gasConfig.webAppUrl) return;
    setIsSyncingGas(true);
    try {
      const extraItems = Array.from(
        new Set([
          ...payrollSettings.customColumns.map((c) => c.label),
          ...templates.flatMap((t) => t.extraItems),
        ])
      );
      const workspacePayload = {
        periodLabel,
        targetYear,
        summaryRows: [
          { label: 'إجمالي الإيرادات الشهرية', value: p1.totalRevenues, note: periodLabel || 'فارغ' },
          { label: 'صافي الربح الشهري', value: p1.netProfit, note: p1.isReconciled ? 'مطابق' : 'غير مطابق' },
          { label: 'إجمالي الأصول', value: p2.totalAssets, note: p2.isBalanced ? 'متوازن' : 'غير متوازن' },
          { label: 'إجمالي المرتبات الشهرية', value: p4.grandTotals.monthlyTotal, note: `نسبة ${payrollSettings.ratePercent}%` },
          { label: 'التكلفة السنوية للعنصر البشري', value: p4.grandTotals.comprehensiveAnnualCost, note: targetYear || '' },
          { label: 'صافي الربح التقديري للموازنة', value: p5.netProfit2027, note: targetYear || '' },
          { label: 'النماذج المرجعية المحفوظة', value: templates.length, note: `${extraItems.length} بند/عمود إضافي` },
        ],
        reconciliationChecks: p3.checks.map((c) => ({
          title: c.name,
          lhs: c.sourceValue,
          rhs: c.targetValue,
          diff: c.diff,
          passed: c.isMatched,
        })),
        humanCapital: p4.humanCapitalTable.map((h) => ({
          branch: h.branch,
          count: h.employeeCount,
          monthlyTotal: h.monthlyPayroll,
          annualTotal: h.annualPayroll,
          comprehensiveAnnualCost: h.comprehensiveAnnualCost,
        })),
        templates: templates.map((t) => ({
          slot: t.slot,
          fileName: t.fileName,
          sheetNames: t.sheetNames,
          rowCount: t.rowCount,
          colCount: t.colCount,
          extraItems: t.extraItems,
          uploadedAt: t.uploadedAt,
        })),
        extraItems,
      };
      const data = await callGasProxy(gasConfig.webAppUrl, 'POST', 'syncWorkspace', {
        workspace: workspacePayload,
      });
      setGasConfig((prev) => ({
        ...prev,
        lastSyncedAt: new Date().toLocaleString('ar-SD'),
        connectedSheetUrl: typeof data.sheetUrl === 'string' ? data.sheetUrl : prev.connectedSheetUrl,
      }));
      notify('تم ترحيل ملخص المسارات الخمسة والنماذج المرجعية والبنود الإضافية إلى Google Sheet بنجاح.');
    } catch (err: unknown) {
      notify(err instanceof Error ? err.message : 'فشل الترحيل إلى Google Sheet. تأكد من تحديث كود Code.gs إلى الإصدار v2.0.', true);
    } finally {
      setIsSyncingGas(false);
    }
  };

  // Unlimited Voice & Text Smart Assistant Execution Engine
  const handleAssistantCommand = async (promptText: string) => {
    const userMsg: AssistantMessage = {
      id: `u-${Date.now()}`,
      role: 'user',
      text: promptText,
      timestamp: new Date().toLocaleTimeString('ar-SD', { hour: '2-digit', minute: '2-digit' }),
    };
    setMessages((prev) => [...prev, userMsg]);
    setAssistantLoading(true);

    try {
      const context = {
        activeTab,
        periodLabel,
        targetYear,
        pipeline1: {
          totalRevenues: p1.totalRevenues,
          grossProfit: p1.grossProfit,
          totalOpexAndAdmin: p1.totalOpexAndAdmin,
          netProfit: p1.netProfit,
          isReconciled: p1.isReconciled,
        },
        pipeline2: {
          totalAssets: p2.totalAssets,
          totalLiabilities: p2.totalLiabilities,
          totalEquity: p2.totalEquity,
          balanceDiff: p2.balanceDiff,
          isBalanced: p2.isBalanced,
          currentRatio: p2.currentRatio,
          debtRatioPercent: p2.debtRatioPercent,
        },
        pipeline3: {
          allMatched: p3.allMatched,
          checks: p3.checks.map((c) => ({ name: c.name, diff: c.diff, matched: c.isMatched })),
        },
        pipeline4: {
          ratePercent: payrollSettings.ratePercent,
          applyScope: payrollSettings.applyScope,
          clothingMonths: payrollSettings.clothingMonths,
          employeeCount: p4.grandTotals.employeeCount,
          monthlyTotal: p4.grandTotals.monthlyTotal,
          comprehensiveAnnualCost: p4.grandTotals.comprehensiveAnnualCost,
          branches: p4.humanCapitalTable.map((hc) => ({
            branch: hc.branch,
            employeeCount: hc.employeeCount,
            monthlyPayroll: hc.monthlyPayroll,
            annualPayroll: hc.annualPayroll,
            clothingAllowance: hc.clothingAllowance,
            comprehensiveAnnualCost: hc.comprehensiveAnnualCost,
          })),
        },
        pipeline5: {
          revenueGrowthPercent: budgetSettings.revenueGrowthPercent,
          totalRevenue2027: p5.totalRevenue2027,
          totalExpense2027: p5.totalExpense2027,
          netProfit2027: p5.netProfit2027,
        },
      };

      const res = await fetch('/api/assistant', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ prompt: promptText, context }),
      });
      const contentType = res.headers.get('content-type') || '';
      if (res.status === 404 || res.status === 405 || !contentType.includes('application/json')) {
        throw new Error(
          'المساعد الذكي يحتاج إلى خادم خلفي (Node.js) ومفتاح GEMINI_API_KEY، لذلك لا يعمل على الاستضافة الثابتة في GitHub Pages. جميع المسارات المالية الخمسة، رفع الملفات، تصدير Excel، الطباعة PDF، وربط Google Sheet تعمل بالكامل في المتصفح.'
        );
      }
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'تعذر تنفيذ الأمر.');

      const executed: string[] = [];
      const actions: AssistantAction[] = Array.isArray(data.actions) ? data.actions : [];

      for (const act of actions) {
        const p = act.payload ?? {};
        switch (act.type) {
          case 'navigate': {
            const validTabs: ActiveTab[] = ['hub', 'pipeline1', 'pipeline2', 'pipeline3', 'pipeline4', 'pipeline5', 'sheets'];
            if (typeof p.tab === 'string' && validTabs.includes(p.tab as ActiveTab)) {
              setActiveTab(p.tab as ActiveTab);
              executed.push(`الانتقال إلى ${NAV_ITEMS.find((n) => n.id === p.tab)?.label ?? p.tab}`);
            }
            break;
          }
          case 'set_rate_percent': {
            if (typeof p.percent === 'number' && Number.isFinite(p.percent)) {
              setPayrollSettings((prev) => ({ ...prev, ratePercent: p.percent as number }));
              executed.push(`تحديث نسبة الزيادة (Rate_Cell) إلى ${p.percent}%`);
            }
            break;
          }
          case 'set_apply_scope': {
            if (p.scope === 'basic_and_linked' || p.scope === 'total_gross') {
              setPayrollSettings((prev) => ({ ...prev, applyScope: p.scope as PayrollSettings['applyScope'] }));
              executed.push(`تغيير نطاق تطبيق النسبة إلى ${p.scope === 'total_gross' ? 'إجمالي المرتب' : 'الأساسي والبدلات النسبية'}`);
            }
            break;
          }
          case 'set_clothing_months': {
            if (typeof p.months === 'number' && p.months >= 0) {
              setPayrollSettings((prev) => ({ ...prev, clothingMonths: p.months as number }));
              executed.push(`ضبط بدل اللبس على ${p.months} شهور`);
            }
            break;
          }
          case 'add_custom_column': {
            if (typeof p.label === 'string' && p.label.trim() && (typeof p.formula === 'string' || typeof p.formula === 'number')) {
              const col: CustomPayrollColumn = {
                id: `col-ai-${Date.now()}-${Math.floor(Math.random() * 100)}`,
                label: p.label.trim(),
                formula: String(p.formula).trim(),
                branchFilter: typeof p.branchFilter === 'string' && p.branchFilter.trim() ? p.branchFilter.trim() : undefined,
                includeInMonthly: p.includeInMonthly !== false,
              };
              setPayrollSettings((prev) => ({ ...prev, customColumns: [...prev.customColumns, col] }));
              executed.push(`إضافة عمود «${col.label}» (${col.formula})${col.branchFilter ? ` لفرع ${col.branchFilter}` : ''}`);
            }
            break;
          }
          case 'remove_custom_column': {
            if (typeof p.label === 'string') {
              const target = p.label.trim();
              setPayrollSettings((prev) => ({
                ...prev,
                customColumns: prev.customColumns.filter((c) => !c.label.includes(target)),
              }));
              executed.push(`إزالة عمود «${target}»`);
            }
            break;
          }
          case 'add_employee': {
            if (typeof p.name === 'string' && typeof p.basic === 'number') {
              setEmployees((prev) => [
                ...prev,
                {
                  id: `emp-ai-${Date.now()}`,
                  branch: typeof p.branch === 'string' && p.branch.trim() ? p.branch : 'عام',
                  name: p.name as string,
                  grade: typeof p.grade === 'string' ? p.grade : '',
                  basic: p.basic as number,
                  hospitality: typeof p.hospitality === 'number' ? p.hospitality : 0,
                  housing: typeof p.housing === 'number' ? p.housing : 0,
                  professional: typeof p.professional === 'number' ? p.professional : 0,
                  mileage: 0,
                  costOfLiving: 0,
                  expenses: 0,
                  childrenAllowance: 0,
                  familyAllowance: 0,
                  extraAllowances: 0,
                  annualBonus: 0,
                },
              ]);
              executed.push(`إضافة الموظف «${p.name}»`);
            }
            break;
          }
          case 'delete_employee': {
            if (typeof p.name === 'string' && p.name.trim()) {
              const q = p.name.trim();
              setEmployees((prev) => prev.filter((e) => !e.name.includes(q)));
              executed.push(`حذف الموظف المطابق لـ «${q}»`);
            }
            break;
          }
          case 'update_budget_growth': {
            const patch: Partial<BudgetGrowthSettings> = {};
            if (typeof p.revenueGrowthPercent === 'number') patch.revenueGrowthPercent = p.revenueGrowthPercent;
            if (typeof p.directCostGrowthPercent === 'number') patch.directCostGrowthPercent = p.directCostGrowthPercent;
            if (typeof p.adminExpenseGrowthPercent === 'number') patch.adminExpenseGrowthPercent = p.adminExpenseGrowthPercent;
            if (typeof p.taxZakatRatePercent === 'number') patch.taxZakatRatePercent = p.taxZakatRatePercent;
            if (typeof p.capexBudget2027 === 'number') patch.capexBudget2027 = p.capexBudget2027;
            if (typeof p.linkPayrollToPipeline4 === 'boolean') patch.linkPayrollToPipeline4 = p.linkPayrollToPipeline4;
            setBudgetSettings((prev) => ({ ...prev, ...patch }));
            executed.push('تحديث افتراضات النمو في الموازنة التقديرية');
            break;
          }
          case 'update_income_line': {
            if (typeof p.labelMatch === 'string') {
              const q = p.labelMatch.trim();
              setIncomeLines((prev) =>
                prev.map((l) =>
                  l.label.includes(q)
                    ? {
                        ...l,
                        currentAmount: typeof p.currentAmount === 'number' ? p.currentAmount : l.currentAmount,
                        previousAmount: typeof p.previousAmount === 'number' ? p.previousAmount : l.previousAmount,
                      }
                    : l
                )
              );
              executed.push(`تحديث بند قائمة الدخل «${q}»`);
            }
            break;
          }
          case 'update_balance_line': {
            if (typeof p.labelMatch === 'string' && typeof p.amount === 'number') {
              const q = p.labelMatch.trim();
              setBalanceLines((prev) =>
                prev.map((l) => (l.label.includes(q) ? { ...l, amount: p.amount as number } : l))
              );
              executed.push(`تحديث بند الميزانية «${q}»`);
            }
            break;
          }
          case 'export_excel': {
            const pipe = Number(p.pipeline);
            if (pipe === 1) {
              if (p1.lines.length === 0) { notify('لا توجد بيانات قائمة دخل للتصدير بعد.', true); break; }
              await exportPipeline1Excel(p1, periodLabel);
              executed.push('تصدير راجعة قائمة الدخل (Excel)');
            } else if (pipe === 2) {
              if (p2.lines.length === 0) { notify('لا توجد بيانات ميزانية للتصدير بعد.', true); break; }
              await exportPipeline2Excel(p2, periodLabel);
              executed.push('تصدير راجعة المركز المالي (Excel)');
            } else if (pipe === 3) {
              if (p1.lines.length === 0 && p2.lines.length === 0) { notify('لا توجد قوائم مالية للتصدير بعد.', true); break; }
              await exportPipeline3Excel(p1, p2, p3, periodLabel);
              executed.push('تصدير الرواجع الشاملة (Excel)');
            } else if (pipe === 4) {
              if (p4.grandTotals.employeeCount === 0) { notify('لا توجد بيانات مرتبات للتصدير بعد.', true); break; }
              await exportPipeline4Excel(p4, payrollSettings, targetYear);
              executed.push(`تصدير مرتبات ${targetYear} (Excel)`);
            } else if (pipe === 5) {
              const hasB = p1.lines.length > 0 || p4.grandTotals.employeeCount > 0 || budgetSettings.capexBudget2027 > 0;
              if (!hasB) { notify('لا توجد بيانات موازنة للتصدير بعد.', true); break; }
              await exportPipeline5Excel(p1, p2, p4, p5, payrollSettings, budgetSettings, targetYear);
              executed.push(`تصدير موازنة ${targetYear} (Excel)`);
            }
            break;
          }
          case 'print_pdf': {
            const pipe = Number(p.pipeline) || (activeTab.startsWith('pipeline') ? Number(activeTab.replace('pipeline', '')) : 0);
            if (pipe === 1 && p1.lines.length > 0) {
              await exportPipeline1Pdf(p1, periodLabel);
              executed.push('تصدير راجعة قائمة الدخل (PDF)');
            } else if (pipe === 2 && p2.lines.length > 0) {
              await exportPipeline2Pdf(p2, periodLabel);
              executed.push('تصدير راجعة المركز المالي (PDF)');
            } else if (pipe === 3 && (p1.lines.length > 0 || p2.lines.length > 0)) {
              await exportPipeline3Pdf(p1, p2, p3, periodLabel);
              executed.push('تصدير الرواجع الشاملة (PDF)');
            } else if (pipe === 4 && p4.grandTotals.employeeCount > 0) {
              await exportPipeline4Pdf(p4, payrollSettings, targetYear);
              executed.push(`تصدير مرتبات ${targetYear} (PDF)`);
            } else if (pipe === 5) {
              const hasB = p1.lines.length > 0 || p4.grandTotals.employeeCount > 0 || budgetSettings.capexBudget2027 > 0;
              const reps = [...uploadedReports, ...customReports, ...p5.reports];
              if (hasB || reps.length > 0) {
                await exportAllAnalyticalReportsPdf(reps, p5, budgetSettings, targetYear, hasB);
                executed.push('تصدير الموازنة والتقارير التحليلية (PDF)');
              } else {
                notify('لا توجد بيانات لتصديرها إلى PDF بعد.', true);
              }
            } else if (p1.lines.length > 0 && p2.lines.length > 0) {
              await exportPipeline3Pdf(p1, p2, p3, periodLabel);
              executed.push('تصدير الرواجع الشاملة (PDF)');
            } else if (p1.lines.length > 0) {
              await exportPipeline1Pdf(p1, periodLabel);
              executed.push('تصدير راجعة قائمة الدخل (PDF)');
            } else if (p2.lines.length > 0) {
              await exportPipeline2Pdf(p2, periodLabel);
              executed.push('تصدير راجعة المركز المالي (PDF)');
            } else if (p4.grandTotals.employeeCount > 0) {
              await exportPipeline4Pdf(p4, payrollSettings, targetYear);
              executed.push(`تصدير مرتبات ${targetYear} (PDF)`);
            } else {
              notify('لا توجد بيانات مرفوعة لتصديرها إلى PDF بعد.', true);
            }
            break;
          }
          case 'create_custom_report': {
            if (typeof p.title === 'string' && typeof p.narrative === 'string') {
              const newRep: AnalyticalTableReport = {
                id: `rep-ai-${Date.now()}`,
                tableTitle: p.title,
                scope: 'custom',
                narrative: p.narrative,
                kpis: Array.isArray(p.kpis)
                  ? (p.kpis as { label: string; value: string }[]).slice(0, 4)
                  : [],
                topDrivers: [],
                auditNotesAndRecommendations: Array.isArray(p.recommendations)
                  ? (p.recommendations as string[])
                  : [],
              };
              setCustomReports((prev) => [newRep, ...prev]);
              setActiveTab('pipeline5');
              executed.push(`إنشاء تقرير تحليلي: «${p.title}»`);
            }
            break;
          }
          case 'compare_branches': {
            executed.push('مقارنة الفرعين المحددين');
            break;
          }
        }
      }

      setMessages((prev) => [
        ...prev,
        {
          id: `a-${Date.now()}`,
          role: 'assistant',
          text: typeof data.replyAr === 'string' ? data.replyAr : 'تم تنفيذ الطلب بنجاح.',
          timestamp: new Date().toLocaleTimeString('ar-SD', { hour: '2-digit', minute: '2-digit' }),
          actionsExecuted: executed.length > 0 ? executed : undefined,
        },
      ]);
    } catch (err: unknown) {
      setMessages((prev) => [
        ...prev,
        {
          id: `e-${Date.now()}`,
          role: 'assistant',
          text: err instanceof Error ? err.message : 'حدث خطأ أثناء تنفيذ الأمر.',
          timestamp: new Date().toLocaleTimeString('ar-SD', { hour: '2-digit', minute: '2-digit' }),
          error: true,
        },
      ]);
    } finally {
      setAssistantLoading(false);
    }
  };

  const currentNav = NAV_ITEMS.find((n) => n.id === activeTab) ?? NAV_ITEMS[0];

  return (
    <div className="min-h-screen flex bg-[#F4F6F9] text-[#0B1F3A]">
      {mobileMenuOpen && (
        <div
          className="no-print fixed inset-0 z-40 bg-black/45 lg:hidden touch-none overscroll-none"
          onClick={() => setMobileMenuOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Navy Corporate Sidebar */}
      <aside
        className={`no-print fixed lg:sticky top-0 right-0 z-50 h-dvh max-h-dvh w-64 shrink-0 bg-[#0B1F3A] text-white flex flex-col overflow-hidden overscroll-contain transition-transform duration-200 ${
          mobileMenuOpen
            ? 'translate-x-0 pointer-events-auto'
            : 'translate-x-full pointer-events-none lg:translate-x-0 lg:pointer-events-auto'
        }`}
      >
        <div className="shrink-0 p-4 border-b border-white/10 flex items-center justify-between gap-2 touch-none overscroll-none">
          <div className="flex items-center gap-2.5 min-w-0">
            <CompanyLogo size={42} className="border-[#C89B3C]/60" />
            <div className="min-w-0">
              <div className="text-[12.5px] font-extrabold leading-snug text-white">
                {COMPANY_INFO.nameAr}
              </div>
              <div
                dir="ltr"
                className="text-[9.5px] font-medium text-[#C89B3C] tracking-wide leading-tight mt-0.5 text-right break-words"
              >
                {COMPANY_INFO.nameEn}
              </div>
            </div>
          </div>
          <button
            type="button"
            onClick={() => setMobileMenuOpen(false)}
            className="lg:hidden p-1 text-white/70 hover:text-white cursor-pointer"
            aria-label="إغلاق القائمة"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <nav className="flex-1 min-h-0 overflow-y-auto overscroll-contain touch-pan-y p-2.5 space-y-1">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  setActiveTab(item.id);
                  setMobileMenuOpen(false);
                }}
                className={`w-full flex items-center justify-between gap-2 px-3 py-2.5 rounded-lg text-[13px] font-bold transition-colors cursor-pointer ${
                  isActive
                    ? 'bg-[#122E53] text-white border-r-4 border-[#C89B3C]'
                    : 'text-slate-300 hover:bg-white/5 hover:text-white'
                }`}
              >
                <span className="flex items-center gap-2.5 min-w-0">
                  <Icon className={`w-4 h-4 shrink-0 ${isActive ? 'text-[#C89B3C]' : 'text-slate-400'}`} />
                  <span className="truncate">{item.label}</span>
                </span>
                {item.badge && (
                  <span className="w-5 h-5 rounded bg-white/10 text-[10px] font-bold text-[#C89B3C] flex items-center justify-center shrink-0">
                    {item.badge}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        <div className="shrink-0 p-3.5 border-t border-white/10 space-y-2.5 text-xs touch-none overscroll-none">
          <div className="flex items-center justify-between text-slate-300">
            <span>التوازن المالي:</span>
            <span
              className={`font-bold ${
                balanceLines.length === 0
                  ? 'text-slate-400'
                  : p2.isBalanced
                    ? 'text-[#34D399]'
                    : 'text-red-300'
              }`}
            >
              {balanceLines.length === 0
                ? 'فارغ'
                : p2.isBalanced
                  ? 'متوازن'
                  : 'غير متوازن'}
            </span>
          </div>
          <div className="flex items-center justify-between text-slate-300">
            <span>الملفات المحفوظة:</span>
            <span dir="ltr" className="font-mono font-bold text-[#C89B3C]">
              {uploadedFiles.length}
            </span>
          </div>
          <button
            type="button"
            onClick={() => void handleClearAllData()}
            className={`w-full py-2 px-3 rounded-lg flex items-center justify-center gap-1.5 cursor-pointer font-bold transition-colors ${
              confirmClearAll
                ? 'bg-[#DC2626] hover:bg-red-700 text-white'
                : 'bg-white/5 hover:bg-white/10 text-slate-200'
            }`}
          >
            <Trash2 className="w-3.5 h-3.5" />
            <span>{confirmClearAll ? 'تأكيد المسح النهائي؟' : 'مسح جميع الملفات والبيانات'}</span>
          </button>
        </div>
      </aside>

      {/* Main Column */}
      <div className="flex-1 min-w-0 flex flex-col min-h-screen">
        {/* Clean Single-Row Top Header */}
        <header className="no-print sticky top-0 z-20 bg-white border-b border-slate-200 px-4 sm:px-6 h-16 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="lg:hidden p-2 rounded-lg text-[#0B1F3A] hover:bg-slate-100 cursor-pointer shrink-0"
              aria-label="فتح القائمة"
            >
              <Menu className="w-5 h-5" />
            </button>
            <CompanyLogo size={34} className="lg:hidden border-slate-200" />
            <h1 className="text-sm sm:text-base font-extrabold text-[#0B1F3A] truncate">
              {currentNav.label}
            </h1>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <span className="hidden md:inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-slate-50 border border-slate-200 text-xs font-bold text-[#0B1F3A] whitespace-nowrap">
              {periodLabel ? `الفترة: ${periodLabel}` : 'الفترة: غير محددة'}
            </span>
            <button
              type="button"
              onClick={() => setActiveTab('pipeline4')}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-[#ECFDF5] border border-emerald-200 text-[#047857] text-xs font-bold cursor-pointer whitespace-nowrap"
            >
              <span>النسبة:</span>
              <span dir="ltr" className="font-mono">{payrollSettings.ratePercent}%</span>
            </button>
          </div>
        </header>

        {/* Inline Toast */}
        {toast && (
          <div className="no-print px-4 sm:px-6 pt-3">
            <div
              className={`max-w-[1440px] mx-auto px-4 py-2.5 rounded-lg text-xs font-bold flex items-center gap-2 border ${
                toast.isError
                  ? 'bg-[#FEF2F2] text-[#DC2626] border-red-200'
                  : 'bg-[#ECFDF5] text-[#047857] border-emerald-200'
              }`}
            >
              {toast.isError ? <AlertTriangle className="w-4 h-4 shrink-0" /> : <CheckCircle2 className="w-4 h-4 shrink-0" />}
              <span>{toast.message}</span>
            </div>
          </div>
        )}

        <main className="flex-1 w-full max-w-[1440px] mx-auto px-4 sm:px-6 py-5 sm:py-6">
          {activeTab === 'hub' && (
            <HubOverviewView
              p1={p1}
              p2={p2}
              p3={p3}
              p4={p4}
              p5={p5}
              ratePercent={payrollSettings.ratePercent}
              targetYear={targetYear}
              uploadedFiles={uploadedFiles}
              uploadedReportsCount={uploadedReports.length + customReports.length}
              templates={templates}
              onUploadTemplate={handleUploadTemplate}
              onDownloadTemplate={handleDownloadTemplate}
              onDeleteTemplate={handleDeleteTemplate}
              onDownloadSavedFile={(id) => void handleDownloadSavedFile(id)}
              onDeleteSavedFile={(id) => void handleDeleteSavedFile(id)}
              onNavigate={setActiveTab}
            />
          )}

          {activeTab === 'pipeline1' && (
            <Pipeline1View
              p1={p1}
              periodLabel={periodLabel}
              onPeriodChange={setPeriodLabel}
              onUpdateLine={(id, patch) =>
                setIncomeLines((prev) => prev.map((l) => (l.id === id ? { ...l, ...patch } : l)))
              }
              onAddLine={(line) => setIncomeLines((prev) => [...prev, line])}
              onDeleteLine={(id) => setIncomeLines((prev) => prev.filter((l) => l.id !== id))}
              onUploadFile={handleUploadP1}
              rawSheets={p1Raw?.sheets}
              stats={p1Raw?.stats}
              returnTemplateMeta={templates.find((t) => t.slot === 'income_return_template')}
              onGetTemplateBuffer={() => getTemplateBuffer('income_return_template')}
              onNotify={notify}
            />
          )}

          {activeTab === 'pipeline2' && (
            <Pipeline2View
              p2={p2}
              periodLabel={periodLabel}
              onPeriodChange={setPeriodLabel}
              onUpdateLine={(id, patch) =>
                setBalanceLines((prev) => prev.map((l) => (l.id === id ? { ...l, ...patch } : l)))
              }
              onAddLine={(line) => setBalanceLines((prev) => [...prev, line])}
              onDeleteLine={(id) => setBalanceLines((prev) => prev.filter((l) => l.id !== id))}
              onUploadFile={handleUploadP2}
              rawSheets={p2Raw?.sheets}
              stats={p2Raw?.stats}
              returnTemplateMeta={templates.find((t) => t.slot === 'balance_return_template')}
              onGetTemplateBuffer={() => getTemplateBuffer('balance_return_template')}
              onNotify={notify}
            />
          )}

          {activeTab === 'pipeline3' && (
            <Pipeline3View
              p1={p1}
              p2={p2}
              p3={p3}
              periodLabel={periodLabel}
              openingAccumDepr={openingAccumDepr}
              onOpeningAccumDeprChange={setOpeningAccumDepr}
              onSyncProfitToBalance={handleSyncProfitToBalance}
              onSyncPayrollToIncome={handleSyncPayrollToIncome}
              onNotify={notify}
            />
          )}

          {activeTab === 'pipeline4' && (
            <Pipeline4View
              p4={p4}
              settings={payrollSettings}
              yearLabel={targetYear}
              onYearChange={setTargetYear}
              onUpdateSettings={(patch) => setPayrollSettings((prev) => ({ ...prev, ...patch }))}
              onUpdateEmployee={(id, patch) =>
                setEmployees((prev) => prev.map((e) => (e.id === id ? { ...e, ...patch } : e)))
              }
              onAddEmployee={(emp) => setEmployees((prev) => [...prev, emp])}
              onDeleteEmployee={(id) => setEmployees((prev) => prev.filter((e) => e.id !== id))}
              onAddCustomColumn={(col) =>
                setPayrollSettings((prev) => ({ ...prev, customColumns: [...prev.customColumns, col] }))
              }
              onRemoveCustomColumn={(id) =>
                setPayrollSettings((prev) => ({
                  ...prev,
                  customColumns: prev.customColumns.filter((c) => c.id !== id),
                }))
              }
              onUploadFile={handleUploadP4}
              rawSheets={p4Raw?.sheets}
              stats={p4Raw?.stats}
              payrollTemplateMeta={templates.find((t) => t.slot === 'payroll_template')}
              onGetTemplateBuffer={() => getTemplateBuffer('payroll_template')}
              onNotify={notify}
            />
          )}

          {activeTab === 'pipeline5' && (
            <Pipeline5View
              p1={p1}
              p2={p2}
              p4={p4}
              p5={p5}
              budgetSettings={budgetSettings}
              payrollSettings={payrollSettings}
              customReports={customReports}
              uploadedReports={uploadedReports}
              uploadedStats={p5Stats}
              yearLabel={targetYear}
              onUpdateBudgetSettings={(patch) =>
                setBudgetSettings((prev) => ({ ...prev, ...patch }))
              }
              onUploadFile={handleUploadP5}
              onClearUploadedReports={() => {
                setUploadedReports([]);
                setP5Stats(undefined);
                notify('تمت إزالة تقارير الملف المرفوع.');
              }}
              onNotify={notify}
            />
          )}

          {activeTab === 'sheets' && (
            <GoogleSheetsView
              gasConfig={gasConfig}
              onSaveGasConfig={setGasConfig}
              onTestConnection={handleTestGas}
              onSyncSummaryToSheet={handleSyncSummaryToSheet}
              isTesting={isTestingGas}
              isSyncing={isSyncingGas}
              onNotify={notify}
            />
          )}
        </main>

        <SmartAssistantBar
          messages={messages}
          isLoading={assistantLoading}
          onSendCommand={handleAssistantCommand}
        />
      </div>
    </div>
  );
}

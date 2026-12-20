const APP_BASE_URL =
  typeof import.meta !== 'undefined' && import.meta.env?.BASE_URL
    ? import.meta.env.BASE_URL
    : './';

export const COMPANY_INFO = {
  nameAr: 'شركة التنمية الريفية السودانية المحدودة',
  nameEn: 'SUDAN RURAL DEVELOPMENT COMPANY LTD.',
  currency: 'ج.س',
  logoPath: `${APP_BASE_URL}assets/aistudio/544279_537916506231472_2087755218_n_ebfbe561.jpg`,
};

export type ActiveTab =
  | 'hub'
  | 'pipeline1'
  | 'pipeline2'
  | 'pipeline3'
  | 'pipeline4'
  | 'pipeline5'
  | 'sheets';

export interface IngestionStats {
  fileName: string;
  sheetCount: number;
  rawRowCount: number;
  ignoredBlankRows: number;
  ignoredDuplicateHeaders: number;
  zeroedBlankNumerics: number;
  cleanedNumericCells: number;
}

export interface RawSheetPreview {
  sheetName: string;
  headers: string[];
  rows: (string | number)[][];
}

// ============================================================
// Pipeline 1: Income Statement -> Central Bank Monthly Return
// ============================================================
export type IncomeCategory =
  | 'operating_revenue'
  | 'investment_revenue'
  | 'other_revenue'
  | 'direct_cost'
  | 'payroll_expense'
  | 'admin_expense'
  | 'depreciation'
  | 'provisions'
  | 'other_expense'
  | 'tax_zakat';

export const INCOME_CATEGORY_LABELS: Record<IncomeCategory, string> = {
  operating_revenue: 'إيرادات النشاط والعمليات التشغيلية',
  investment_revenue: 'إيرادات التمويل والاستثمار',
  other_revenue: 'إيرادات أخرى',
  direct_cost: 'تكلفة الإيرادات والمصروفات المباشرة',
  payroll_expense: 'مصروفات العاملين والمرتبات',
  admin_expense: 'المصروفات الإدارية والعمومية',
  depreciation: 'الإهلاك والاستهلاك',
  provisions: 'المخصصات',
  other_expense: 'مصروفات أخرى',
  tax_zakat: 'الضرائب والزكاة',
};

export interface IncomeStatementLine {
  id: string;
  label: string;
  category: IncomeCategory;
  currentAmount: number;
  previousAmount: number;
  originalDisplay?: string;
}

export interface IncomeGroupedLine {
  category: IncomeCategory;
  labelAr: string;
  group: 'revenue' | 'direct_cost' | 'opex' | 'other_revenue' | 'tax_zakat';
  currentAmount: number;
  previousAmount: number;
  verticalPercent: number;
  momChangePercent: number | null;
  items: IncomeStatementLine[];
}

export interface Pipeline1Output {
  lines: IncomeStatementLine[];
  grouped: IncomeGroupedLine[];
  totalOperatingAndInvestmentRev: number;
  totalOtherRevenue: number;
  totalRevenues: number;
  directCosts: number;
  grossProfit: number;
  payrollExpenses: number;
  adminExpenses: number;
  depreciationExpenses: number;
  provisionsExpenses: number;
  otherExpenses: number;
  totalOpexAndAdmin: number;
  profitBeforeTax: number;
  taxAndZakat: number;
  netProfit: number;
  previousTotalRevenues: number;
  previousNetProfit: number;
  revenueMomPercent: number | null;
  netProfitMomPercent: number | null;
  originalSourceNetProfit: number;
  reconciliationDiff: number;
  isReconciled: boolean;
}

// ============================================================
// Pipeline 2: Balance Sheet -> Central Bank Financial Position
// ============================================================
export type BalanceCategory =
  | 'current_asset_cash'
  | 'current_asset_cb'
  | 'current_asset_receivables'
  | 'investment_asset'
  | 'fixed_asset_gross'
  | 'accumulated_depreciation'
  | 'other_asset'
  | 'current_liability'
  | 'provisions_liability'
  | 'long_term_liability'
  | 'other_liability'
  | 'capital'
  | 'reserves'
  | 'retained_earnings'
  | 'period_profit';

export const BALANCE_CATEGORY_LABELS: Record<BalanceCategory, string> = {
  current_asset_cash: 'النقدية بالخزينة والبنوك',
  current_asset_cb: 'الأرصدة لدى البنك المركزي',
  current_asset_receivables: 'المدينون والذمم',
  investment_asset: 'الاستثمارات والتمويل',
  fixed_asset_gross: 'الأصول الثابتة بالتكلفة',
  accumulated_depreciation: 'مجمع الإهلاك',
  other_asset: 'أصول أخرى',
  current_liability: 'الدائنون والالتزامات قصيرة الأجل',
  provisions_liability: 'المخصصات',
  long_term_liability: 'التزامات طويلة الأجل',
  other_liability: 'خصوم أخرى',
  capital: 'رأس المال المدفوع',
  reserves: 'الاحتياطيات القانونية والعامة',
  retained_earnings: 'الأرباح المرحلة',
  period_profit: 'أرباح / خسائر الفترة الحالية',
};

export interface BalanceSheetLine {
  id: string;
  label: string;
  category: BalanceCategory;
  amount: number;
  originalDisplay?: string;
}

export interface Pipeline2Output {
  lines: BalanceSheetLine[];
  cashAndBanks: number;
  centralBankBalances: number;
  receivables: number;
  investments: number;
  totalCurrentAssets: number;
  grossFixedAssets: number;
  accumulatedDepreciation: number;
  netFixedAssets: number;
  otherAssets: number;
  totalAssets: number;
  currentLiabilities: number;
  provisionsLiabilities: number;
  longTermLiabilities: number;
  otherLiabilities: number;
  totalCurrentLiabilitiesBlock: number;
  totalLiabilities: number;
  paidUpCapital: number;
  reserves: number;
  retainedEarnings: number;
  periodProfit: number;
  totalEquity: number;
  totalLiabilitiesAndEquity: number;
  balanceDiff: number;
  isBalanced: boolean;
  currentRatio: number | null;
  debtRatioPercent: number;
  equityToAssetsPercent: number;
}

// ============================================================
// Pipeline 3: Cross-Statement Reconciliation
// ============================================================
export interface ReconciliationCheckRow {
  id: string;
  name: string;
  sourceLabel: string;
  sourceValue: number;
  targetLabel: string;
  targetValue: number;
  diff: number;
  isMatched: boolean;
  note: string;
}

export interface Pipeline3Output {
  checks: ReconciliationCheckRow[];
  allMatched: boolean;
  matchedCount: number;
  unmatchedCount: number;
}

// ============================================================
// Pipeline 4: Payroll (2024–2026) -> 2027 + Human Capital
// ============================================================
export interface CustomPayrollColumn {
  id: string;
  label: string;
  /** Safe formula (e.g. "basic * 0.1") or constant string (e.g. "15000") */
  formula: string;
  /** Optional branch name restriction; empty/undefined means all branches */
  branchFilter?: string;
  includeInMonthly: boolean;
}

export interface PayrollEmployeeRaw {
  id: string;
  branch: string;
  name: string;
  grade: string;
  basic: number;
  hospitality: number;
  housing: number;
  professional: number;
  mileage: number;
  costOfLiving: number;
  expenses: number;
  childrenAllowance: number;
  familyAllowance: number;
  extraAllowances: number;
  annualBonus: number;
  /** Any extra non-numeric columns from the uploaded payroll file (e.g. job title, department, ID, bank account) */
  extraMeta?: Record<string, string>;
}

export interface PayrollSettings {
  ratePercent: number;
  applyScope: 'basic_and_linked' | 'total_gross';
  clothingMonths: number;
  /** If true, hospitality/housing/professional/costOfLiving/expenses scale dynamically from basicAfterIncrement based on their original ratio to basic */
  scaleLinkedAllowances: boolean;
  customColumns: CustomPayrollColumn[];
}

export interface ComputedPayrollRow {
  raw: PayrollEmployeeRaw;
  index: number;
  increment: number;
  basicAfterIncrement: number;
  hospitality: number;
  housing: number;
  professional: number;
  mileage: number;
  costOfLiving: number;
  expenses: number;
  childrenAllowance: number;
  familyAllowance: number;
  extraAllowances: number;
  customValues: Record<string, number>;
  customTotalMonthly: number;
  monthlyTotal: number;
  annualTotal: number;
  clothingAllowance: number;
  annualBonus: number;
  comprehensiveAnnualCost: number;
  /** Base monthly total at 0% increase for delta reporting */
  baseMonthlyTotal: number;
}

export interface PayrollTotals {
  employeeCount: number;
  basic: number;
  increment: number;
  basicAfterIncrement: number;
  hospitality: number;
  housing: number;
  professional: number;
  mileage: number;
  costOfLiving: number;
  expenses: number;
  childrenAllowance: number;
  familyAllowance: number;
  extraAllowances: number;
  customTotals: Record<string, number>;
  monthlyTotal: number;
  annualTotal: number;
  clothingAllowance: number;
  annualBonus: number;
  comprehensiveAnnualCost: number;
  baseMonthlyTotal: number;
  /** Horizontal sum of monthly columns minus vertical sum of row monthlyTotals */
  horizontalVerticalDiff: number;
  hasRoundingVariance: boolean;
}

export interface BranchPayrollGroup {
  branch: string;
  rows: ComputedPayrollRow[];
  totals: PayrollTotals;
}

export interface PayrollAuditIssue {
  id: string;
  severity: 'error' | 'warning';
  branch: string;
  employeeName: string;
  issue: string;
  suggestion: string;
}

export interface HumanCapitalRow {
  branch: string;
  employeeCount: number;
  monthlyPayroll: number;
  annualPayroll: number;
  clothingAllowance: number;
  annualBonus: number;
  comprehensiveAnnualCost: number;
  sharePercent: number;
}

export interface Pipeline4Output {
  rows: ComputedPayrollRow[];
  branchGroups: BranchPayrollGroup[];
  grandTotals: PayrollTotals;
  humanCapitalTable: HumanCapitalRow[];
  auditIssues: PayrollAuditIssue[];
}

// ============================================================
// Pipeline 5: Comprehensive 2027 Budget Plan + Analytical Reports
// ============================================================
export interface BudgetGrowthSettings {
  revenueGrowthPercent: number;
  directCostGrowthPercent: number;
  adminExpenseGrowthPercent: number;
  depreciationGrowthPercent: number;
  provisionsGrowthPercent: number;
  otherExpenseGrowthPercent: number;
  taxZakatRatePercent: number;
  capexBudget2027: number;
  /** When true, payroll line in 2027 budget auto-links from Pipeline 4 comprehensive annual cost (or annual payroll) */
  linkPayrollToPipeline4: boolean;
}

export interface BudgetLineRow {
  id: string;
  label: string;
  group: 'revenue' | 'direct_cost' | 'payroll' | 'opex' | 'capex';
  actual2026: number;
  budget2027: number;
  variance: number;
  changePercent: number | null;
  weightPercent: number;
  isLinkedFromPayroll?: boolean;
}

export interface AnalyticalTableReport {
  id: string;
  tableTitle: string;
  scope:
    | 'payroll_total'
    | 'branch'
    | 'human_capital'
    | 'revenue_budget'
    | 'expense_budget'
    | 'monthly_returns'
    | 'balance_sheet'
    | 'uploaded_table'
    | 'custom';
  sourceFileName?: string;
  kpis: { label: string; value: string }[];
  narrative: string;
  topDrivers: string[];
  auditNotesAndRecommendations: string[];
  tableData?: {
    headers: string[];
    rows: (string | number)[][];
  };
}

export interface Pipeline5Output {
  revenueLines: BudgetLineRow[];
  expenseLines: BudgetLineRow[];
  capexLine: BudgetLineRow;
  totalRevenue2026: number;
  totalRevenue2027: number;
  totalExpense2026: number;
  totalExpense2027: number;
  profitBeforeTax2026: number;
  profitBeforeTax2027: number;
  taxZakat2027: number;
  netProfit2026: number;
  netProfit2027: number;
  humanCapitalAnnualCost2027: number;
  reports: AnalyticalTableReport[];
}

// ============================================================
// Google Sheets / Apps Script Sync & Assistant
// ============================================================
export interface GasConfig {
  webAppUrl: string;
  lastSyncedAt?: string;
  connectedSheetUrl?: string;
  connectedSheetName?: string;
}

export interface AssistantMessage {
  id: string;
  role: 'user' | 'assistant';
  text: string;
  timestamp: string;
  error?: boolean;
  actionsExecuted?: string[];
}

export const EMPTY_PAYROLL_SETTINGS: PayrollSettings = {
  ratePercent: 0,
  applyScope: 'basic_and_linked',
  clothingMonths: 0,
  scaleLinkedAllowances: true,
  customColumns: [],
};

export const EMPTY_BUDGET_SETTINGS: BudgetGrowthSettings = {
  revenueGrowthPercent: 0,
  directCostGrowthPercent: 0,
  adminExpenseGrowthPercent: 0,
  depreciationGrowthPercent: 0,
  provisionsGrowthPercent: 0,
  otherExpenseGrowthPercent: 0,
  taxZakatRatePercent: 0,
  capexBudget2027: 0,
  linkPayrollToPipeline4: true,
};

// ============================================================
// Reference Templates Library (Hub Dashboard)
// ============================================================
export type TemplateSlotId =
  | 'income_source'
  | 'balance_source'
  | 'income_return_template'
  | 'balance_return_template'
  | 'payroll_template';

export const TEMPLATE_SLOT_INFO: Record<
  TemplateSlotId,
  { title: string; roleLabel: string; description: string }
> = {
  income_source: {
    title: 'شكل ملف قائمة الدخل',
    roleLabel: 'مرجع القراءة والتصنيف',
    description: 'ارفع شكل ملف قائمة الدخل المعتاد لتعريف النظام على هيكله وبنوده وأي بنود إضافية فيه.',
  },
  balance_source: {
    title: 'شكل ملف المركز المالي / الميزانية',
    roleLabel: 'مرجع القراءة والتصنيف',
    description: 'ارفع شكل ملف الميزانية أو المركز المالي لتعريف النظام على هيكله وبنوده الإضافية.',
  },
  income_return_template: {
    title: 'نموذج راجعة قائمة الدخل (بنك السودان)',
    roleLabel: 'نموذج التصدير الرسمي',
    description: 'سيتم توليد ملف راجعة الدخل بنفس تصميم وألوان وتنسيق هذا النموذج مع تحديث الأرقام وإضافة أي بنود جديدة.',
  },
  balance_return_template: {
    title: 'نموذج راجعة المركز المالي (بنك السودان)',
    roleLabel: 'نموذج التصدير الرسمي',
    description: 'سيتم توليد ملف راجعة المركز المالي بنفس تصميم وألوان وتنسيق هذا النموذج مع تحديث الأرقام وإضافة أي بنود جديدة.',
  },
  payroll_template: {
    title: 'نموذج ملف المرتبات المرجعي',
    roleLabel: 'مرجع القراءة والتصدير',
    description: 'سيتم تطبيق الزيادات والحسابات وإرجاع ملف المرتبات بنفس شكل هذا النموذج مع الحفاظ على جميع الأعمدة الإضافية.',
  },
};

export interface TemplateMeta {
  slot: TemplateSlotId;
  fileName: string;
  fileSize: number;
  mimeType: string;
  uploadedAt: string;
  sheetNames: string[];
  rowCount: number;
  colCount: number;
  detectedHeaders: string[];
  detectedLabels: string[];
  extraItems: string[];
  isNativeXlsx: boolean;
  previewSheets: RawSheetPreview[];
}

export const ALL_SPREADSHEET_ACCEPT =
  '.xlsx,.xls,.xlsm,.xlsb,.ods,.xltx,.xltm,.xlt,.csv,.tsv,.txt,.xml,.dif,.slk';


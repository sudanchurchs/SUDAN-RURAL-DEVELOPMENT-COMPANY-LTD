import type {
  BalanceSheetLine,
  BudgetGrowthSettings,
  IncomeStatementLine,
  PayrollEmployeeRaw,
  PayrollSettings,
} from '../types/finance';

/**
 * Default realistic SRDC employee roster (4 branches) used on first load
 * so all 5 transformation pipelines can be tested immediately.
 * Users can edit any cell, add/remove employees, or replace entirely via Excel/CSV upload.
 */
export const SAMPLE_PAYROLL_EMPLOYEES: PayrollEmployeeRaw[] = [
  // الخرطوم المقرن (المركز الرئيسي)
  {
    id: 'emp-1',
    branch: 'الخرطوم المقرن',
    name: 'أحمد محمد عثمان الطيب',
    grade: 'الدرجة الأولى',
    basic: 420000,
    hospitality: 84000,
    housing: 105000,
    professional: 63000,
    mileage: 35000,
    costOfLiving: 84000,
    expenses: 21000,
    childrenAllowance: 18000,
    familyAllowance: 25000,
    extraAllowances: 30000,
    annualBonus: 150000,
  },
  {
    id: 'emp-2',
    branch: 'الخرطوم المقرن',
    name: 'فاطمة عبد الله إبراهيم',
    grade: 'الدرجة الثانية',
    basic: 340000,
    hospitality: 51000,
    housing: 85000,
    professional: 51000,
    mileage: 28000,
    costOfLiving: 68000,
    expenses: 17000,
    childrenAllowance: 12000,
    familyAllowance: 20000,
    extraAllowances: 15000,
    annualBonus: 120000,
  },
  {
    id: 'emp-3',
    branch: 'الخرطوم المقرن',
    name: 'ياسر حسن آدم',
    grade: 'الدرجة الثالثة',
    basic: 270000,
    hospitality: 27000,
    housing: 54000,
    professional: 40500,
    mileage: 20000,
    costOfLiving: 54000,
    expenses: 13500,
    childrenAllowance: 12000,
    familyAllowance: 15000,
    extraAllowances: 10000,
    annualBonus: 90000,
  },
  {
    id: 'emp-4',
    branch: 'الخرطوم المقرن',
    name: 'سارة الطاهر بابكر',
    grade: 'الدرجة الرابعة',
    basic: 220000,
    hospitality: 22000,
    housing: 44000,
    professional: 33000,
    mileage: 15000,
    costOfLiving: 44000,
    expenses: 11000,
    childrenAllowance: 6000,
    familyAllowance: 12000,
    extraAllowances: 8000,
    annualBonus: 70000,
  },

  // الولاية الشمالية
  {
    id: 'emp-5',
    branch: 'الولاية الشمالية',
    name: 'عثمان عوض الكريم الزين',
    grade: 'الدرجة الثانية',
    basic: 310000,
    hospitality: 46500,
    housing: 62000,
    professional: 46500,
    mileage: 32000,
    costOfLiving: 62000,
    expenses: 15500,
    childrenAllowance: 18000,
    familyAllowance: 20000,
    extraAllowances: 12000,
    annualBonus: 100000,
  },
  {
    id: 'emp-6',
    branch: 'الولاية الشمالية',
    name: 'خديجة سليمان الفكي',
    grade: 'الدرجة الثالثة',
    basic: 245000,
    hospitality: 24500,
    housing: 49000,
    professional: 36750,
    mileage: 22000,
    costOfLiving: 49000,
    expenses: 12250,
    childrenAllowance: 12000,
    familyAllowance: 15000,
    extraAllowances: 10000,
    annualBonus: 80000,
  },
  {
    id: 'emp-7',
    branch: 'الولاية الشمالية',
    name: 'مصطفى إدريس محمد',
    grade: 'الدرجة الرابعة',
    basic: 195000,
    hospitality: 19500,
    housing: 39000,
    professional: 29250,
    mileage: 18000,
    costOfLiving: 39000,
    expenses: 9750,
    childrenAllowance: 12000,
    familyAllowance: 12000,
    extraAllowances: 7000,
    annualBonus: 60000,
  },
  {
    id: 'emp-8',
    branch: 'الولاية الشمالية',
    name: 'عائشة نور الدين حمد',
    grade: 'الدرجة الخامسة',
    basic: 165000,
    hospitality: 16500,
    housing: 33000,
    professional: 16500,
    mileage: 15000,
    costOfLiving: 33000,
    expenses: 8250,
    childrenAllowance: 6000,
    familyAllowance: 10000,
    extraAllowances: 5000,
    annualBonus: 45000,
  },

  // ولاية نهر النيل
  {
    id: 'emp-9',
    branch: 'ولاية نهر النيل',
    name: 'الطيب عبد الرحمن صالح',
    grade: 'الدرجة الثانية',
    basic: 300000,
    hospitality: 45000,
    housing: 60000,
    professional: 45000,
    mileage: 30000,
    costOfLiving: 60000,
    expenses: 15000,
    childrenAllowance: 18000,
    familyAllowance: 20000,
    extraAllowances: 12000,
    annualBonus: 95000,
  },
  {
    id: 'emp-10',
    branch: 'ولاية نهر النيل',
    name: 'مريم بشير الحسن',
    grade: 'الدرجة الثالثة',
    basic: 235000,
    hospitality: 23500,
    housing: 47000,
    professional: 35250,
    mileage: 20000,
    costOfLiving: 47000,
    expenses: 11750,
    childrenAllowance: 12000,
    familyAllowance: 15000,
    extraAllowances: 8000,
    annualBonus: 75000,
  },
  {
    id: 'emp-11',
    branch: 'ولاية نهر النيل',
    name: 'عبد العزيز الأمين يوسف',
    grade: 'الدرجة الرابعة',
    basic: 185000,
    hospitality: 18500,
    housing: 37000,
    professional: 27750,
    mileage: 18000,
    costOfLiving: 37000,
    expenses: 9250,
    childrenAllowance: 6000,
    familyAllowance: 12000,
    extraAllowances: 6000,
    annualBonus: 55000,
  },
  {
    id: 'emp-12',
    branch: 'ولاية نهر النيل',
    name: 'هاجر صديق عمر',
    grade: 'الدرجة الخامسة',
    basic: 160000,
    hospitality: 16000,
    housing: 32000,
    professional: 16000,
    mileage: 14000,
    costOfLiving: 32000,
    expenses: 8000,
    childrenAllowance: 6000,
    familyAllowance: 10000,
    extraAllowances: 5000,
    annualBonus: 45000,
  },

  // ولاية الجزيرة
  {
    id: 'emp-13',
    branch: 'ولاية الجزيرة',
    name: 'كمال الدين دفع الله',
    grade: 'الدرجة الثانية',
    basic: 295000,
    hospitality: 44250,
    housing: 59000,
    professional: 44250,
    mileage: 28000,
    costOfLiving: 59000,
    expenses: 14750,
    childrenAllowance: 12000,
    familyAllowance: 20000,
    extraAllowances: 10000,
    annualBonus: 90000,
  },
  {
    id: 'emp-14',
    branch: 'ولاية الجزيرة',
    name: 'أميرة خالد المحجوب',
    grade: 'الدرجة الثالثة',
    basic: 230000,
    hospitality: 23000,
    housing: 46000,
    professional: 34500,
    mileage: 18000,
    costOfLiving: 46000,
    expenses: 11500,
    childrenAllowance: 12000,
    familyAllowance: 15000,
    extraAllowances: 8000,
    annualBonus: 72000,
  },
  {
    id: 'emp-15',
    branch: 'ولاية الجزيرة',
    name: 'إبراهيم النور علي',
    grade: 'الدرجة الرابعة',
    basic: 180000,
    hospitality: 18000,
    housing: 36000,
    professional: 27000,
    mileage: 16000,
    costOfLiving: 36000,
    expenses: 9000,
    childrenAllowance: 6000,
    familyAllowance: 12000,
    extraAllowances: 6000,
    annualBonus: 55000,
  },
  {
    id: 'emp-16',
    branch: 'ولاية الجزيرة',
    name: 'نوال التجاني أحمد',
    grade: 'الدرجة الخامسة',
    basic: 155000,
    hospitality: 15500,
    housing: 31000,
    professional: 15500,
    mileage: 14000,
    costOfLiving: 31000,
    expenses: 7750,
    childrenAllowance: 6000,
    familyAllowance: 10000,
    extraAllowances: 5000,
    annualBonus: 42000,
  },
];

// Sum of SAMPLE_PAYROLL_EMPLOYEES base monthly total at 0% rate:
// Computed deterministically so Income Statement matches Payroll Sheet to 0.00!
function computeBasePayrollMonthlySum(): number {
  return SAMPLE_PAYROLL_EMPLOYEES.reduce(
    (sum, e) =>
      sum +
      e.basic +
      e.hospitality +
      e.housing +
      e.professional +
      e.mileage +
      e.costOfLiving +
      e.expenses +
      e.childrenAllowance +
      e.familyAllowance +
      e.extraAllowances,
    0
  );
}

export const SAMPLE_BASE_PAYROLL_MONTHLY = computeBasePayrollMonthlySum();

// Exact realistic SRDC Income Statement (Monthly Return basis — matches payroll & balance sheet profit)
// Revenues: 18,500,000 + 4,200,000 + 850,000 = 23,550,000
// Direct costs: 3,150,000
// Gross profit: 23,550,000 - 850,000 (other rev) - 3,150,000 = 19,550,000
// Opex: payroll (SAMPLE_BASE_PAYROLL_MONTHLY = 7,561,500) + admin 2,488,500 + depr 650,000 + prov 450,000 + other 200,000
// Wait let's calculate exact net profit so Balance Sheet period_profit matches to 0.00!
const SAMPLE_DIRECT_COST = 3150000;
const SAMPLE_OP_REV = 18500000;
const SAMPLE_INV_REV = 4200000;
const SAMPLE_OTHER_REV = 850000;
const SAMPLE_ADMIN = 2488500;
const SAMPLE_DEPR = 650000;
const SAMPLE_PROV = 450000;
const SAMPLE_OTHER_EXP = 200000;
const SAMPLE_TAX_ZAKAT = 1150000;

export const SAMPLE_NET_PROFIT =
  SAMPLE_OP_REV +
  SAMPLE_INV_REV -
  SAMPLE_DIRECT_COST -
  (SAMPLE_BASE_PAYROLL_MONTHLY + SAMPLE_ADMIN + SAMPLE_DEPR + SAMPLE_PROV + SAMPLE_OTHER_EXP) +
  SAMPLE_OTHER_REV -
  SAMPLE_TAX_ZAKAT;

export const SAMPLE_INCOME_LINES: IncomeStatementLine[] = [
  {
    id: 'inc-1',
    label: 'إيرادات المرابحة والتمويل الريفي',
    category: 'operating_revenue',
    currentAmount: 14200000,
    previousAmount: 12950000,
  },
  {
    id: 'inc-2',
    label: 'عمولات الخدمات المصرفية والتحصيل',
    category: 'operating_revenue',
    currentAmount: 4300000,
    previousAmount: 3980000,
  },
  {
    id: 'inc-3',
    label: 'عوائد الاستثمارات والودائع الإسلامية',
    category: 'investment_revenue',
    currentAmount: 4200000,
    previousAmount: 3850000,
  },
  {
    id: 'inc-4',
    label: 'إيرادات متنوعة وأرباح بيع أصول',
    category: 'other_revenue',
    currentAmount: 850000,
    previousAmount: 620000,
  },
  {
    id: 'inc-5',
    label: 'تكلفة الأموال والتمويل المباشر',
    category: 'direct_cost',
    currentAmount: SAMPLE_DIRECT_COST,
    previousAmount: 2900000,
  },
  {
    id: 'inc-6',
    label: 'المرتبات والأجور والبدلات الشهرية',
    category: 'payroll_expense',
    currentAmount: SAMPLE_BASE_PAYROLL_MONTHLY,
    previousAmount: 7100000,
  },
  {
    id: 'inc-7',
    label: 'مصروفات إدارية وعمومية وتشغيلية',
    category: 'admin_expense',
    currentAmount: SAMPLE_ADMIN,
    previousAmount: 2300000,
  },
  {
    id: 'inc-8',
    label: 'إهلاك الأصول الثابتة والمعدات',
    category: 'depreciation',
    currentAmount: SAMPLE_DEPR,
    previousAmount: 620000,
  },
  {
    id: 'inc-9',
    label: 'مخصصات التمويل المتعثر والمخاطر',
    category: 'provisions',
    currentAmount: SAMPLE_PROV,
    previousAmount: 400000,
  },
  {
    id: 'inc-10',
    label: 'مصروفات تشغيلية أخرى',
    category: 'other_expense',
    currentAmount: SAMPLE_OTHER_EXP,
    previousAmount: 180000,
  },
  {
    id: 'inc-11',
    label: 'ضرائب الدخل والزكاة المقدرة',
    category: 'tax_zakat',
    currentAmount: SAMPLE_TAX_ZAKAT,
    previousAmount: 1020000,
  },
];

// Balance Sheet engineered so:
// Total Assets == Total Liabilities + Equity EXACTLY (diff === 0)
// AND Period Profit == SAMPLE_NET_PROFIT EXACTLY
// AND Accum Depreciation = openingAccumDepr (18,350,000) + SAMPLE_DEPR (650,000) = 19,000,000!
export const SAMPLE_OPENING_ACCUM_DEPR = 18350000;

const TOTAL_ASSETS_TARGET =
  48500000 + // cash
  36000000 + // CB balances
  24500000 + // receivables
  92000000 + // investments & financing portfolio
  (68000000 - 19000000) + // net fixed assets = 49,000,000
  12000000; // other assets
// Total Assets = 262,000,000

const LIABILITIES_SUM =
  34500000 + // current liabilities
  14200000 + // provisions
  48000000 + // long term liabilities
  6300000; // other liabilities
// Total Liabilities = 103,000,000

const EQUITY_EXCEPT_PROFIT = 110000000 + 28000000 + (TOTAL_ASSETS_TARGET - LIABILITIES_SUM - 110000000 - 28000000 - SAMPLE_NET_PROFIT);
const SAMPLE_RETAINED = TOTAL_ASSETS_TARGET - LIABILITIES_SUM - 110000000 - 28000000 - SAMPLE_NET_PROFIT;

export const SAMPLE_BALANCE_LINES: BalanceSheetLine[] = [
  { id: 'bs-1', label: 'النقدية بالخزينة والبنوك المحلية', category: 'current_asset_cash', amount: 48500000 },
  { id: 'bs-2', label: 'الأرصدة والاحتياطي لدى البنك المركزي', category: 'current_asset_cb', amount: 36000000 },
  { id: 'bs-3', label: 'المدينون والذمم المدينة والمصروفات المقدمة', category: 'current_asset_receivables', amount: 24500000 },
  { id: 'bs-4', label: 'محفظة التمويل والاستثمارات الإسلامية', category: 'investment_asset', amount: 92000000 },
  { id: 'bs-5', label: 'الأصول الثابتة بالتكلفة (عقارات، أجهزة، مركبات)', category: 'fixed_asset_gross', amount: 68000000 },
  { id: 'bs-6', label: 'مجمع إهلاك الأصول الثابتة', category: 'accumulated_depreciation', amount: 19000000 },
  { id: 'bs-7', label: 'أصول أخرى ومشروعات تحت التنفيذ', category: 'other_asset', amount: 12000000 },
  { id: 'bs-8', label: 'الدائنون والالتزامات قصيرة الأجل', category: 'current_liability', amount: 34500000 },
  { id: 'bs-9', label: 'مخصصات الزكاة والضرائب ومكافأة نهاية الخدمة', category: 'provisions_liability', amount: 14200000 },
  { id: 'bs-10', label: 'تمويلات والتزامات طويلة الأجل', category: 'long_term_liability', amount: 48000000 },
  { id: 'bs-11', label: 'خصوم وأرصدة دائنة أخرى', category: 'other_liability', amount: 6300000 },
  { id: 'bs-12', label: 'رأس المال المدفوع', category: 'capital', amount: 110000000 },
  { id: 'bs-13', label: 'الاحتياطي القانوني والاحتياطي العام', category: 'reserves', amount: 28000000 },
  { id: 'bs-14', label: 'الأرباح المرحلة من فترات سابقة', category: 'retained_earnings', amount: SAMPLE_RETAINED },
  { id: 'bs-15', label: 'صافي ربح الفترة الحالية', category: 'period_profit', amount: SAMPLE_NET_PROFIT },
];

export const DEFAULT_PAYROLL_SETTINGS: PayrollSettings = {
  ratePercent: 5,
  applyScope: 'basic_and_linked',
  clothingMonths: 4,
  scaleLinkedAllowances: true,
  customColumns: [],
};

export const DEFAULT_BUDGET_SETTINGS: BudgetGrowthSettings = {
  revenueGrowthPercent: 18,
  directCostGrowthPercent: 10,
  adminExpenseGrowthPercent: 12,
  depreciationGrowthPercent: 8,
  provisionsGrowthPercent: 5,
  otherExpenseGrowthPercent: 10,
  taxZakatRatePercent: 12,
  capexBudget2027: 18000000,
  linkPayrollToPipeline4: true,
};

export const _unusedCheck = EQUITY_EXCEPT_PROFIT;

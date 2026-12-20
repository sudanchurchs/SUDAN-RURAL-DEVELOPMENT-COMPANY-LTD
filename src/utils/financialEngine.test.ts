import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  cleanNumericCell,
  computePipeline1,
  computePipeline2,
  computePipeline3,
  computePipeline4,
  computePipeline5,
} from './financialEngine';
import {
  EMPTY_BUDGET_SETTINGS,
  EMPTY_PAYROLL_SETTINGS,
  type BalanceSheetLine,
  type BudgetGrowthSettings,
  type IncomeStatementLine,
  type PayrollEmployeeRaw,
  type PayrollSettings,
} from '../types/finance';

// Inline unit-test fixtures only (never imported by the application).
const TEST_PAYROLL: PayrollEmployeeRaw[] = [
  {
    id: 't-emp-1',
    branch: 'Branch A',
    name: 'Employee One',
    grade: 'G1',
    basic: 200000,
    hospitality: 40000,
    housing: 50000,
    professional: 30000,
    mileage: 15000,
    costOfLiving: 40000,
    expenses: 10000,
    childrenAllowance: 10000,
    familyAllowance: 15000,
    extraAllowances: 10000,
    annualBonus: 50000,
  },
  {
    id: 't-emp-2',
    branch: 'Branch B',
    name: 'Employee Two',
    grade: 'G2',
    basic: 150000,
    hospitality: 15000,
    housing: 30000,
    professional: 20000,
    mileage: 10000,
    costOfLiving: 30000,
    expenses: 5000,
    childrenAllowance: 6000,
    familyAllowance: 10000,
    extraAllowances: 4000,
    annualBonus: 30000,
  },
];

const TEST_PAYROLL_BASE_SUM = TEST_PAYROLL.reduce(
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

const TEST_INCOME: IncomeStatementLine[] = [
  { id: 'ti-1', label: 'Operating Rev', category: 'operating_revenue', currentAmount: 1000000, previousAmount: 900000 },
  { id: 'ti-2', label: 'Investment Rev', category: 'investment_revenue', currentAmount: 500000, previousAmount: 450000 },
  { id: 'ti-3', label: 'Other Rev', category: 'other_revenue', currentAmount: 100000, previousAmount: 50000 },
  { id: 'ti-4', label: 'Direct Cost', category: 'direct_cost', currentAmount: 200000, previousAmount: 180000 },
  { id: 'ti-5', label: 'Payroll', category: 'payroll_expense', currentAmount: TEST_PAYROLL_BASE_SUM, previousAmount: 650000 },
  { id: 'ti-6', label: 'Admin', category: 'admin_expense', currentAmount: 100000, previousAmount: 90000 },
  { id: 'ti-7', label: 'Depr', category: 'depreciation', currentAmount: 50000, previousAmount: 50000 },
  { id: 'ti-8', label: 'Tax', category: 'tax_zakat', currentAmount: 50000, previousAmount: 40000 },
];

const TEST_NET_PROFIT =
  1000000 + 500000 - 200000 - (TEST_PAYROLL_BASE_SUM + 100000 + 50000) + 100000 - 50000;

const TEST_OPENING_DEPR = 250000;

const TEST_BALANCE: BalanceSheetLine[] = [
  { id: 'tb-1', label: 'Cash', category: 'current_asset_cash', amount: 1200000 },
  { id: 'tb-2', label: 'Fixed Gross', category: 'fixed_asset_gross', amount: 1000000 },
  { id: 'tb-3', label: 'Accum Depr', category: 'accumulated_depreciation', amount: 300000 },
  { id: 'tb-4', label: 'Current Liab', category: 'current_liability', amount: 400000 },
  { id: 'tb-5', label: 'Capital', category: 'capital', amount: 1000000 },
  { id: 'tb-6', label: 'Retained', category: 'retained_earnings', amount: 1900000 - 400000 - 1000000 - TEST_NET_PROFIT },
  { id: 'tb-7', label: 'Period Profit', category: 'period_profit', amount: TEST_NET_PROFIT },
];

const TEST_PAYROLL_SETTINGS: PayrollSettings = {
  ratePercent: 5,
  applyScope: 'basic_and_linked',
  clothingMonths: 4,
  scaleLinkedAllowances: true,
  customColumns: [],
};

const TEST_BUDGET_SETTINGS: BudgetGrowthSettings = {
  revenueGrowthPercent: 10,
  directCostGrowthPercent: 5,
  adminExpenseGrowthPercent: 5,
  depreciationGrowthPercent: 0,
  provisionsGrowthPercent: 0,
  otherExpenseGrowthPercent: 0,
  taxZakatRatePercent: 10,
  capexBudget2027: 500000,
  linkPayrollToPipeline4: true,
};

describe('cleanNumericCell', () => {
  it('strips commas, currency, Arabic-Indic digits, and preserves decimals & parentheses negatives', () => {
    assert.equal(cleanNumericCell('1,250.75 ج.س').num, 1250.75);
    assert.equal(cleanNumericCell('(4,500.50)').num, -4500.5);
    assert.equal(cleanNumericCell('١٢٣٤٥').num, 12345);
    assert.equal(cleanNumericCell('').num, 0);
    assert.equal(cleanNumericCell('').wasBlank, true);
    assert.equal(cleanNumericCell('   ').wasBlank, true);
  });
});

describe('Empty workspace integrity (zero demo/sample data)', () => {
  it('returns zero totals and zero generated analytical reports when empty', () => {
    const p1 = computePipeline1([]);
    const p2 = computePipeline2([]);
    const p4 = computePipeline4([], EMPTY_PAYROLL_SETTINGS);
    const p5 = computePipeline5(p1, p2, p4, EMPTY_BUDGET_SETTINGS, EMPTY_PAYROLL_SETTINGS, '');

    assert.equal(p1.lines.length, 0);
    assert.equal(p1.totalRevenues, 0);
    assert.equal(p1.netProfit, 0);
    assert.equal(p2.lines.length, 0);
    assert.equal(p2.totalAssets, 0);
    assert.equal(p4.rows.length, 0);
    assert.equal(p4.auditIssues.length, 0);
    assert.equal(p5.reports.length, 0);
  });
});

describe('Cross-statement calculation integrity (isolated fixtures)', () => {
  it('Pipeline 1 computes exact totals, vertical %, MoM %, and reconciles to 0.00', () => {
    const p1 = computePipeline1(TEST_INCOME);
    assert.equal(p1.totalRevenues, 1600000);
    assert.equal(p1.directCosts, 200000);
    assert.equal(p1.grossProfit, 1300000);
    assert.equal(p1.isReconciled, true);
    assert.equal(p1.reconciliationDiff, 0);
    assert.ok(p1.revenueMomPercent !== null && p1.revenueMomPercent > 0);
  });

  it('Pipeline 2 balances Assets == Liabilities + Equity EXACTLY to 0.00', () => {
    const p2 = computePipeline2(TEST_BALANCE);
    assert.equal(p2.totalAssets, 1900000);
    assert.equal(p2.netFixedAssets, 700000);
    assert.equal(p2.balanceDiff, 0);
    assert.equal(p2.isBalanced, true);
    assert.equal(p2.currentRatio, 3);
  });

  it('Pipeline 3 reconciles ALL 4 cross-statement checks to EXACT 0.00 when payroll rate is 0%', () => {
    const p1 = computePipeline1(TEST_INCOME);
    const p2 = computePipeline2(TEST_BALANCE);
    const p4Base = computePipeline4(TEST_PAYROLL, { ...TEST_PAYROLL_SETTINGS, ratePercent: 0 });
    const p3 = computePipeline3(p1, p2, p4Base.grandTotals.monthlyTotal, TEST_OPENING_DEPR);
    assert.equal(p3.checks.length, 4);
    assert.equal(p3.allMatched, true);
    assert.equal(p3.unmatchedCount, 0);
    for (const c of p3.checks) {
      assert.equal(c.diff, 0);
    }
  });
});

describe('Pipeline 4 payroll engine', () => {
  it('applies Rate_Cell dynamically, calculates clothingAllowance & horizontal==vertical parity', () => {
    const p4 = computePipeline4(TEST_PAYROLL, { ...TEST_PAYROLL_SETTINGS, ratePercent: 12, clothingMonths: 4 });
    assert.equal(p4.grandTotals.employeeCount, 2);
    assert.equal(p4.branchGroups.length, 2);
    assert.equal(p4.auditIssues.length, 0);
    assert.equal(p4.grandTotals.hasRoundingVariance, false);
    assert.ok(p4.grandTotals.monthlyTotal > p4.grandTotals.baseMonthlyTotal);
    assert.equal(p4.grandTotals.annualTotal, Math.round(p4.grandTotals.monthlyTotal * 12 * 100) / 100);
  });

  it('applies custom dynamic columns scoped to a single branch accurately', () => {
    const p4 = computePipeline4(TEST_PAYROLL, {
      ...TEST_PAYROLL_SETTINGS,
      ratePercent: 0,
      customColumns: [
        {
          id: 'telecom',
          label: 'Telecom',
          formula: '15000',
          branchFilter: 'Branch A',
          includeInMonthly: true,
        },
      ],
    });
    assert.equal(p4.grandTotals.customTotals.telecom, 15000);
    assert.equal(p4.branchGroups.find((g) => g.branch === 'Branch A')!.totals.customTotals.telecom, 15000);
    assert.equal(p4.branchGroups.find((g) => g.branch === 'Branch B')!.totals.customTotals.telecom, 0);
  });

  it('detects duplicate employee name, zero basic, and negative allowance anomalies', () => {
    const bad = [
      ...TEST_PAYROLL.slice(0, 1),
      { ...TEST_PAYROLL[0], id: 'dup-1', basic: 0, housing: -5000, grade: '' },
    ];
    const p4 = computePipeline4(bad, EMPTY_PAYROLL_SETTINGS);
    assert.ok(p4.auditIssues.length >= 4);
  });
});

describe('Pipeline 5 comprehensive budget & analytical reports', () => {
  it('links Human Capital automatically and generates separate analytical reports for each populated table', () => {
    const p1 = computePipeline1(TEST_INCOME);
    const p2 = computePipeline2(TEST_BALANCE);
    const p4 = computePipeline4(TEST_PAYROLL, TEST_PAYROLL_SETTINGS);
    const p5 = computePipeline5(p1, p2, p4, TEST_BUDGET_SETTINGS, TEST_PAYROLL_SETTINGS, '2027');

    const payrollLine = p5.expenseLines.find((l) => l.group === 'payroll')!;
    assert.equal(payrollLine.isLinkedFromPayroll, true);
    assert.equal(payrollLine.budget2027, p4.grandTotals.comprehensiveAnnualCost);

    // 1 total payroll + 2 branches + 1 human capital + 1 rev budget + 1 exp budget + 1 monthly returns + 1 balance sheet = 8
    assert.equal(p5.reports.length, 8);
  });
});

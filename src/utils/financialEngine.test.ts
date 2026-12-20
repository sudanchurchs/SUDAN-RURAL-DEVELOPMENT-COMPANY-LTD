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
  DEFAULT_BUDGET_SETTINGS,
  DEFAULT_PAYROLL_SETTINGS,
  SAMPLE_BALANCE_LINES,
  SAMPLE_INCOME_LINES,
  SAMPLE_OPENING_ACCUM_DEPR,
  SAMPLE_PAYROLL_EMPLOYEES,
} from '../data/srdcSampleData';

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

describe('SRDC sample dataset exact cross-statement integrity', () => {
  it('Pipeline 1 computes exact totals, vertical %, MoM %, and reconciles to 0.00', () => {
    const p1 = computePipeline1(SAMPLE_INCOME_LINES);
    assert.equal(p1.totalRevenues, 23550000);
    assert.equal(p1.directCosts, 3150000);
    assert.equal(p1.grossProfit, 19550000); // (18.5M + 4.2M) - 3.15M
    assert.equal(p1.isReconciled, true);
    assert.equal(p1.reconciliationDiff, 0);
    assert.ok(p1.revenueMomPercent !== null && p1.revenueMomPercent > 0);
  });

  it('Pipeline 2 balances Assets == Liabilities + Equity EXACTLY to 0.00 with accurate ratios', () => {
    const p2 = computePipeline2(SAMPLE_BALANCE_LINES);
    assert.equal(p2.totalAssets, 262000000);
    assert.equal(p2.netFixedAssets, 49000000); // 68M - 19M
    assert.equal(p2.balanceDiff, 0);
    assert.equal(p2.isBalanced, true);
    assert.ok(p2.currentRatio !== null && p2.currentRatio > 4);
    assert.equal(Math.round((p2.debtRatioPercent + p2.equityToAssetsPercent) * 10) / 10, 100);
  });

  it('Pipeline 3 reconciles ALL 4 cross-statement checks to EXACT 0.00 when payroll rate is 0%', () => {
    const p1 = computePipeline1(SAMPLE_INCOME_LINES);
    const p2 = computePipeline2(SAMPLE_BALANCE_LINES);
    const p4Base = computePipeline4(SAMPLE_PAYROLL_EMPLOYEES, {
      ...DEFAULT_PAYROLL_SETTINGS,
      ratePercent: 0,
    });
    const p3 = computePipeline3(p1, p2, p4Base.grandTotals.monthlyTotal, SAMPLE_OPENING_ACCUM_DEPR);
    assert.equal(p3.checks.length, 4);
    assert.equal(p3.allMatched, true);
    assert.equal(p3.unmatchedCount, 0);
    for (const c of p3.checks) {
      assert.equal(c.diff, 0);
    }
  });
});

describe('Pipeline 4 payroll engine', () => {
  it('applies Rate_Cell dynamically, calculates clothingAllowance & horizontal==vertical parity, and zero anomalies', () => {
    const p4 = computePipeline4(SAMPLE_PAYROLL_EMPLOYEES, {
      ...DEFAULT_PAYROLL_SETTINGS,
      ratePercent: 12,
      clothingMonths: 4,
    });
    assert.equal(p4.grandTotals.employeeCount, 16);
    assert.equal(p4.branchGroups.length, 4);
    assert.equal(p4.auditIssues.length, 0);
    assert.equal(p4.grandTotals.hasRoundingVariance, false);
    assert.equal(Math.abs(p4.grandTotals.horizontalVerticalDiff) <= 0.01, true);
    assert.ok(p4.grandTotals.monthlyTotal > p4.grandTotals.baseMonthlyTotal);
    assert.equal(p4.grandTotals.annualTotal, Math.round(p4.grandTotals.monthlyTotal * 12 * 100) / 100);
  });

  it('applies custom dynamic columns scoped to a single branch accurately', () => {
    const p4 = computePipeline4(SAMPLE_PAYROLL_EMPLOYEES, {
      ...DEFAULT_PAYROLL_SETTINGS,
      ratePercent: 0,
      customColumns: [
        {
          id: 'telecom',
          label: 'بدل اتصالات',
          formula: '15000',
          branchFilter: 'الولاية الشمالية',
          includeInMonthly: true,
        },
      ],
    });
    // Northern state has 4 employees => 4 * 15,000 = 60,000
    assert.equal(p4.grandTotals.customTotals.telecom, 60000);
    const north = p4.branchGroups.find((g) => g.branch === 'الولاية الشمالية')!;
    const nile = p4.branchGroups.find((g) => g.branch === 'ولاية نهر النيل')!;
    assert.equal(north.totals.customTotals.telecom, 60000);
    assert.equal(nile.totals.customTotals.telecom, 0);
  });

  it('detects duplicate employee name, zero basic, and negative allowance anomalies', () => {
    const bad = [
      ...SAMPLE_PAYROLL_EMPLOYEES.slice(0, 1),
      { ...SAMPLE_PAYROLL_EMPLOYEES[0], id: 'dup-1', basic: 0, housing: -5000, grade: '' },
    ];
    const p4 = computePipeline4(bad, DEFAULT_PAYROLL_SETTINGS);
    assert.ok(p4.auditIssues.length >= 4);
  });
});

describe('Pipeline 5 comprehensive budget & analytical reports', () => {
  it('links Human Capital automatically and generates separate analytical reports for every table', () => {
    const p1 = computePipeline1(SAMPLE_INCOME_LINES);
    const p2 = computePipeline2(SAMPLE_BALANCE_LINES);
    const p4 = computePipeline4(SAMPLE_PAYROLL_EMPLOYEES, DEFAULT_PAYROLL_SETTINGS);
    const p5 = computePipeline5(p1, p2, p4, DEFAULT_BUDGET_SETTINGS, DEFAULT_PAYROLL_SETTINGS, '2027');

    const payrollLine = p5.expenseLines.find((l) => l.group === 'payroll')!;
    assert.equal(payrollLine.isLinkedFromPayroll, true);
    assert.equal(payrollLine.budget2027, p4.grandTotals.comprehensiveAnnualCost);

    // Expect: 1 total payroll + 4 branches + 1 human capital + 1 rev budget + 1 exp budget + 1 monthly returns + 1 balance sheet = 10 reports
    assert.equal(p5.reports.length, 10);
  });
});

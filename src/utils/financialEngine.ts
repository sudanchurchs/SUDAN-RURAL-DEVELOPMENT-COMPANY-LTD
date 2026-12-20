import {
  INCOME_CATEGORY_LABELS,
  type AnalyticalTableReport,
  type BalanceSheetLine,
  type BranchPayrollGroup,
  type BudgetGrowthSettings,
  type BudgetLineRow,
  type ComputedPayrollRow,
  type HumanCapitalRow,
  type IncomeCategory,
  type IncomeGroupedLine,
  type IncomeStatementLine,
  type PayrollAuditIssue,
  type PayrollEmployeeRaw,
  type PayrollSettings,
  type PayrollTotals,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline3Output,
  type Pipeline4Output,
  type Pipeline5Output,
  type ReconciliationCheckRow,
} from '../types/finance';
import { evaluateSafeFormula, FORMULA_ALIASES } from './formulaParser';

/** Rounds to 2 decimal places accurately */
export function round2(n: number): number {
  if (!Number.isFinite(n)) return 0;
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

/** Cleans any numeric cell string (strips commas, currency, Arabic/English spaces, converts parentheses to negative) */
export function cleanNumericCell(value: unknown): {
  num: number;
  wasBlank: boolean;
  wasCleaned: boolean;
  originalDisplay: string;
} {
  if (value === null || value === undefined || value === '') {
    return { num: 0, wasBlank: true, wasCleaned: false, originalDisplay: '' };
  }
  if (typeof value === 'number') {
    return {
      num: Number.isFinite(value) ? value : 0,
      wasBlank: false,
      wasCleaned: false,
      originalDisplay: String(value),
    };
  }
  const orig = String(value).trim();
  if (orig === '' || orig === '-' || orig === '—') {
    return { num: 0, wasBlank: true, wasCleaned: false, originalDisplay: orig };
  }

  // Convert Arabic-Indic digits to Latin digits
  const latin = orig.replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)));
  const isParenNeg = /^\(.*\)$/.test(latin);
  const stripped = latin
    .replace(/ج\.س/g, '')
    .replace(/SDG/gi, '')
    .replace(/[%٬,\s]/g, '')
    .replace(/٫/g, '.')
    .replace(/[()]/g, '');

  const parsed = Number(stripped);
  if (!Number.isFinite(parsed)) {
    return { num: 0, wasBlank: false, wasCleaned: false, originalDisplay: orig };
  }
  const finalVal = isParenNeg ? -Math.abs(parsed) : parsed;
  return {
    num: finalVal,
    wasBlank: false,
    wasCleaned: stripped !== latin || orig !== String(finalVal),
    originalDisplay: orig,
  };
}

function pctChange(curr: number, prev: number): number | null {
  if (!Number.isFinite(prev) || Math.abs(prev) < 0.0001) return null;
  return round2(((curr - prev) / Math.abs(prev)) * 100);
}

// =====================================================================
// Pipeline 1: Income Statement -> Central Bank Monthly Return
// =====================================================================
export function computePipeline1(
  lines: IncomeStatementLine[],
  originalSourceNetProfitOverride?: number
): Pipeline1Output {
  const sumCat = (cat: IncomeCategory, field: 'currentAmount' | 'previousAmount') =>
    round2(lines.filter((l) => l.category === cat).reduce((s, l) => s + (l[field] || 0), 0));

  const opRev = sumCat('operating_revenue', 'currentAmount');
  const invRev = sumCat('investment_revenue', 'currentAmount');
  const otherRev = sumCat('other_revenue', 'currentAmount');
  const totalOperatingAndInvestmentRev = round2(opRev + invRev);
  const totalRevenues = round2(totalOperatingAndInvestmentRev + otherRev);

  const directCosts = sumCat('direct_cost', 'currentAmount');
  // Gross profit = core operating & investment revenues - direct costs (while totalRevenues includes otherRev)
  const grossProfit = round2(totalOperatingAndInvestmentRev - directCosts);

  const payrollExpenses = sumCat('payroll_expense', 'currentAmount');
  const adminExpenses = sumCat('admin_expense', 'currentAmount');
  const depreciationExpenses = sumCat('depreciation', 'currentAmount');
  const provisionsExpenses = sumCat('provisions', 'currentAmount');
  const otherExpenses = sumCat('other_expense', 'currentAmount');
  const totalOpexAndAdmin = round2(
    payrollExpenses + adminExpenses + depreciationExpenses + provisionsExpenses + otherExpenses
  );

  // PBT = Gross Profit - Operating & Admin Expenses + Other Revenues
  const profitBeforeTax = round2(grossProfit - totalOpexAndAdmin + otherRev);
  const taxAndZakat = sumCat('tax_zakat', 'currentAmount');
  const netProfit = round2(profitBeforeTax - taxAndZakat);

  // Previous period totals for MoM%
  const prevOpRev = sumCat('operating_revenue', 'previousAmount');
  const prevInvRev = sumCat('investment_revenue', 'previousAmount');
  const prevOtherRev = sumCat('other_revenue', 'previousAmount');
  const prevTotalRev = round2(prevOpRev + prevInvRev + prevOtherRev);
  const prevDirect = sumCat('direct_cost', 'previousAmount');
  const prevOpex = round2(
    sumCat('payroll_expense', 'previousAmount') +
      sumCat('admin_expense', 'previousAmount') +
      sumCat('depreciation', 'previousAmount') +
      sumCat('provisions', 'previousAmount') +
      sumCat('other_expense', 'previousAmount')
  );
  const prevTax = sumCat('tax_zakat', 'previousAmount');
  const previousNetProfit = round2(prevOpRev + prevInvRev - prevDirect - prevOpex + prevOtherRev - prevTax);

  const catOrder: {
    cat: IncomeCategory;
    group: IncomeGroupedLine['group'];
  }[] = [
    { cat: 'operating_revenue', group: 'revenue' },
    { cat: 'investment_revenue', group: 'revenue' },
    { cat: 'other_revenue', group: 'other_revenue' },
    { cat: 'direct_cost', group: 'direct_cost' },
    { cat: 'payroll_expense', group: 'opex' },
    { cat: 'admin_expense', group: 'opex' },
    { cat: 'depreciation', group: 'opex' },
    { cat: 'provisions', group: 'opex' },
    { cat: 'other_expense', group: 'opex' },
    { cat: 'tax_zakat', group: 'tax_zakat' },
  ];

  const grouped: IncomeGroupedLine[] = catOrder.map(({ cat, group }) => {
    const items = lines.filter((l) => l.category === cat);
    const curr = round2(items.reduce((s, i) => s + (i.currentAmount || 0), 0));
    const prev = round2(items.reduce((s, i) => s + (i.previousAmount || 0), 0));
    return {
      category: cat,
      labelAr: INCOME_CATEGORY_LABELS[cat],
      group,
      currentAmount: curr,
      previousAmount: prev,
      verticalPercent: totalRevenues > 0 ? round2((curr / totalRevenues) * 100) : 0,
      momChangePercent: pctChange(curr, prev),
      items,
    };
  });

  const originalSourceNetProfit =
    typeof originalSourceNetProfitOverride === 'number' && Number.isFinite(originalSourceNetProfitOverride)
      ? round2(originalSourceNetProfitOverride)
      : netProfit;

  const reconciliationDiff = round2(netProfit - originalSourceNetProfit);

  return {
    lines,
    grouped,
    totalOperatingAndInvestmentRev,
    totalOtherRevenue: otherRev,
    totalRevenues,
    directCosts,
    grossProfit,
    payrollExpenses,
    adminExpenses,
    depreciationExpenses,
    provisionsExpenses,
    otherExpenses,
    totalOpexAndAdmin,
    profitBeforeTax,
    taxAndZakat,
    netProfit,
    previousTotalRevenues: prevTotalRev,
    previousNetProfit,
    revenueMomPercent: pctChange(totalRevenues, prevTotalRev),
    netProfitMomPercent: pctChange(netProfit, previousNetProfit),
    originalSourceNetProfit,
    reconciliationDiff,
    isReconciled: Math.abs(reconciliationDiff) < 0.01,
  };
}

// =====================================================================
// Pipeline 2: Balance Sheet -> Central Bank Financial Position
// =====================================================================
export function computePipeline2(lines: BalanceSheetLine[]): Pipeline2Output {
  const sum = (cat: BalanceSheetLine['category']) =>
    round2(lines.filter((l) => l.category === cat).reduce((s, l) => s + (l.amount || 0), 0));

  const cashAndBanks = sum('current_asset_cash');
  const centralBankBalances = sum('current_asset_cb');
  const receivables = sum('current_asset_receivables');
  const investments = sum('investment_asset');
  const totalCurrentAssets = round2(cashAndBanks + centralBankBalances + receivables + investments);

  const grossFixedAssets = sum('fixed_asset_gross');
  // Accumulated depreciation stored as positive magnitude in category
  const accumulatedDepreciation = Math.abs(sum('accumulated_depreciation'));
  const netFixedAssets = round2(grossFixedAssets - accumulatedDepreciation);
  const otherAssets = sum('other_asset');
  const totalAssets = round2(totalCurrentAssets + netFixedAssets + otherAssets);

  const currentLiabilities = sum('current_liability');
  const provisionsLiabilities = sum('provisions_liability');
  const longTermLiabilities = sum('long_term_liability');
  const otherLiabilities = sum('other_liability');
  const totalCurrentLiabilitiesBlock = round2(currentLiabilities + provisionsLiabilities);
  const totalLiabilities = round2(
    currentLiabilities + provisionsLiabilities + longTermLiabilities + otherLiabilities
  );

  const paidUpCapital = sum('capital');
  const reserves = sum('reserves');
  const retainedEarnings = sum('retained_earnings');
  const periodProfit = sum('period_profit');
  const totalEquity = round2(paidUpCapital + reserves + retainedEarnings + periodProfit);

  const totalLiabilitiesAndEquity = round2(totalLiabilities + totalEquity);
  const balanceDiff = round2(totalAssets - totalLiabilitiesAndEquity);

  return {
    lines,
    cashAndBanks,
    centralBankBalances,
    receivables,
    investments,
    totalCurrentAssets,
    grossFixedAssets,
    accumulatedDepreciation,
    netFixedAssets,
    otherAssets,
    totalAssets,
    currentLiabilities,
    provisionsLiabilities,
    longTermLiabilities,
    otherLiabilities,
    totalCurrentLiabilitiesBlock,
    totalLiabilities,
    paidUpCapital,
    reserves,
    retainedEarnings,
    periodProfit,
    totalEquity,
    totalLiabilitiesAndEquity,
    balanceDiff,
    isBalanced: Math.abs(balanceDiff) < 0.01,
    currentRatio:
      totalCurrentLiabilitiesBlock > 0
        ? round2(totalCurrentAssets / totalCurrentLiabilitiesBlock)
        : null,
    debtRatioPercent: totalAssets > 0 ? round2((totalLiabilities / totalAssets) * 100) : 0,
    equityToAssetsPercent: totalAssets > 0 ? round2((totalEquity / totalAssets) * 100) : 0,
  };
}

// =====================================================================
// Pipeline 3: Cross-Statement Reconciliation
// =====================================================================
export function computePipeline3(
  p1: Pipeline1Output,
  p2: Pipeline2Output,
  p4MonthlyPayrollTotal: number,
  openingAccumDepreciation?: number | null
): Pipeline3Output {
  const checks: ReconciliationCheckRow[] = [];

  // 1) Balance Sheet Equation Check
  checks.push({
    id: 'chk-bs-eq',
    name: 'معادلة التوازن المحاسبي (الميزانية)',
    sourceLabel: 'إجمالي الأصول',
    sourceValue: p2.totalAssets,
    targetLabel: 'إجمالي الخصوم وحقوق الملكية',
    targetValue: p2.totalLiabilitiesAndEquity,
    diff: p2.balanceDiff,
    isMatched: p2.isBalanced,
    note: p2.isBalanced
      ? 'المركز المالي متوازن بالكامل.'
      : 'يوجد فرق في التوازن يجب مراجعته قبل رفع الراجعة للبنك المركزي.',
  });

  // 2) Net Profit (IS) vs Period Profit (BS Equity)
  const profitDiff = round2(p1.netProfit - p2.periodProfit);
  checks.push({
    id: 'chk-net-profit',
    name: 'مطابقة صافي الربح / الخسارة بين القائمتين',
    sourceLabel: 'صافي الربح (قائمة الدخل)',
    sourceValue: p1.netProfit,
    targetLabel: 'أرباح/خسائر الفترة (حقوق الملكية)',
    targetValue: p2.periodProfit,
    diff: profitDiff,
    isMatched: Math.abs(profitDiff) < 0.01,
    note:
      Math.abs(profitDiff) < 0.01
        ? 'صافي الدخل مرحّل بدقة إلى حقوق الملكية.'
        : 'يجب ترحيل صافي ربح قائمة الدخل بالكامل لبند أرباح الفترة بالميزانية.',
  });

  // 3) Depreciation (IS) vs Δ Accumulated Depreciation (BS)
  if (typeof openingAccumDepreciation === 'number' && Number.isFinite(openingAccumDepreciation)) {
    const deltaAccum = round2(p2.accumulatedDepreciation - openingAccumDepreciation);
    const deprDiff = round2(p1.depreciationExpenses - deltaAccum);
    checks.push({
      id: 'chk-depreciation',
      name: 'مطابقة مصروف الإهلاك مع التغير في مجمع الإهلاك',
      sourceLabel: 'مصروف الإهلاك (قائمة الدخل)',
      sourceValue: p1.depreciationExpenses,
      targetLabel: 'التغير في مجمع الإهلاك (الميزانية)',
      targetValue: deltaAccum,
      diff: deprDiff,
      isMatched: Math.abs(deprDiff) < 0.01,
      note:
        Math.abs(deprDiff) < 0.01
          ? 'مصروف الإهلاك مطابق للزيادة في مجمع الإهلاك.'
          : 'يوجد فرق بين إهلاك الفترة والتغير في مجمع الإهلاك — تحقق من الاستبعادات.',
    });
  }

  // 4) Payroll Expense (IS) vs Pipeline 4 Monthly Payroll Total
  const payrollDiff = round2(p1.payrollExpenses - p4MonthlyPayrollTotal);
  checks.push({
    id: 'chk-payroll',
    name: 'مطابقة المرتبات والمزايا (قائمة الدخل ↔ جدول الرواتب)',
    sourceLabel: 'بند المرتبات (قائمة الدخل)',
    sourceValue: p1.payrollExpenses,
    targetLabel: 'جملة المرتب الشهري (جدول الرواتب)',
    targetValue: p4MonthlyPayrollTotal,
    diff: payrollDiff,
    isMatched: Math.abs(payrollDiff) < 0.01,
    note:
      Math.abs(payrollDiff) < 0.01
        ? 'إجمالي الرواتب مطابق تماماً لقائمة الدخل.'
        : 'يعكس الفرق أثر نسبة الزيادة المطبقة في مسار الرواتب أو تعديلات بدلات مخصصة.',
  });

  const matchedCount = checks.filter((c) => c.isMatched).length;
  return {
    checks,
    allMatched: matchedCount === checks.length,
    matchedCount,
    unmatchedCount: checks.length - matchedCount,
  };
}

// =====================================================================
// Pipeline 4: Payroll Engine (2024–2026 -> 2027 + Human Capital)
// =====================================================================
function sumPayrollRows(
  rows: ComputedPayrollRow[],
  customColIds: string[]
): PayrollTotals {
  const customTotals: Record<string, number> = {};
  for (const cid of customColIds) {
    customTotals[cid] = round2(rows.reduce((s, r) => s + (r.customValues[cid] || 0), 0));
  }

  const basic = round2(rows.reduce((s, r) => s + r.raw.basic, 0));
  const increment = round2(rows.reduce((s, r) => s + r.increment, 0));
  const basicAfterIncrement = round2(rows.reduce((s, r) => s + r.basicAfterIncrement, 0));
  const hospitality = round2(rows.reduce((s, r) => s + r.hospitality, 0));
  const housing = round2(rows.reduce((s, r) => s + r.housing, 0));
  const professional = round2(rows.reduce((s, r) => s + r.professional, 0));
  const mileage = round2(rows.reduce((s, r) => s + r.mileage, 0));
  const costOfLiving = round2(rows.reduce((s, r) => s + r.costOfLiving, 0));
  const expenses = round2(rows.reduce((s, r) => s + r.expenses, 0));
  const childrenAllowance = round2(rows.reduce((s, r) => s + r.childrenAllowance, 0));
  const familyAllowance = round2(rows.reduce((s, r) => s + r.familyAllowance, 0));
  const extraAllowances = round2(rows.reduce((s, r) => s + r.extraAllowances, 0));
  const customMonthlySum = round2(rows.reduce((s, r) => s + r.customTotalMonthly, 0));

  const verticalMonthlyTotal = round2(rows.reduce((s, r) => s + r.monthlyTotal, 0));
  const horizontalMonthlyTotal = round2(
    basicAfterIncrement +
      hospitality +
      housing +
      professional +
      mileage +
      costOfLiving +
      expenses +
      childrenAllowance +
      familyAllowance +
      extraAllowances +
      customMonthlySum
  );
  const horizontalVerticalDiff = round2(horizontalMonthlyTotal - verticalMonthlyTotal);

  const annualTotal = round2(rows.reduce((s, r) => s + r.annualTotal, 0));
  const clothingAllowance = round2(rows.reduce((s, r) => s + r.clothingAllowance, 0));
  const annualBonus = round2(rows.reduce((s, r) => s + r.annualBonus, 0));
  const comprehensiveAnnualCost = round2(
    rows.reduce((s, r) => s + r.comprehensiveAnnualCost, 0)
  );
  const baseMonthlyTotal = round2(rows.reduce((s, r) => s + r.baseMonthlyTotal, 0));

  return {
    employeeCount: rows.length,
    basic,
    increment,
    basicAfterIncrement,
    hospitality,
    housing,
    professional,
    mileage,
    costOfLiving,
    expenses,
    childrenAllowance,
    familyAllowance,
    extraAllowances,
    customTotals,
    monthlyTotal: verticalMonthlyTotal,
    annualTotal,
    clothingAllowance,
    annualBonus,
    comprehensiveAnnualCost,
    baseMonthlyTotal,
    horizontalVerticalDiff,
    hasRoundingVariance: Math.abs(horizontalVerticalDiff) > 0.01,
  };
}

export function computePipeline4(
  employees: PayrollEmployeeRaw[],
  settings: PayrollSettings
): Pipeline4Output {
  const rate = (settings.ratePercent || 0) / 100;
  const customColIds = settings.customColumns.map((c) => c.id);
  const auditIssues: PayrollAuditIssue[] = [];
  const seenNames = new Map<string, string>();

  const rows: ComputedPayrollRow[] = employees.map((emp, idx) => {
    const baseMonthlyTotal = round2(
      emp.basic +
        emp.hospitality +
        emp.housing +
        emp.professional +
        emp.mileage +
        emp.costOfLiving +
        emp.expenses +
        emp.childrenAllowance +
        emp.familyAllowance +
        emp.extraAllowances
    );

    // Anomaly detections
    const safeName = String(emp.name ?? '');
    const safeBranch = String(emp.branch ?? 'غير محدد');
    const safeGrade = String(emp.grade ?? '');
    const normName = safeName.trim().replace(/\s+/g, ' ');
    if (normName && seenNames.has(normName)) {
      auditIssues.push({
        id: `dup-${emp.id}`,
        severity: 'warning',
        branch: safeBranch,
        employeeName: safeName,
        issue: `اسم الموظف مكرر (مسجل أيضاً في فرع: ${seenNames.get(normName)}).`,
        suggestion: 'تحقق من عدم تكرار صرف المرتب لنفس الموظف.',
      });
    } else if (normName) {
      seenNames.set(normName, safeBranch);
    }

    if ((emp.basic || 0) <= 0) {
      auditIssues.push({
        id: `zero-basic-${emp.id}`,
        severity: 'error',
        branch: safeBranch,
        employeeName: safeName,
        issue: `المرتب الأساسي يساوي صفراً أو سالباً (${emp.basic}).`,
        suggestion: 'أدخل قيمة المرتب الأساسي الصحيحة قبل الاعتماد.',
      });
    }
    if (!safeGrade.trim()) {
      auditIssues.push({
        id: `miss-grade-${emp.id}`,
        severity: 'warning',
        branch: safeBranch,
        employeeName: safeName,
        issue: 'الدرجة الوظيفية مفقودة.',
        suggestion: 'حدد الدرجة الوظيفية لضمان صحة هيكل الأجور.',
      });
    }
    const negCheckFields: [string, number][] = [
      ['الضيافة', emp.hospitality],
      ['السكن', emp.housing],
      ['المهنية', emp.professional],
      ['الميل', emp.mileage],
      ['غلاء المعيشة', emp.costOfLiving],
      ['المصاريف', emp.expenses],
      ['علاوة الأطفال', emp.childrenAllowance],
      ['العلاوة العائلية', emp.familyAllowance],
      ['بدلات إضافية', emp.extraAllowances],
    ];
    for (const [fLabel, fVal] of negCheckFields) {
      if (fVal < 0) {
        auditIssues.push({
          id: `neg-${emp.id}-${fLabel}`,
          severity: 'error',
          branch: emp.branch,
          employeeName: emp.name,
          issue: `قيمة سالبة غير منطقية في بند «${fLabel}»: ${fVal}`,
          suggestion: 'صحح إشارة المبلغ إلى قيمة موجبة أو صفر.',
        });
      }
    }

    // Core dynamic formulas
    const increment = round2(emp.basic * rate);
    const basicAfterIncrement = round2(emp.basic + increment);
    const ratioFactor =
      emp.basic > 0 && settings.scaleLinkedAllowances
        ? basicAfterIncrement / emp.basic
        : 1;

    let hospitality = emp.hospitality;
    let housing = emp.housing;
    let professional = emp.professional;
    let costOfLiving = emp.costOfLiving;
    let expenses = emp.expenses;
    let mileage = emp.mileage;
    let childrenAllowance = emp.childrenAllowance;
    let familyAllowance = emp.familyAllowance;
    let extraAllowances = emp.extraAllowances;

    if (settings.applyScope === 'basic_and_linked') {
      // Scale percentage-linked allowances dynamically from basicAfterIncrement
      hospitality = round2(emp.hospitality * ratioFactor);
      housing = round2(emp.housing * ratioFactor);
      professional = round2(emp.professional * ratioFactor);
      costOfLiving = round2(emp.costOfLiving * ratioFactor);
      expenses = round2(emp.expenses * ratioFactor);
    } else {
      // Apply rate across total gross components uniformly
      const grossFactor = 1 + rate;
      hospitality = round2(emp.hospitality * grossFactor);
      housing = round2(emp.housing * grossFactor);
      professional = round2(emp.professional * grossFactor);
      costOfLiving = round2(emp.costOfLiving * grossFactor);
      expenses = round2(emp.expenses * grossFactor);
      mileage = round2(emp.mileage * grossFactor);
      childrenAllowance = round2(emp.childrenAllowance * grossFactor);
      familyAllowance = round2(emp.familyAllowance * grossFactor);
      extraAllowances = round2(emp.extraAllowances * grossFactor);
    }

    const baseMonthlyWithoutCustom = round2(
      basicAfterIncrement +
        hospitality +
        housing +
        professional +
        mileage +
        costOfLiving +
        expenses +
        childrenAllowance +
        familyAllowance +
        extraAllowances
    );

    // Evaluate custom dynamic columns (safe recursive-descent parser, no eval!)
    const vars: Record<string, number> = {
      basic: emp.basic,
      increment,
      basicAfterIncrement,
      hospitality,
      housing,
      professional,
      mileage,
      costOfLiving,
      expenses,
      childrenAllowance,
      familyAllowance,
      extraAllowances,
      monthlyTotal: baseMonthlyWithoutCustom,
      annualTotal: round2(baseMonthlyWithoutCustom * 12),
    };

    const evalVars: Record<string, number> = { ...vars };
    for (const [alias, target] of Object.entries(FORMULA_ALIASES)) {
      if (target in vars) evalVars[alias] = vars[target];
    }

    const customValues: Record<string, number> = {};
    let customTotalMonthly = 0;
    for (const col of settings.customColumns) {
      const branchMatch =
        !col.branchFilter ||
        col.branchFilter === 'all' ||
        safeBranch.includes(col.branchFilter) ||
        col.branchFilter.includes(safeBranch);
      if (!branchMatch) {
        customValues[col.id] = 0;
        continue;
      }
      let val = 0;
      if (col.formula === 'uploaded') {
        const rawUploaded = cleanNumericCell(emp.extraMeta?.[col.label]).num;
        val =
          settings.applyScope === 'total_gross'
            ? round2(rawUploaded * (1 + rate))
            : round2(rawUploaded);
      } else {
        val = round2(evaluateSafeFormula(col.formula, evalVars));
      }
      customValues[col.id] = val;
      if (col.includeInMonthly) {
        customTotalMonthly = round2(customTotalMonthly + val);
      }
    }

    const monthlyTotal = round2(baseMonthlyWithoutCustom + customTotalMonthly);
    const annualTotal = round2(monthlyTotal * 12);
    const clothingAllowance = round2(monthlyTotal * Math.max(0, settings.clothingMonths));
    const annualBonus = round2(emp.annualBonus || 0);
    const comprehensiveAnnualCost = round2(annualTotal + clothingAllowance + annualBonus);

    return {
      raw: emp,
      index: idx + 1,
      increment,
      basicAfterIncrement,
      hospitality,
      housing,
      professional,
      mileage,
      costOfLiving,
      expenses,
      childrenAllowance,
      familyAllowance,
      extraAllowances,
      customValues,
      customTotalMonthly,
      monthlyTotal,
      annualTotal,
      clothingAllowance,
      annualBonus,
      comprehensiveAnnualCost,
      baseMonthlyTotal,
    };
  });

  // Group by branch preserving insertion order
  const branchOrder: string[] = [];
  const branchMap = new Map<string, ComputedPayrollRow[]>();
  for (const r of rows) {
    const b = r.raw.branch || 'غير محدد';
    if (!branchMap.has(b)) {
      branchOrder.push(b);
      branchMap.set(b, []);
    }
    branchMap.get(b)!.push(r);
  }

  const branchGroups: BranchPayrollGroup[] = branchOrder.map((branch) => {
    const bRows = branchMap.get(branch)!;
    const totals = sumPayrollRows(bRows, customColIds);
    if (totals.hasRoundingVariance) {
      auditIssues.push({
        id: `var-${branch}`,
        severity: 'warning',
        branch,
        employeeName: 'إجمالي الفرع',
        issue: `فرق تقريب أفقي/عمودي قدره ${totals.horizontalVerticalDiff}`,
        suggestion: 'راجع تقريب الكسور العشرية في البدلات النسبية.',
      });
    }
    return { branch, rows: bRows, totals };
  });

  const grandTotals = sumPayrollRows(rows, customColIds);

  const humanCapitalTable: HumanCapitalRow[] = branchGroups.map((g) => ({
    branch: g.branch,
    employeeCount: g.totals.employeeCount,
    monthlyPayroll: g.totals.monthlyTotal,
    annualPayroll: g.totals.annualTotal,
    clothingAllowance: g.totals.clothingAllowance,
    annualBonus: g.totals.annualBonus,
    comprehensiveAnnualCost: g.totals.comprehensiveAnnualCost,
    sharePercent:
      grandTotals.comprehensiveAnnualCost > 0
        ? round2((g.totals.comprehensiveAnnualCost / grandTotals.comprehensiveAnnualCost) * 100)
        : 0,
  }));

  return {
    rows,
    branchGroups,
    grandTotals,
    humanCapitalTable,
    auditIssues,
  };
}

// =====================================================================
// Pipeline 5: Comprehensive 2027 Budget Plan + Analytical Reports
// =====================================================================
const fmtNum = (n: number) => Math.round(n).toLocaleString('en-US');

export function computePipeline5(
  p1: Pipeline1Output,
  p2: Pipeline2Output,
  p4: Pipeline4Output,
  budgetSettings: BudgetGrowthSettings,
  payrollSettings: PayrollSettings,
  targetYearLabel = '2027'
): Pipeline5Output {
  // Annualize monthly Income Statement actuals (×12) to build annual 2026 baseline -> 2027 budget
  const actual2026OpRev = round2(
    p1.grouped
      .filter((g) => g.category === 'operating_revenue')
      .reduce((s, g) => s + g.currentAmount, 0) * 12
  );
  const actual2026InvRev = round2(
    p1.grouped
      .filter((g) => g.category === 'investment_revenue')
      .reduce((s, g) => s + g.currentAmount, 0) * 12
  );
  const actual2026OtherRev = round2(p1.totalOtherRevenue * 12);

  const revFactor = 1 + budgetSettings.revenueGrowthPercent / 100;

  const rawRevLines = [
    { id: 'br-op', label: 'إيرادات النشاط والعمليات التشغيلية', a26: actual2026OpRev, b27: round2(actual2026OpRev * revFactor) },
    { id: 'br-inv', label: 'إيرادات التمويل والاستثمار', a26: actual2026InvRev, b27: round2(actual2026InvRev * revFactor) },
    { id: 'br-oth', label: 'إيرادات أخرى متنوعة', a26: actual2026OtherRev, b27: round2(actual2026OtherRev * revFactor) },
  ];
  const totalRevenue2026 = round2(rawRevLines.reduce((s, l) => s + l.a26, 0));
  const totalRevenue2027 = round2(rawRevLines.reduce((s, l) => s + l.b27, 0));

  const revenueLines: BudgetLineRow[] = rawRevLines.map((l) => ({
    id: l.id,
    label: l.label,
    group: 'revenue',
    actual2026: l.a26,
    budget2027: l.b27,
    variance: round2(l.b27 - l.a26),
    changePercent: pctChange(l.b27, l.a26),
    weightPercent: totalRevenue2027 > 0 ? round2((l.b27 / totalRevenue2027) * 100) : 0,
  }));

  // Expenses: link Payroll line directly to Pipeline 4 comprehensive annual cost!
  const a26Direct = round2(p1.directCosts * 12);
  const a26Payroll = round2(p4.grandTotals.baseMonthlyTotal * 12);
  const a26Admin = round2(p1.adminExpenses * 12);
  const a26Depr = round2(p1.depreciationExpenses * 12);
  const a26Prov = round2(p1.provisionsExpenses * 12);
  const a26OtherExp = round2(p1.otherExpenses * 12);

  const humanCapitalAnnualCost2027 = p4.grandTotals.comprehensiveAnnualCost;

  const b27Payroll = budgetSettings.linkPayrollToPipeline4
    ? humanCapitalAnnualCost2027
    : round2(a26Payroll * (1 + payrollSettings.ratePercent / 100));

  const rawExpLines: {
    id: string;
    label: string;
    group: BudgetLineRow['group'];
    a26: number;
    b27: number;
    isLinked?: boolean;
  }[] = [
    {
      id: 'be-direct',
      label: 'تكلفة الإيرادات والمصروفات المباشرة',
      group: 'direct_cost',
      a26: a26Direct,
      b27: round2(a26Direct * (1 + budgetSettings.directCostGrowthPercent / 100)),
    },
    {
      id: 'be-payroll',
      label: 'مصروفات العنصر البشري والمرتبات (مربوط بالمسار 4)',
      group: 'payroll',
      a26: a26Payroll,
      b27: b27Payroll,
      isLinked: budgetSettings.linkPayrollToPipeline4,
    },
    {
      id: 'be-admin',
      label: 'المصروفات الإدارية والعمومية',
      group: 'opex',
      a26: a26Admin,
      b27: round2(a26Admin * (1 + budgetSettings.adminExpenseGrowthPercent / 100)),
    },
    {
      id: 'be-depr',
      label: 'مصروفات الإهلاك والاستهلاك',
      group: 'opex',
      a26: a26Depr,
      b27: round2(a26Depr * (1 + budgetSettings.depreciationGrowthPercent / 100)),
    },
    {
      id: 'be-prov',
      label: 'المخصصات والمخاطر',
      group: 'opex',
      a26: a26Prov,
      b27: round2(a26Prov * (1 + budgetSettings.provisionsGrowthPercent / 100)),
    },
    {
      id: 'be-other',
      label: 'مصروفات تشغيلية أخرى',
      group: 'opex',
      a26: a26OtherExp,
      b27: round2(a26OtherExp * (1 + budgetSettings.otherExpenseGrowthPercent / 100)),
    },
  ];

  const totalExpense2026 = round2(rawExpLines.reduce((s, l) => s + l.a26, 0));
  const totalExpense2027 = round2(rawExpLines.reduce((s, l) => s + l.b27, 0));

  const expenseLines: BudgetLineRow[] = rawExpLines.map((l) => ({
    id: l.id,
    label: l.label,
    group: l.group,
    actual2026: l.a26,
    budget2027: l.b27,
    variance: round2(l.b27 - l.a26),
    changePercent: pctChange(l.b27, l.a26),
    weightPercent: totalExpense2027 > 0 ? round2((l.b27 / totalExpense2027) * 100) : 0,
    isLinkedFromPayroll: l.isLinked,
  }));

  const capexLine: BudgetLineRow = {
    id: 'b-capex',
    label: 'النفقات الرأسمالية والاستثمارية التقديرية',
    group: 'capex',
    actual2026: 0,
    budget2027: budgetSettings.capexBudget2027,
    variance: budgetSettings.capexBudget2027,
    changePercent: null,
    weightPercent: 100,
  };

  const profitBeforeTax2026 = round2(totalRevenue2026 - totalExpense2026);
  const profitBeforeTax2027 = round2(totalRevenue2027 - totalExpense2027);
  const taxZakat2027 =
    profitBeforeTax2027 > 0
      ? round2(profitBeforeTax2027 * (budgetSettings.taxZakatRatePercent / 100))
      : 0;
  const netProfit2026 = round2(profitBeforeTax2026 - p1.taxAndZakat * 12);
  const netProfit2027 = round2(profitBeforeTax2027 - taxZakat2027);

  // =====================================================================
  // Separate Arabic Analytical Reports (ONLY for sections with real data)
  // =====================================================================
  const reports: AnalyticalTableReport[] = [];
  const yearDisplay = targetYearLabel.trim() || 'المستهدفة';
  const hasIncome = p1.lines.length > 0;
  const hasBalance = p2.lines.length > 0;
  const hasPayroll = p4.grandTotals.employeeCount > 0;

  if (hasPayroll) {
    // 1) Total Payroll Report
    const topBranch = [...p4.humanCapitalTable].sort(
      (a, b) => b.comprehensiveAnnualCost - a.comprehensiveAnnualCost
    )[0];
    const payrollGrowthVsBase = pctChange(
      p4.grandTotals.monthlyTotal,
      p4.grandTotals.baseMonthlyTotal
    );
    reports.push({
      id: 'rep-payroll-total',
      tableTitle: `التقرير التحليلي لجدول المرتبات الكلي (${yearDisplay})`,
      scope: 'payroll_total',
      kpis: [
        { label: 'عدد الموظفين', value: `${p4.grandTotals.employeeCount} موظف` },
        { label: 'الإجمالي الشهري', value: `${fmtNum(p4.grandTotals.monthlyTotal)} ج.س` },
        { label: 'التكلفة السنوية الشاملة', value: `${fmtNum(p4.grandTotals.comprehensiveAnnualCost)} ج.س` },
        { label: 'أثر نسبة التعديل', value: `${payrollSettings.ratePercent}%` },
      ],
      narrative: `تبلغ فاتورة المرتبات الشهرية المحدثة للشركة ${fmtNum(p4.grandTotals.monthlyTotal)} ج.س بإجمالي سنوي شامل قدره ${fmtNum(p4.grandTotals.comprehensiveAnnualCost)} ج.س (شاملاً بدل اللبس بمعدل ${payrollSettings.clothingMonths} شهور والمكافآت السنوية). أدت نسبة التعديل المرنة المطبقة (${payrollSettings.ratePercent}%) إلى تغير فعلي قدره ${payrollGrowthVsBase ?? 0}% في إجمالي المرتب الشهري مقارنة بأساس الموظفين قبل الزيادة.`,
      topDrivers: topBranch
        ? [
            `أعلى فرع تكلفة: ${topBranch.branch} بنسبة ${topBranch.sharePercent}% من إجمالي التكلفة السنوية الشاملة.`,
            `إجمالي بدل اللبس السنوي: ${fmtNum(p4.grandTotals.clothingAllowance)} ج.س.`,
            `إجمالي البدلات النسبية (السكن + الضيافة + المهنية + غلاء المعيشة): ${fmtNum(p4.grandTotals.housing + p4.grandTotals.hospitality + p4.grandTotals.professional + p4.grandTotals.costOfLiving)} ج.س شهرياً.`,
          ]
        : [],
      auditNotesAndRecommendations: [
        p4.auditIssues.length === 0
          ? 'نتيجة التدقيق الآلي: لا توجد أسماء مكررة أو مرتبات أساسية صفرية أو قيم سالبة شاذة.'
          : `رُصدت ${p4.auditIssues.length} ملاحظة تدقيق في بيانات الموظفين يرجى مراجعتها في المسار الرابع.`,
        `فحص التطابق الأفقي والعمودي: فرق التقريب = ${p4.grandTotals.horizontalVerticalDiff} ج.س.`,
      ],
    });

    // 2) Separate report per branch
    for (const bg of p4.branchGroups) {
      const topEmp = [...bg.rows].sort((a, b) => b.monthlyTotal - a.monthlyTotal)[0];
      const brGrowth = pctChange(bg.totals.monthlyTotal, bg.totals.baseMonthlyTotal);
      const share =
        p4.grandTotals.comprehensiveAnnualCost > 0
          ? round2((bg.totals.comprehensiveAnnualCost / p4.grandTotals.comprehensiveAnnualCost) * 100)
          : 0;
      reports.push({
        id: `rep-branch-${bg.branch}`,
        tableTitle: `التقرير التحليلي لفرع ${bg.branch} (${yearDisplay})`,
        scope: 'branch',
        kpis: [
          { label: 'عدد الموظفين', value: `${bg.totals.employeeCount} موظف` },
          { label: 'الإجمالي الشهري', value: `${fmtNum(bg.totals.monthlyTotal)} ج.س` },
          { label: 'التكلفة السنوية الشاملة', value: `${fmtNum(bg.totals.comprehensiveAnnualCost)} ج.س` },
          { label: 'النمو عن الأساس', value: `${brGrowth ?? 0}%` },
        ],
        narrative: `يضم فرع «${bg.branch}» عدد ${bg.totals.employeeCount} موظفاً بإجمالي مرتبات شهرية ${fmtNum(bg.totals.monthlyTotal)} ج.س وبدل لبس سنوي ${fmtNum(bg.totals.clothingAllowance)} ج.س، ما يمثل ${share}% من إجمالي تكلفة العنصر البشري للشركة.`,
        topDrivers: topEmp
          ? [
              `أعلى تكلفة موظف بالفرع: ${topEmp.raw.name} (${topEmp.raw.grade}) بمرتب شهري ${fmtNum(topEmp.monthlyTotal)} ج.س.`,
              `متوسط المرتب الشهري للموظف بالفرع: ${fmtNum(bg.totals.monthlyTotal / Math.max(1, bg.totals.employeeCount))} ج.س.`,
            ]
          : [],
        auditNotesAndRecommendations: [
          bg.totals.hasRoundingVariance
            ? `تنبيه: يوجد فرق تقريب قدره ${bg.totals.horizontalVerticalDiff} ج.س.`
            : 'فحص التطابق الأفقي والعمودي للفرع: مطابق 100%.',
          'يُنصح بمراجعة كفاءة البدلات الميدانية وربط الزيادة بمستهدفات التحصيل والتمويل للفرع.',
        ],
      });
    }

    // 3) Human Capital Report
    reports.push({
      id: 'rep-human-capital',
      tableTitle: `التقرير التحليلي لجدول العنصر البشري (${yearDisplay})`,
      scope: 'human_capital',
      kpis: [
        { label: 'عدد الفروع', value: `${p4.humanCapitalTable.length} فروع` },
        { label: 'إجمالي الرواتب (12 شهر)', value: `${fmtNum(p4.grandTotals.annualTotal)} ج.س` },
        { label: 'بدل اللبس والمكافآت', value: `${fmtNum(p4.grandTotals.clothingAllowance + p4.grandTotals.annualBonus)} ج.س` },
        { label: 'الوزن من موازنة المصروفات', value: `${totalExpense2027 > 0 ? round2((b27Payroll / totalExpense2027) * 100) : 0}%` },
      ],
      narrative: `تم ترحيل جدول العنصر البشري تلقائياً من المسار الرابع ليعكس كامل تكلفة الموظفين البالغة ${fmtNum(humanCapitalAnnualCost2027)} ج.س سنوياً. يضمن هذا الربط الآلي عدم حدوث أي تضارب بين جداول المرتبات وموازنة المصروفات الشاملة لعام ${yearDisplay}.`,
      topDrivers: p4.humanCapitalTable.map(
        (hc) => `${hc.branch}: ${fmtNum(hc.comprehensiveAnnualCost)} ج.س (${hc.sharePercent}%)`
      ),
      auditNotesAndRecommendations: [
        budgetSettings.linkPayrollToPipeline4
          ? 'الربط الآلي مفعل: أي تعديل على نسبة الزيادة أو موظفي المسار الرابع ينعكس لحظياً في الموازنة.'
          : 'الربط الآلي متوقف حالياً؛ يُوصى بتفعيله لضمان تطابق الموازنة.',
      ],
    });
  }

  // 4) Revenue Budget Report
  if (hasIncome && (totalRevenue2026 !== 0 || totalRevenue2027 !== 0)) {
    const topRev = [...revenueLines].sort((a, b) => b.budget2027 - a.budget2027)[0];
    reports.push({
      id: 'rep-revenue-budget',
      tableTitle: `التقرير التحليلي لموازنة الإيرادات (${yearDisplay})`,
      scope: 'revenue_budget',
      kpis: [
        { label: 'الأساس السنوي الفعلي', value: `${fmtNum(totalRevenue2026)} ج.س` },
        { label: `المقدر ${yearDisplay}`, value: `${fmtNum(totalRevenue2027)} ج.س` },
        { label: 'مقدار التغير', value: `${fmtNum(totalRevenue2027 - totalRevenue2026)} ج.س` },
        { label: 'نسبة النمو المستهدفة', value: `${budgetSettings.revenueGrowthPercent}%` },
      ],
      narrative: `تستهدف موازنة الإيرادات لعام ${yearDisplay} تحقيق ${fmtNum(totalRevenue2027)} ج.س بنمو قدره ${budgetSettings.revenueGrowthPercent}% عن الأساس السنوي الفعلي، بزيادة مطلقة تبلغ ${fmtNum(totalRevenue2027 - totalRevenue2026)} ج.س لدعم التوسع في التمويل الريفي وامتصاص نمو تكاليف التشغيل.`,
      topDrivers: topRev
        ? [
            `المصدر الأعلى للإيرادات: ${topRev.label} بقيمة ${fmtNum(topRev.budget2027)} ج.س (${topRev.weightPercent}% من إجمالي الإيرادات).`,
          ]
        : [],
      auditNotesAndRecommendations: [
        'متابعة تحقق الإيرادات شهرياً عبر المسار الأول ومقارنة الانحرافات عن المستهدف.',
      ],
    });
  }

  // 5) Expense Budget Report
  if ((hasIncome || hasPayroll) && (totalExpense2026 !== 0 || totalExpense2027 !== 0 || budgetSettings.capexBudget2027 !== 0)) {
    const topExp = [...expenseLines].sort((a, b) => b.budget2027 - a.budget2027)[0];
    reports.push({
      id: 'rep-expense-budget',
      tableTitle: `التقرير التحليلي لموازنة المصروفات (${yearDisplay})`,
      scope: 'expense_budget',
      kpis: [
        { label: 'الأساس السنوي الفعلي', value: `${fmtNum(totalExpense2026)} ج.س` },
        { label: `المقدر ${yearDisplay}`, value: `${fmtNum(totalExpense2027)} ج.س` },
        { label: 'صافي الربح المتوقع', value: `${fmtNum(netProfit2027)} ج.س` },
        { label: 'النفقات الرأسمالية', value: `${fmtNum(budgetSettings.capexBudget2027)} ج.س` },
      ],
      narrative: `يُقدَّر إجمالي المصروفات التشغيلية والإدارية والمرتبات لعام ${yearDisplay} بنحو ${fmtNum(totalExpense2027)} ج.س مقارنة بـ ${fmtNum(totalExpense2026)} ج.س في الأساس السنوي، ليحقق صافي ربح تقديري بعد الضرائب والزكاة قدره ${fmtNum(netProfit2027)} ج.س.`,
      topDrivers: topExp
        ? [
            `أعلى بند مصروف: ${topExp.label} بقيمة ${fmtNum(topExp.budget2027)} ج.س (${topExp.weightPercent}% من المصروفات).`,
          ]
        : [],
      auditNotesAndRecommendations: [
        netProfit2027 >= 0
          ? 'الموازنة تحقق فائضاً تشغيلياً موجباً يغطي التكاليف والمخصصات المستهدفة.'
          : 'تحذير: الموازنة تُظهر عجزاً متوقعاً — يُنصح برفع مستهدفات الإيرادات أو ترشيد المصروفات الإدارية.',
      ],
    });
  }

  // 6) Monthly Returns Report
  if (hasIncome) {
    reports.push({
      id: 'rep-monthly-returns',
      tableTitle: 'التقرير التحليلي للرواجع الشهرية (قائمة الدخل)',
      scope: 'monthly_returns',
      kpis: [
        { label: 'إجمالي الإيرادات الشهرية', value: `${fmtNum(p1.totalRevenues)} ج.س` },
        { label: 'مجمل الربح التشغيلي', value: `${fmtNum(p1.grossProfit)} ج.س` },
        { label: 'صافي الربح النهائي', value: `${fmtNum(p1.netProfit)} ج.س` },
        { label: 'حالة المطابقة', value: p1.isReconciled ? 'مطابق (0.00)' : `فرق ${p1.reconciliationDiff}` },
      ],
      narrative: `تعكس الراجعة الشهرية للبنك المركزي إجمالي إيرادات قدره ${fmtNum(p1.totalRevenues)} ج.س (${p1.revenueMomPercent ?? 0}% عن الشهر السابق) وصافي ربح بعد الضرائب والزكاة قدره ${fmtNum(p1.netProfit)} ج.س.`,
      topDrivers: [
        `تمثل مصروفات العاملين ${p1.totalRevenues > 0 ? round2((p1.payrollExpenses / p1.totalRevenues) * 100) : 0}% من إجمالي الإيرادات.`,
      ],
      auditNotesAndRecommendations: [
        p1.isReconciled
          ? 'التحويل مطابق تماماً مع صافي الدخل في الملف الأصلي.'
          : 'يجب التحقق من تصنيف البنود لإزالة فرق التحويل.',
      ],
    });
  }

  // 7) Balance Sheet Report
  if (hasBalance) {
    reports.push({
      id: 'rep-balance-sheet',
      tableTitle: 'التقرير التحليلي لقائمة المركز المالي',
      scope: 'balance_sheet',
      kpis: [
        { label: 'إجمالي الأصول', value: `${fmtNum(p2.totalAssets)} ج.س` },
        { label: 'إجمالي الخصوم', value: `${fmtNum(p2.totalLiabilities)} ج.س` },
        { label: 'نسبة التداول', value: p2.currentRatio !== null ? `${p2.currentRatio}x` : '—' },
        { label: 'نسبة المديونية', value: `${p2.debtRatioPercent}%` },
      ],
      narrative: `تبلغ أصول الشركة ${fmtNum(p2.totalAssets)} ج.س مقابل التزامات ${fmtNum(p2.totalLiabilities)} ج.س وحقوق ملكية ${fmtNum(p2.totalEquity)} ج.س. ${p2.isBalanced ? 'القائمة متوازنة بالكامل.' : `تنبيه: يوجد عدم توازن قدره ${fmtNum(p2.balanceDiff)} ج.س.`}`,
      topDrivers: [
        `نسبة حقوق الملكية إلى الأصول: ${p2.equityToAssetsPercent}%.`,
        `صافي الأصول الثابتة بعد مجمع الإهلاك: ${fmtNum(p2.netFixedAssets)} ج.س.`,
      ],
      auditNotesAndRecommendations: [
        p2.currentRatio !== null && p2.currentRatio >= 1.2
          ? 'مؤشر السيولة (نسبة التداول) ضمن النطاق الآمن.'
          : 'يُوصى بتعزيز الأصول السائلة لتحسين نسبة التداول.',
      ],
    });
  }

  return {
    revenueLines,
    expenseLines,
    capexLine,
    totalRevenue2026,
    totalRevenue2027,
    totalExpense2026,
    totalExpense2027,
    profitBeforeTax2026,
    profitBeforeTax2027,
    taxZakat2027,
    netProfit2026,
    netProfit2027,
    humanCapitalAnnualCost2027,
    reports,
  };
}

import ExcelJS from 'exceljs';
import {
  BALANCE_CATEGORY_LABELS,
  COMPANY_INFO,
  type AnalyticalTableReport,
  type BudgetGrowthSettings,
  type PayrollSettings,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline3Output,
  type Pipeline4Output,
  type Pipeline5Output,
} from '../types/finance';
import {
  buildBalanceWorkbookFromTemplate,
  buildIncomeWorkbookFromTemplate,
  buildPayrollWorkbookFromTemplate,
} from './templateEngine';

const NAVY = 'FF0B1F3A';
const GOLD = 'FFC89B3C';
const GOLD_LIGHT = 'FFF8F0DC';
const ZEBRA = 'FFF8FAFC';
const TOTAL_BG = 'FFE2E8F0';
const EMERALD_BG = 'FFECFDF5';
const EMERALD_TXT = 'FF047857';
const RED_BG = 'FFFEF2F2';
const RED_TXT = 'FFDC2626';
const NUM_FMT = '#,##0.00';

async function fetchLogoBuffer(): Promise<ArrayBuffer | null> {
  try {
    const res = await fetch(COMPANY_INFO.logoPath);
    if (!res.ok) return null;
    const ct = (res.headers.get('content-type') || '').toLowerCase();
    if (ct && !ct.startsWith('image/')) return null;
    const buf = await res.arrayBuffer();
    if (buf.byteLength < 4) return null;
    // Verify JPEG magic bytes (0xFF 0xD8) so HTML fallback bytes can never corrupt the .xlsx archive
    const bytes = new Uint8Array(buf);
    if (bytes[0] !== 0xff || bytes[1] !== 0xd8) return null;
    return buf;
  } catch {
    return null;
  }
}

function safeFilePart(raw: string, fallback: string): string {
  const cleaned = String(raw ?? '')
    .replace(/[\\/?*[\]:<>|"'\u0000-\u001f]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_|_$/g, '')
    .slice(0, 60);
  return cleaned || fallback;
}

function applyPrintPageSetup(
  ws: ExcelJS.Worksheet,
  orientation: 'portrait' | 'landscape' = 'landscape'
) {
  ws.pageSetup = {
    paperSize: 9, // A4
    orientation,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    horizontalCentered: true,
    margins: {
      left: 0.3,
      right: 0.3,
      top: 0.4,
      bottom: 0.4,
      header: 0.2,
      footer: 0.2,
    },
  };
}

function downloadWorkbook(buffer: ExcelJS.Buffer, filename: string) {
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.rel = 'noopener';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  // Delay revoke so Android Chrome / iOS Safari finish reading the Blob before cleanup
  window.setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function thinBorder(cell: ExcelJS.Cell) {
  cell.border = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };
}

function doubleTotalBorder(cell: ExcelJS.Cell) {
  cell.border = {
    top: { style: 'thin', color: { argb: NAVY } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'double', color: { argb: NAVY } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };
}

function applyCorporateBanner(
  ws: ExcelJS.Worksheet,
  logoId: number | null,
  title: string,
  subtitle: string,
  colCount: number,
  freezeAtRow = 5
) {
  ws.views = [
    {
      rightToLeft: true,
      showGridLines: true,
      state: 'frozen',
      ySplit: freezeAtRow,
    },
  ];
  const lastCol = Math.max(4, colCount);
  const endLetter = ws.getColumn(lastCol).letter;

  ws.mergeCells('A1:A2');
  ws.getCell('A1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
  thinBorder(ws.getCell('A1'));

  ws.mergeCells(`B1:${endLetter}1`);
  const c1 = ws.getCell('B1');
  c1.value = COMPANY_INFO.nameAr;
  c1.font = { name: 'Cairo', size: 14, bold: true, color: { argb: 'FFFFFFFF' } };
  c1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
  c1.alignment = { horizontal: 'right', vertical: 'middle' };

  ws.mergeCells(`B2:${endLetter}2`);
  const c2 = ws.getCell('B2');
  c2.value = `${title} · ${subtitle}`;
  c2.font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
  c2.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GOLD_LIGHT } };
  c2.alignment = { horizontal: 'right', vertical: 'middle' };

  ws.getRow(1).height = 28;
  ws.getRow(2).height = 22;
  ws.getRow(3).height = 5;
  for (let i = 1; i <= lastCol; i++) {
    ws.getCell(3, i).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GOLD } };
  }

  if (logoId !== null) {
    ws.addImage(logoId, { tl: { col: 0.05, row: 0.06 }, ext: { width: 46, height: 46 } });
  }
  applyPrintPageSetup(ws, colCount >= 6 ? 'landscape' : 'portrait');
}

function styleTableHeader(ws: ExcelJS.Worksheet, rowNum: number, headers: string[]) {
  headers.forEach((h, i) => {
    const c = ws.getCell(rowNum, i + 1);
    c.value = h;
    c.font = { name: 'Cairo', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    thinBorder(c);
  });
  ws.getRow(rowNum).height = 28;
}

// ---------------------------------------------------------------------
// Sheet builders (reused across single & combined workbook exports)
// ---------------------------------------------------------------------
function buildIncomeReturnSheet(
  wb: ExcelJS.Workbook,
  logoId: number | null,
  p1: Pipeline1Output,
  periodLabel: string
) {
  const ws = wb.addWorksheet('راجعة_الإيرادات_والمصروفات');
  applyCorporateBanner(
    ws,
    logoId,
    'الرواجع الشهرية للبنك المركزي — قائمة الدخل (الإيرادات والمصروفات)',
    `الفترة: ${periodLabel}`,
    5,
    5
  );
  ws.columns = [{ width: 38 }, { width: 20 }, { width: 20 }, { width: 16 }, { width: 16 }];
  styleTableHeader(ws, 5, ['البند المحاسبي', 'الشهر الحالي', 'الشهر السابق', 'التحليل الرأسي %', 'التغير الشهري %']);

  const catRowMap: Record<string, number> = {};
  let r = 6;
  p1.grouped.forEach((g, idx) => {
    catRowMap[g.category] = r;
    const row = ws.getRow(r);
    row.getCell(1).value = g.labelAr;
    row.getCell(2).value = g.currentAmount;
    row.getCell(3).value = g.previousAmount;
    // Live Excel formula for vertical analysis % and MoM change %
    row.getCell(4).value = { formula: `IF($B$16>0,ROUND((B${r}/$B$16)*100,2),0)`, result: g.verticalPercent };
    row.getCell(5).value = {
      formula: `IF(C${r}<>0,ROUND(((B${r}-C${r})/ABS(C${r}))*100,2),0)`,
      result: g.momChangePercent ?? 0,
    };
    row.getCell(2).numFmt = NUM_FMT;
    row.getCell(3).numFmt = NUM_FMT;
    row.getCell(4).numFmt = '0.00"%"';
    row.getCell(5).numFmt = '0.00"%"';
    for (let c = 1; c <= 5; c++) {
      if (idx % 2 === 1) {
        row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      }
      thinBorder(row.getCell(c));
    }
    r++;
  });

  // Live Excel Summary Totals
  const summaryRows: { label: string; formulaB: string; resB: number; formulaC: string; resC: number; highlight?: string }[] = [
    {
      label: 'إجمالي الإيرادات',
      formulaB: `B${catRowMap.operating_revenue}+B${catRowMap.investment_revenue}+B${catRowMap.other_revenue}`,
      resB: p1.totalRevenues,
      formulaC: `C${catRowMap.operating_revenue}+C${catRowMap.investment_revenue}+C${catRowMap.other_revenue}`,
      resC: p1.previousTotalRevenues,
      highlight: GOLD_LIGHT,
    },
    {
      label: 'مجمل الربح / الدخل التشغيلي',
      formulaB: `B${catRowMap.operating_revenue}+B${catRowMap.investment_revenue}-B${catRowMap.direct_cost}`,
      resB: p1.grossProfit,
      formulaC: `C${catRowMap.operating_revenue}+C${catRowMap.investment_revenue}-C${catRowMap.direct_cost}`,
      resC: 0,
    },
    {
      label: 'إجمالي المصروفات التشغيلية والإدارية',
      formulaB: `SUM(B${catRowMap.payroll_expense}:B${catRowMap.other_expense})`,
      resB: p1.totalOpexAndAdmin,
      formulaC: `SUM(C${catRowMap.payroll_expense}:C${catRowMap.other_expense})`,
      resC: 0,
    },
    {
      label: 'صافي الربح قبل الضرائب والزكاة',
      formulaB: `B17-B18+B${catRowMap.other_revenue}`,
      resB: p1.profitBeforeTax,
      formulaC: `C17-C18+C${catRowMap.other_revenue}`,
      resC: 0,
    },
    {
      label: 'صافي الربح (أو الخسارة) النهائي',
      formulaB: `B19-B${catRowMap.tax_zakat}`,
      resB: p1.netProfit,
      formulaC: `C19-C${catRowMap.tax_zakat}`,
      resC: p1.previousNetProfit,
      highlight: EMERALD_BG,
    },
    {
      label: 'فحص مطابقة التحويل (الناتج - الأصلي = 0)',
      formulaB: `ROUND(B20-(${p1.originalSourceNetProfit}),2)`,
      resB: p1.reconciliationDiff,
      formulaC: '',
      resC: 0,
      highlight: p1.isReconciled ? EMERALD_BG : RED_BG,
    },
  ];

  summaryRows.forEach((sr) => {
    const row = ws.getRow(r);
    row.getCell(1).value = sr.label;
    row.getCell(1).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    row.getCell(2).value = { formula: sr.formulaB, result: sr.resB };
    row.getCell(2).numFmt = NUM_FMT;
    row.getCell(2).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    if (sr.formulaC) {
      row.getCell(3).value = { formula: sr.formulaC, result: sr.resC };
      row.getCell(3).numFmt = NUM_FMT;
    }
    for (let c = 1; c <= 5; c++) {
      row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: sr.highlight ?? TOTAL_BG } };
      doubleTotalBorder(row.getCell(c));
    }
    r++;
  });

  // Return net profit cell reference (row 20, col B)
  return { sheetName: ws.name, netProfitRef: `'${ws.name}'!B20`, deprRef: `'${ws.name}'!B${catRowMap.depreciation}`, payrollRef: `'${ws.name}'!B${catRowMap.payroll_expense}` };
}

function buildBalanceReturnSheet(
  wb: ExcelJS.Workbook,
  logoId: number | null,
  p2: Pipeline2Output,
  periodLabel: string
) {
  const ws = wb.addWorksheet('راجعة_المركز_المالي');
  applyCorporateBanner(
    ws,
    logoId,
    'الرواجع الشهرية للبنك المركزي — المركز المالي (الميزانية العمومية)',
    `الفترة: ${periodLabel}`,
    4,
    5
  );
  ws.columns = [{ width: 42 }, { width: 22 }, { width: 16 }, { width: 24 }];
  styleTableHeader(ws, 5, ['الكتلة / البند المحاسبي', 'القيمة', 'رأسي %', 'الملاحظات / المعادلة']);

  let r = 6;
  const pctRows: number[] = [];
  const addLine = (
    label: string,
    val: number | { formula: string; result: number },
    note: string,
    bg?: string,
    isTotal = false,
    includePct = true
  ) => {
    const row = ws.getRow(r);
    row.getCell(1).value = label;
    row.getCell(2).value = val;
    row.getCell(2).numFmt = NUM_FMT;
    row.getCell(4).value = note;
    for (let c = 1; c <= 4; c++) {
      if (bg) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
      if (isTotal) {
        row.getCell(c).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
        doubleTotalBorder(row.getCell(c));
      } else {
        thinBorder(row.getCell(c));
      }
    }
    const currRow = r;
    if (includePct) pctRows.push(currRow);
    r++;
    return currRow;
  };

  const rCash = addLine('النقدية بالخزينة والبنوك', p2.cashAndBanks, 'أصول متداولة');
  const rCB = addLine('الأرصدة لدى البنك المركزي', p2.centralBankBalances, 'أصول متداولة');
  const rRec = addLine('المدينون والذمم', p2.receivables, 'أصول متداولة');
  const rInv = addLine('الاستثمارات والتمويل', p2.investments, 'أصول متداولة / تمويل');
  const rCurAssets = addLine('إجمالي الأصول المتداولة', { formula: `SUM(B${rCash}:B${rInv})`, result: p2.totalCurrentAssets }, 'SUM', GOLD_LIGHT, true);
  const rGrossFA = addLine('الأصول الثابتة بالتكلفة', p2.grossFixedAssets, 'أصول ثابتة');
  const rAccDep = addLine('يُطرح: مجمع الإهلاك', p2.accumulatedDepreciation, 'رصيد دائن مقابل للأصول');
  const rNetFA = addLine('صافي الأصول الثابتة', { formula: `B${rGrossFA}-B${rAccDep}`, result: p2.netFixedAssets }, 'التكلفة - مجمع الإهلاك', TOTAL_BG, true);
  const rOthA = addLine('أصول أخرى', p2.otherAssets, '');
  const rTotA = addLine('إجمالي الأصول', { formula: `B${rCurAssets}+B${rNetFA}+B${rOthA}`, result: p2.totalAssets }, 'إجمالي جانب الأصول', EMERALD_BG, true);

  const rCL = addLine('الدائنون والالتزامات قصيرة الأجل', p2.currentLiabilities, 'خصوم متداولة');
  const rProv = addLine('المخصصات', p2.provisionsLiabilities, 'خصوم متداولة');
  const rLT = addLine('التزامات طويلة الأجل', p2.longTermLiabilities, 'خصوم غير متداولة');
  const rOthL = addLine('خصوم أخرى', p2.otherLiabilities, '');
  const rTotL = addLine('إجمالي الخصوم (الالتزامات)', { formula: `SUM(B${rCL}:B${rOthL})`, result: p2.totalLiabilities }, 'SUM', TOTAL_BG, true);

  const rCap = addLine('رأس المال المدفوع', p2.paidUpCapital, 'حقوق ملكية');
  const rRes = addLine('الاحتياطيات القانونية والعامة', p2.reserves, 'حقوق ملكية');
  const rRet = addLine('الأرباح المرحلة', p2.retainedEarnings, 'حقوق ملكية');
  const rProf = addLine('أرباح / خسائر الفترة الحالية', p2.periodProfit, 'حقوق ملكية');
  const rTotEq = addLine('إجمالي حقوق الملكية', { formula: `SUM(B${rCap}:B${rProf})`, result: p2.totalEquity }, 'SUM', TOTAL_BG, true);
  const rTotLE = addLine('إجمالي الخصوم وحقوق الملكية', { formula: `B${rTotL}+B${rTotEq}`, result: p2.totalLiabilitiesAndEquity }, 'الخصوم + الملكية', GOLD_LIGHT, true);

  // Fill live Vertical % formulas relative to Total Assets
  pctRows.forEach((pr) => {
    const cell = ws.getRow(pr).getCell(3);
    const valCell = ws.getRow(pr).getCell(2).value;
    const numVal = typeof valCell === 'number' ? valCell : (valCell && typeof valCell === 'object' && 'result' in valCell ? Number(valCell.result) : 0);
    cell.value = {
      formula: `IF(B$${rTotA}>0,ROUND((B${pr}/B$${rTotA})*100,2),0)`,
      result: p2.totalAssets > 0 ? Math.round((numVal / p2.totalAssets) * 10000) / 100 : 0,
    };
    cell.numFmt = '0.00"%"';
  });

  addLine(
    'فحص التوازن المحاسبي (الأصول - الخصوم وحقوق الملكية)',
    { formula: `ROUND(B${rTotA}-B${rTotLE},2)`, result: p2.balanceDiff },
    p2.isBalanced ? 'متوازن ومطابق' : 'غير متوازن — مراجعة عاجلة',
    p2.isBalanced ? EMERALD_BG : RED_BG,
    true,
    false
  );

  addLine(
    'نسبة التداول (السيولة)',
    { formula: `IF((B${rCL}+B${rProv})>0,ROUND(B${rCurAssets}/(B${rCL}+B${rProv}),2),0)`, result: p2.currentRatio ?? 0 },
    'الأصول المتداولة ÷ الخصوم المتداولة',
    undefined,
    false,
    false
  );
  addLine(
    'نسبة المديونية (%)',
    { formula: `IF(B${rTotA}>0,ROUND((B${rTotL}/B${rTotA})*100,2),0)`, result: p2.debtRatioPercent },
    '(إجمالي الخصوم ÷ إجمالي الأصول) × 100',
    undefined,
    false,
    false
  );
  addLine(
    'نسبة حقوق الملكية إلى الأصول (%)',
    { formula: `IF(B${rTotA}>0,ROUND((B${rTotEq}/B${rTotA})*100,2),0)`, result: p2.equityToAssetsPercent },
    '(حقوق الملكية ÷ إجمالي الأصول) × 100',
    undefined,
    false,
    false
  );

  return {
    sheetName: ws.name,
    periodProfitRef: `'${ws.name}'!B${rProf}`,
    accumDeprRef: `'${ws.name}'!B${rAccDep}`,
    totalAssetsRef: `'${ws.name}'!B${rTotA}`,
  };
}

function buildPayrollAndHumanCapitalSheets(
  wb: ExcelJS.Workbook,
  logoId: number | null,
  p4: Pipeline4Output,
  settings: PayrollSettings,
  yearLabel: string
) {
  const usedNames = new Set<string>();
  const payrollSheetName = safeSheetName(`المرتبات_${yearLabel}`, usedNames, 'المرتبات');
  const ws = wb.addWorksheet(payrollSheetName);
  const customCols = settings.customColumns;
  const fixedHeaders = [
    'م', 'الاسم', 'الدرجة', 'الأساسي', 'العلاوة', 'الأساسي بعد العلاوة',
    'الضيافة', 'السكن', 'المهنية', 'الميل', 'غلاء المعيشة', 'المصاريف',
    'علاوة الأطفال', 'العلاوة العائلية', 'بدلات إضافية',
  ];
  const tailHeaders = ['جملة المرتب الشهري', 'الإجمالي السنوي', 'بدل اللبس', 'مكافآت سنوية', 'التكلفة السنوية الشاملة'];
  const allHeaders = [...fixedHeaders, ...customCols.map((c) => c.label), ...tailHeaders];
  const totalColCount = allHeaders.length;

  applyCorporateBanner(
    ws,
    logoId,
    `جدول المرتبات والمزايا المحدث — ${yearLabel}`,
    `خلية التحكم (Rate_Cell) بالخلية B4 | نطاق التطبيق: ${settings.applyScope === 'basic_and_linked' ? 'الأساسي والبدلات النسبية' : 'إجمالي المرتب'}`,
    totalColCount,
    5
  );

  // Prominent live Rate_Cell on Row 4!
  ws.getCell('A4').value = 'نسبة الزيادة (Rate_Cell)';
  ws.getCell('A4').font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
  ws.getCell('A4').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GOLD_LIGHT } };
  ws.getCell('B4').value = settings.ratePercent / 100;
  ws.getCell('B4').numFmt = '0.00%';
  ws.getCell('B4').font = { name: 'Cairo', size: 11, bold: true, color: { argb: EMERALD_TXT } };
  ws.getCell('B4').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EMERALD_BG } };
  thinBorder(ws.getCell('A4'));
  thinBorder(ws.getCell('B4'));

  ws.getCell('C4').value = 'شهور بدل اللبس';
  ws.getCell('C4').font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
  ws.getCell('D4').value = settings.clothingMonths;
  ws.getCell('D4').numFmt = '0.0';
  thinBorder(ws.getCell('C4'));
  thinBorder(ws.getCell('D4'));
  ws.getRow(4).height = 22;

  ws.columns = allHeaders.map((h, i) => ({ width: i === 1 ? 26 : i === 0 ? 7 : Math.max(15, h.length + 5) }));
  styleTableHeader(ws, 5, allHeaders);

  const monthlyColIdx = fixedHeaders.length + customCols.length + 1; // 1-indexed
  const annualColIdx = monthlyColIdx + 1;
  const clothingColIdx = monthlyColIdx + 2;
  const bonusColIdx = monthlyColIdx + 3;
  const compColIdx = monthlyColIdx + 4;
  const monthlyLetter = ws.getColumn(monthlyColIdx).letter;
  const annualLetter = ws.getColumn(annualColIdx).letter;
  const clothingLetter = ws.getColumn(clothingColIdx).letter;
  const bonusLetter = ws.getColumn(bonusColIdx).letter;
  const compLetter = ws.getColumn(compColIdx).letter;

  let r = 6;
  const branchSubtotalRows: { branch: string; count: number; subtotalRow: number }[] = [];

  for (const bg of p4.branchGroups) {
    // Gold Branch Separator Row
    ws.mergeCells(r, 1, r, totalColCount);
    const sep = ws.getCell(r, 1);
    sep.value = `الفرع / الولاية: ${bg.branch} (${bg.rows.length} موظف)`;
    sep.font = { name: 'Cairo', size: 11, bold: true, color: { argb: NAVY } };
    sep.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GOLD } };
    sep.alignment = { horizontal: 'right', vertical: 'middle' };
    ws.getRow(r).height = 22;
    r++;

    const startEmpRow = r;
    bg.rows.forEach((empRow, eIdx) => {
      const row = ws.getRow(r);
      const raw = empRow.raw;
      row.getCell(1).value = eIdx + 1;
      row.getCell(2).value = String(raw.name ?? '');
      row.getCell(3).value = String(raw.grade ?? '');
      row.getCell(4).value = Number.isFinite(raw.basic) ? raw.basic : 0;
      // Live Excel formulas linked to Rate_Cell ($B$4)
      row.getCell(5).value = { formula: `ROUND(D${r}*$B$4,2)`, result: empRow.increment };
      row.getCell(6).value = { formula: `D${r}+E${r}`, result: empRow.basicAfterIncrement };

      const ratioExpr = `IF(D${r}>0,F${r}/D${r},1)`;
      const linkedAllowances: [number, number, number][] = [
        [7, Number.isFinite(raw.hospitality) ? raw.hospitality : 0, empRow.hospitality],
        [8, Number.isFinite(raw.housing) ? raw.housing : 0, empRow.housing],
        [9, Number.isFinite(raw.professional) ? raw.professional : 0, empRow.professional],
        [11, Number.isFinite(raw.costOfLiving) ? raw.costOfLiving : 0, empRow.costOfLiving],
        [12, Number.isFinite(raw.expenses) ? raw.expenses : 0, empRow.expenses],
      ];
      for (const [colIdx, baseVal, calcVal] of linkedAllowances) {
        if (settings.applyScope === 'total_gross') {
          row.getCell(colIdx).value = { formula: `ROUND((${baseVal})*(1+$B$4),2)`, result: calcVal };
        } else {
          row.getCell(colIdx).value = settings.scaleLinkedAllowances
            ? { formula: `ROUND((${baseVal})*${ratioExpr},2)`, result: calcVal }
            : baseVal;
        }
      }

      const fixedAllowances: [number, number, number][] = [
        [10, Number.isFinite(raw.mileage) ? raw.mileage : 0, empRow.mileage],
        [13, Number.isFinite(raw.childrenAllowance) ? raw.childrenAllowance : 0, empRow.childrenAllowance],
        [14, Number.isFinite(raw.familyAllowance) ? raw.familyAllowance : 0, empRow.familyAllowance],
        [15, Number.isFinite(raw.extraAllowances) ? raw.extraAllowances : 0, empRow.extraAllowances],
      ];
      for (const [colIdx, baseVal, calcVal] of fixedAllowances) {
        row.getCell(colIdx).value =
          settings.applyScope === 'total_gross'
            ? { formula: `ROUND((${baseVal})*(1+$B$4),2)`, result: calcVal }
            : baseVal;
      }

      const includedCustomLetters: string[] = [];
      customCols.forEach((cc, cIdx) => {
        const colIdx = fixedHeaders.length + 1 + cIdx;
        row.getCell(colIdx).value = empRow.customValues[cc.id] ?? 0;
        if (cc.includeInMonthly !== false) {
          includedCustomLetters.push(`${ws.getColumn(colIdx).letter}${r}`);
        }
      });

      const allCustomIncluded = includedCustomLetters.length === customCols.length;
      const lastSumLetter = ws.getColumn(monthlyColIdx - 1).letter;
      const monthlyFormula = allCustomIncluded
        ? `SUM(F${r}:${lastSumLetter}${r})`
        : [`SUM(F${r}:O${r})`, ...includedCustomLetters].join('+');
      row.getCell(monthlyColIdx).value = { formula: monthlyFormula, result: empRow.monthlyTotal };
      row.getCell(annualColIdx).value = { formula: `${monthlyLetter}${r}*12`, result: empRow.annualTotal };
      row.getCell(clothingColIdx).value = { formula: `ROUND(${monthlyLetter}${r}*$D$4,2)`, result: empRow.clothingAllowance };
      row.getCell(bonusColIdx).value = Number.isFinite(empRow.annualBonus) ? empRow.annualBonus : 0;
      row.getCell(compColIdx).value = {
        formula: `${annualLetter}${r}+${clothingLetter}${r}+${bonusLetter}${r}`,
        result: empRow.comprehensiveAnnualCost,
      };

      for (let c = 1; c <= totalColCount; c++) {
        if (c >= 4) row.getCell(c).numFmt = NUM_FMT;
        if (eIdx % 2 === 1) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
        thinBorder(row.getCell(c));
      }
      r++;
    });

    const endEmpRow = r - 1;
    // Branch Subtotal Row with live SUM formulas
    const sub = ws.getRow(r);
    sub.getCell(2).value = `إجمالي ${bg.branch}`;
    for (let c = 4; c <= totalColCount; c++) {
      const colL = ws.getColumn(c).letter;
      sub.getCell(c).value = { formula: `SUM(${colL}${startEmpRow}:${colL}${endEmpRow})` };
      sub.getCell(c).numFmt = NUM_FMT;
    }
    for (let c = 1; c <= totalColCount; c++) {
      sub.getCell(c).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
      sub.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GOLD_LIGHT } };
      doubleTotalBorder(sub.getCell(c));
    }
    branchSubtotalRows.push({ branch: bg.branch, count: bg.rows.length, subtotalRow: r });
    r++;
  }

  // Grand Total Row summing branch subtotals
  const gt = ws.getRow(r);
  gt.getCell(2).value = 'الإجمالي العام للشركة';
  for (let c = 4; c <= totalColCount; c++) {
    const colL = ws.getColumn(c).letter;
    const refs = branchSubtotalRows.map((b) => `${colL}${b.subtotalRow}`).join('+');
    gt.getCell(c).value = { formula: refs || '0' };
    gt.getCell(c).numFmt = NUM_FMT;
  }
  for (let c = 1; c <= totalColCount; c++) {
    gt.getCell(c).font = { name: 'Cairo', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    gt.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    doubleTotalBorder(gt.getCell(c));
  }
  const grandTotalRow = r;

  // Linked Human Capital Sheet (جدول العنصر البشري 2027)
  const hcSheetName = safeSheetName(`العنصر_البشري_${yearLabel}`, usedNames, 'العنصر_البشري');
  const hc = wb.addWorksheet(hcSheetName);
  applyCorporateBanner(hc, logoId, `جدول العنصر البشري — الموازنة التقديرية ${yearLabel}`, 'مربوط تلقائياً بصيغ عبر الأوراق بجدول المرتبات', 7, 5);
  hc.columns = [{ width: 28 }, { width: 14 }, { width: 20 }, { width: 20 }, { width: 18 }, { width: 18 }, { width: 24 }];
  styleTableHeader(hc, 5, ['الولاية / الفرع', 'عدد الموظفين', 'المرتب الشهري', 'الإجمالي السنوي', 'بدل اللبس', 'المكافآت السنوية', 'التكلفة السنوية الشاملة']);

  let hr = 6;
  branchSubtotalRows.forEach((bsr, idx) => {
    const row = hc.getRow(hr);
    const pSheet = ws.name;
    row.getCell(1).value = bsr.branch;
    row.getCell(2).value = bsr.count;
    row.getCell(3).value = { formula: `'${pSheet}'!${monthlyLetter}${bsr.subtotalRow}` };
    row.getCell(4).value = { formula: `'${pSheet}'!${annualLetter}${bsr.subtotalRow}` };
    row.getCell(5).value = { formula: `'${pSheet}'!${clothingLetter}${bsr.subtotalRow}` };
    row.getCell(6).value = { formula: `'${pSheet}'!${bonusLetter}${bsr.subtotalRow}` };
    row.getCell(7).value = { formula: `'${pSheet}'!${compLetter}${bsr.subtotalRow}` };
    for (let c = 1; c <= 7; c++) {
      if (c >= 3) row.getCell(c).numFmt = NUM_FMT;
      if (idx % 2 === 1) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      thinBorder(row.getCell(c));
    }
    hr++;
  });
  const hcEnd = hr - 1;
  const hcTot = hc.getRow(hr);
  hcTot.getCell(1).value = 'الإجمالي الكلي للعنصر البشري';
  hcTot.getCell(2).value = branchSubtotalRows.length > 0 ? { formula: `SUM(B6:B${hcEnd})` } : 0;
  for (let c = 3; c <= 7; c++) {
    const colL = hc.getColumn(c).letter;
    hcTot.getCell(c).value = branchSubtotalRows.length > 0 ? { formula: `SUM(${colL}6:${colL}${hcEnd})` } : 0;
    hcTot.getCell(c).numFmt = NUM_FMT;
  }
  for (let c = 1; c <= 7; c++) {
    hcTot.getCell(c).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    hcTot.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EMERALD_BG } };
    doubleTotalBorder(hcTot.getCell(c));
  }

  return {
    payrollMonthlyTotalRef: `'${ws.name}'!${monthlyLetter}${grandTotalRow}`,
    humanCapitalAnnualTotalRef: `'${hc.name}'!G${hr}`,
  };
}

// =====================================================================
// Export Functions for All 5 Pipelines
// =====================================================================
function buildIncomeDetailsSheet(
  wb: ExcelJS.Workbook,
  logoId: number | null,
  p1: Pipeline1Output,
  periodLabel: string
) {
  const ws = wb.addWorksheet('تفاصيل_بنود_الدخل');
  applyCorporateBanner(ws, logoId, 'تفاصيل بنود قائمة الدخل المستوردة', `الفترة: ${periodLabel}`, 4, 5);
  ws.columns = [{ width: 42 }, { width: 28 }, { width: 20 }, { width: 20 }];
  styleTableHeader(ws, 5, ['البند الأصلي', 'التصنيف في الراجعة', 'الشهر الحالي', 'الشهر السابق']);
  let r = 6;
  p1.lines.forEach((l, i) => {
    const row = ws.getRow(r);
    const catLabel = p1.grouped.find((g) => g.category === l.category)?.labelAr ?? l.category;
    row.getCell(1).value = l.label;
    row.getCell(2).value = catLabel;
    row.getCell(3).value = l.currentAmount;
    row.getCell(4).value = l.previousAmount;
    row.getCell(3).numFmt = NUM_FMT;
    row.getCell(4).numFmt = NUM_FMT;
    for (let c = 1; c <= 4; c++) {
      if (i % 2 === 1) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      thinBorder(row.getCell(c));
    }
    r++;
  });
}

function buildBalanceDetailsSheet(
  wb: ExcelJS.Workbook,
  logoId: number | null,
  p2: Pipeline2Output,
  periodLabel: string
) {
  const ws = wb.addWorksheet('تفاصيل_بنود_الميزانية');
  applyCorporateBanner(ws, logoId, 'تفاصيل بنود الميزانية / المركز المالي المستوردة', `الفترة: ${periodLabel}`, 3, 5);
  ws.columns = [{ width: 44 }, { width: 32 }, { width: 22 }];
  styleTableHeader(ws, 5, ['البند الأصلي', 'التصنيف في الراجعة', 'الرصيد']);
  let r = 6;
  p2.lines.forEach((l, i) => {
    const row = ws.getRow(r);
    row.getCell(1).value = l.label;
    row.getCell(2).value = BALANCE_CATEGORY_LABELS[l.category] ?? l.category;
    row.getCell(3).value = l.amount;
    row.getCell(3).numFmt = NUM_FMT;
    for (let c = 1; c <= 3; c++) {
      if (i % 2 === 1) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      thinBorder(row.getCell(c));
    }
    r++;
  });
}

export async function exportPipeline1Excel(
  p1: Pipeline1Output,
  periodLabel: string,
  templateBuffer?: ArrayBuffer | null
) {
  const safePeriod = periodLabel.trim() || 'الفترة_الحالية';
  if (templateBuffer && templateBuffer.byteLength > 0) {
    try {
      const tplWb = await buildIncomeWorkbookFromTemplate(templateBuffer, p1, safePeriod);
      downloadWorkbook(
        await tplWb.xlsx.writeBuffer(),
        `الرواجع_الشهرية_قائمة_الدخل_${safeFilePart(safePeriod, 'الحالية')}.xlsx`
      );
      return;
    } catch {
      // Fallback to official corporate layout if uploaded template is unreadable
    }
  }
  const wb = new ExcelJS.Workbook();
  wb.creator = COMPANY_INFO.nameAr;
  const logoId = await fetchLogoBuffer().then((b) => (b ? wb.addImage({ buffer: b, extension: 'jpeg' }) : null));
  buildIncomeReturnSheet(wb, logoId, p1, safePeriod);
  if (p1.lines.length > 0) buildIncomeDetailsSheet(wb, logoId, p1, safePeriod);
  downloadWorkbook(await wb.xlsx.writeBuffer(), `الرواجع_الشهرية_قائمة_الدخل_${safeFilePart(safePeriod, 'الحالية')}.xlsx`);
}

export async function exportPipeline2Excel(
  p2: Pipeline2Output,
  periodLabel: string,
  templateBuffer?: ArrayBuffer | null
) {
  const safePeriod = periodLabel.trim() || 'الفترة_الحالية';
  if (templateBuffer && templateBuffer.byteLength > 0) {
    try {
      const tplWb = await buildBalanceWorkbookFromTemplate(templateBuffer, p2, safePeriod);
      downloadWorkbook(
        await tplWb.xlsx.writeBuffer(),
        `الرواجع_الشهرية_الميزانية_${safeFilePart(safePeriod, 'الحالية')}.xlsx`
      );
      return;
    } catch {
      // Fallback to official corporate layout if uploaded template is unreadable
    }
  }
  const wb = new ExcelJS.Workbook();
  wb.creator = COMPANY_INFO.nameAr;
  const logoId = await fetchLogoBuffer().then((b) => (b ? wb.addImage({ buffer: b, extension: 'jpeg' }) : null));
  buildBalanceReturnSheet(wb, logoId, p2, safePeriod);
  if (p2.lines.length > 0) buildBalanceDetailsSheet(wb, logoId, p2, safePeriod);
  downloadWorkbook(await wb.xlsx.writeBuffer(), `الرواجع_الشهرية_الميزانية_${safeFilePart(safePeriod, 'الحالية')}.xlsx`);
}

export async function exportPipeline3Excel(
  p1: Pipeline1Output,
  p2: Pipeline2Output,
  p3: Pipeline3Output,
  periodLabel: string
) {
  const safePeriod = periodLabel.trim() || 'الفترة_الحالية';
  const wb = new ExcelJS.Workbook();
  wb.creator = COMPANY_INFO.nameAr;
  const logoId = await fetchLogoBuffer().then((b) => (b ? wb.addImage({ buffer: b, extension: 'jpeg' }) : null));

  const exec = wb.addWorksheet('الملخص_التنفيذي');
  const bsRefs = buildBalanceReturnSheet(wb, logoId, p2, safePeriod);
  const isRefs = buildIncomeReturnSheet(wb, logoId, p1, safePeriod);
  if (p1.lines.length > 0) buildIncomeDetailsSheet(wb, logoId, p1, safePeriod);
  if (p2.lines.length > 0) buildBalanceDetailsSheet(wb, logoId, p2, safePeriod);

  // Fill Executive Summary with live cross-sheet links
  applyCorporateBanner(exec, logoId, 'ملف الرواجع الشامل للبنك المركزي — الملخص التنفيذي', `الفترة: ${safePeriod}`, 3, 5);
  exec.columns = [{ width: 38 }, { width: 22 }, { width: 24 }];
  styleTableHeader(exec, 5, ['المؤشر الرئيسي', 'القيمة', 'الحالة / المصدر']);
  const kpis: [string, { formula: string; result: number }, string][] = [
    ['إجمالي الأصول', { formula: bsRefs.totalAssetsRef, result: p2.totalAssets }, 'مربوط براجعة المركز المالي'],
    ['صافي ربح الفترة (قائمة الدخل)', { formula: isRefs.netProfitRef, result: p1.netProfit }, 'مربوط براجعة الإيرادات'],
    ['أرباح الفترة (حقوق الملكية)', { formula: bsRefs.periodProfitRef, result: p2.periodProfit }, 'مربوط بحقوق الملكية'],
    ['مجمع الإهلاك (الميزانية)', { formula: bsRefs.accumDeprRef, result: p2.accumulatedDepreciation }, 'الميزانية العمومية'],
  ];
  kpis.forEach(([lbl, val, src], i) => {
    const row = exec.getRow(6 + i);
    row.getCell(1).value = lbl;
    row.getCell(2).value = val;
    row.getCell(2).numFmt = NUM_FMT;
    row.getCell(3).value = src;
    for (let c = 1; c <= 3; c++) thinBorder(row.getCell(c));
  });

  // Reconciliation sheet
  const rec = wb.addWorksheet('التدقيق_والمطابقة');
  applyCorporateBanner(rec, logoId, 'تقرير المطابقة والتدقيق بين القوائم المالية', `الفترة: ${safePeriod}`, 5, 5);
  rec.columns = [{ width: 36 }, { width: 20 }, { width: 20 }, { width: 16 }, { width: 16 }];
  styleTableHeader(rec, 5, ['اسم الفحص', 'القيمة الأولى', 'القيمة المقابلة', 'الفرق', 'الحالة']);
  p3.checks.forEach((chk, i) => {
    const row = rec.getRow(6 + i);
    row.getCell(1).value = chk.name;
    row.getCell(2).value = chk.sourceValue;
    row.getCell(3).value = chk.targetValue;
    row.getCell(4).value = { formula: `ROUND(B${6 + i}-C${6 + i},2)`, result: chk.diff };
    row.getCell(5).value = chk.isMatched ? 'مطابق' : 'غير مطابق';
    row.getCell(2).numFmt = NUM_FMT;
    row.getCell(3).numFmt = NUM_FMT;
    row.getCell(4).numFmt = NUM_FMT;
    row.getCell(5).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: chk.isMatched ? EMERALD_BG : RED_BG } };
    row.getCell(5).font = { name: 'Cairo', bold: true, color: { argb: chk.isMatched ? EMERALD_TXT : RED_TXT } };
    for (let c = 1; c <= 5; c++) thinBorder(row.getCell(c));
  });

  downloadWorkbook(await wb.xlsx.writeBuffer(), `ملف_الرواجع_الشامل_للبنك_المركزي_${safeFilePart(safePeriod, 'الحالية')}.xlsx`);
}

export async function exportPipeline4Excel(
  p4: Pipeline4Output,
  settings: PayrollSettings,
  yearLabel = '',
  templateBuffer?: ArrayBuffer | null
) {
  const safeYear = yearLabel.trim() || 'المعدلة';
  if (templateBuffer && templateBuffer.byteLength > 0) {
    try {
      const tplWb = await buildPayrollWorkbookFromTemplate(
        templateBuffer,
        p4,
        settings,
        safeYear
      );
      downloadWorkbook(
        await tplWb.xlsx.writeBuffer(),
        `ملف_جدول_المرتبات_والمزايا_المحدث_${safeFilePart(safeYear, 'المعدلة')}.xlsx`
      );
      return;
    } catch {
      // Fallback to official corporate layout if uploaded template is unreadable
    }
  }
  const wb = new ExcelJS.Workbook();
  wb.creator = COMPANY_INFO.nameAr;
  const logoId = await fetchLogoBuffer().then((b) => (b ? wb.addImage({ buffer: b, extension: 'jpeg' }) : null));
  buildPayrollAndHumanCapitalSheets(wb, logoId, p4, settings, safeYear);
  downloadWorkbook(await wb.xlsx.writeBuffer(), `ملف_جدول_المرتبات_والمزايا_المحدث_${safeFilePart(safeYear, 'المعدلة')}.xlsx`);
}

export async function exportPipeline5Excel(
  p1: Pipeline1Output,
  p2: Pipeline2Output,
  p4: Pipeline4Output,
  p5: Pipeline5Output,
  payrollSettings: PayrollSettings,
  budgetSettings: BudgetGrowthSettings,
  yearLabel = '2027'
) {
  const safeYear = yearLabel.trim() || 'المستهدفة';
  const wb = new ExcelJS.Workbook();
  wb.creator = COMPANY_INFO.nameAr;
  const logoId = await fetchLogoBuffer().then((b) => (b ? wb.addImage({ buffer: b, extension: 'jpeg' }) : null));

  const usedBudgetNames = new Set<string>();
  const budgetWs = wb.addWorksheet(safeSheetName(`الموازنة_التقديرية_${safeYear}`, usedBudgetNames, 'الموازنة_التقديرية'));
  const pRefs = buildPayrollAndHumanCapitalSheets(wb, logoId, p4, payrollSettings, safeYear);
  buildIncomeReturnSheet(wb, logoId, p1, `الأساس 2026`);
  buildBalanceReturnSheet(wb, logoId, p2, `الأساس 2026`);

  applyCorporateBanner(
    budgetWs,
    logoId,
    `خطة الموازنة التقديرية الشاملة — ${safeYear}`,
    'مربوطة تلقائياً بجدول العنصر البشري والمرتبات',
    5,
    5
  );
  budgetWs.columns = [{ width: 42 }, { width: 20 }, { width: 20 }, { width: 18 }, { width: 16 }];
  styleTableHeader(budgetWs, 5, ['البند', 'الفعلي 2026 (سنوي)', `المقدر ${safeYear}`, 'مقدار التغير', 'نسبة التغير %']);

  let r = 6;
  const writeBudgetRow = (label: string, actual: number, budgetVal: number | { formula: string; result: number }, bg?: string) => {
    const row = budgetWs.getRow(r);
    row.getCell(1).value = label;
    row.getCell(2).value = actual;
    row.getCell(3).value = budgetVal;
    row.getCell(4).value = { formula: `C${r}-B${r}` };
    row.getCell(5).value = { formula: `IF(B${r}>0,ROUND(((C${r}-B${r})/B${r})*100,2),0)` };
    for (let c = 2; c <= 4; c++) row.getCell(c).numFmt = NUM_FMT;
    row.getCell(5).numFmt = '0.00"%"';
    for (let c = 1; c <= 5; c++) {
      if (bg) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
      thinBorder(row.getCell(c));
    }
    const curr = r;
    r++;
    return curr;
  };

  const revStart = r;
  p5.revenueLines.forEach((l) => writeBudgetRow(l.label, l.actual2026, l.budget2027));
  const revEnd = r - 1;
  const revTotRow = writeBudgetRow('إجمالي الإيرادات التقديرية', 0, { formula: `SUM(C${revStart}:C${revEnd})`, result: p5.totalRevenue2027 }, GOLD_LIGHT);
  budgetWs.getCell(revTotRow, 2).value = { formula: `SUM(B${revStart}:B${revEnd})`, result: p5.totalRevenue2026 };

  const expStart = r;
  p5.expenseLines.forEach((l) => {
    const val =
      l.isLinkedFromPayroll
        ? { formula: pRefs.humanCapitalAnnualTotalRef, result: l.budget2027 }
        : l.budget2027;
    writeBudgetRow(l.label, l.actual2026, val);
  });
  const expEnd = r - 1;
  const expTotRow = writeBudgetRow('إجمالي المصروفات التقديرية', 0, { formula: `SUM(C${expStart}:C${expEnd})`, result: p5.totalExpense2027 }, TOTAL_BG);
  budgetWs.getCell(expTotRow, 2).value = { formula: `SUM(B${expStart}:B${expEnd})`, result: p5.totalExpense2026 };

  const pbtRow = writeBudgetRow(
    'صافي الربح قبل الضرائب والزكاة',
    0,
    { formula: `C${revTotRow}-C${expTotRow}`, result: p5.profitBeforeTax2027 },
    EMERALD_BG
  );
  budgetWs.getCell(pbtRow, 2).value = { formula: `B${revTotRow}-B${expTotRow}`, result: p5.profitBeforeTax2026 };
  writeBudgetRow(
    `الضرائب والزكاة (${budgetSettings.taxZakatRatePercent}%)`,
    p1.taxAndZakat * 12,
    { formula: `IF(C${pbtRow}>0,ROUND(C${pbtRow}*${budgetSettings.taxZakatRatePercent / 100},2),0)`, result: p5.taxZakat2027 }
  );
  writeBudgetRow('النفقات الرأسمالية والاستثمارية', 0, budgetSettings.capexBudget2027);

  downloadWorkbook(await wb.xlsx.writeBuffer(), `ملف_خطة_الموازنة_التقديرية_الشاملة_${safeFilePart(safeYear, 'المستهدفة')}.xlsx`);
}

// =====================================================================
// Analytical Reports Exporters (Single Report or Full Multi-Sheet Workbook)
// =====================================================================
function safeSheetName(raw: string, used: Set<string>, fallback: string): string {
  const cleaned = raw.replace(/[\\/?*[\]:]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 28) || fallback;
  let candidate = cleaned;
  let counter = 2;
  while (used.has(candidate)) {
    candidate = `${cleaned.slice(0, 24)}_${counter}`;
    counter++;
  }
  used.add(candidate);
  return candidate;
}

function writeAnalyticalReportSheet(
  wb: ExcelJS.Workbook,
  logoId: number | null,
  report: AnalyticalTableReport,
  yearLabel: string,
  sheetName: string
) {
  const ws = wb.addWorksheet(sheetName);
  const colSpan = Math.max(4, report.tableData?.headers.length ?? 4);
  applyCorporateBanner(
    ws,
    logoId,
    `تقرير تحليلي: ${report.tableTitle}`,
    report.sourceFileName ? `المصدر: ${report.sourceFileName} · الفترة: ${yearLabel}` : `الفترة: ${yearLabel}`,
    colSpan,
    5
  );

  const widths: number[] = [];
  for (let i = 0; i < colSpan; i++) {
    widths.push(i === 0 ? 34 : 20);
  }
  ws.columns = widths.map((w) => ({ width: w }));

  let r = 6;
  // Section 1: KPIs
  styleTableHeader(ws, r, ['المؤشر', 'القيمة', 'المؤشر', 'القيمة'].slice(0, Math.min(4, colSpan)));
  r++;
  for (let i = 0; i < report.kpis.length; i += 2) {
    const row = ws.getRow(r);
    const k1 = report.kpis[i];
    const k2 = report.kpis[i + 1];
    row.getCell(1).value = k1.label;
    row.getCell(1).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    row.getCell(2).value = k1.value;
    row.getCell(2).font = { name: 'Cairo', size: 10, bold: true, color: { argb: EMERALD_TXT } };
    row.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
    row.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EMERALD_BG } };
    thinBorder(row.getCell(1));
    thinBorder(row.getCell(2));
    if (k2 && colSpan >= 4) {
      row.getCell(3).value = k2.label;
      row.getCell(3).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
      row.getCell(4).value = k2.value;
      row.getCell(4).font = { name: 'Cairo', size: 10, bold: true, color: { argb: EMERALD_TXT } };
      row.getCell(3).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      row.getCell(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EMERALD_BG } };
      thinBorder(row.getCell(3));
      thinBorder(row.getCell(4));
    }
    r++;
  }

  r++;
  // Section 2: Narrative
  ws.mergeCells(r, 1, r, colSpan);
  const narTitle = ws.getCell(r, 1);
  narTitle.value = 'التحليل المالي التنفيذي';
  narTitle.font = { name: 'Cairo', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  narTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
  r++;
  ws.mergeCells(r, 1, r, colSpan);
  const narCell = ws.getCell(r, 1);
  narCell.value = report.narrative;
  narCell.alignment = { horizontal: 'right', vertical: 'middle', wrapText: true };
  narCell.font = { name: 'Cairo', size: 10, color: { argb: NAVY } };
  narCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
  thinBorder(narCell);
  ws.getRow(r).height = 52;
  r += 2;

  // Section 3: Top Drivers
  if (report.topDrivers.length > 0) {
    ws.mergeCells(r, 1, r, colSpan);
    const dTitle = ws.getCell(r, 1);
    dTitle.value = 'أبرز المحركات والمؤشرات';
    dTitle.font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    dTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GOLD_LIGHT } };
    thinBorder(dTitle);
    r++;
    report.topDrivers.forEach((drv) => {
      ws.mergeCells(r, 1, r, colSpan);
      const cell = ws.getCell(r, 1);
      cell.value = `• ${drv}`;
      cell.alignment = { horizontal: 'right', vertical: 'middle', wrapText: true };
      cell.font = { name: 'Cairo', size: 10, color: { argb: NAVY } };
      thinBorder(cell);
      r++;
    });
    r++;
  }

  // Section 4: Audit Notes & Recommendations
  if (report.auditNotesAndRecommendations.length > 0) {
    ws.mergeCells(r, 1, r, colSpan);
    const aTitle = ws.getCell(r, 1);
    aTitle.value = 'ملاحظات التدقيق والتوصيات';
    aTitle.font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    aTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GOLD_LIGHT } };
    thinBorder(aTitle);
    r++;
    report.auditNotesAndRecommendations.forEach((note) => {
      ws.mergeCells(r, 1, r, colSpan);
      const cell = ws.getCell(r, 1);
      cell.value = `• ${note}`;
      cell.alignment = { horizontal: 'right', vertical: 'middle', wrapText: true };
      cell.font = { name: 'Cairo', size: 10, color: { argb: NAVY } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFBEB' } };
      thinBorder(cell);
      r++;
    });
    r++;
  }

  // Section 5: Raw Table Data with Live SUM Formulas
  if (report.tableData && report.tableData.rows.length > 0) {
    styleTableHeader(ws, r, report.tableData.headers);
    r++;
    const dataStart = r;
    const isNumericCol = report.tableData.headers.map((_, cIdx) => {
      if (cIdx === 0) return false;
      let numericCount = 0;
      let nonEmpty = 0;
      for (const dr of report.tableData!.rows) {
        const v = dr[cIdx];
        if (v === '' || v === null || v === undefined) continue;
        nonEmpty++;
        if (typeof v === 'number' || (typeof v === 'string' && /^-?\d[\d.,]*$/.test(v.trim()))) {
          numericCount++;
        }
      }
      return nonEmpty > 0 && numericCount / nonEmpty >= 0.6;
    });

    const colSums = report.tableData.headers.map(() => 0);

    report.tableData.rows.forEach((dr, rowIdx) => {
      const row = ws.getRow(r);
      dr.forEach((val, cIdx) => {
        const cell = row.getCell(cIdx + 1);
        if (isNumericCol[cIdx]) {
          const parsed = typeof val === 'number' ? val : Number(String(val).replace(/,/g, ''));
          const safeNum = Number.isFinite(parsed) ? parsed : 0;
          cell.value = safeNum;
          cell.numFmt = NUM_FMT;
          colSums[cIdx] += safeNum;
        } else {
          cell.value = val;
        }
        if (rowIdx % 2 === 1) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
        }
        thinBorder(cell);
      });
      r++;
    });

    const dataEnd = r - 1;
    const totRow = ws.getRow(r);
    totRow.getCell(1).value = 'الإجمالي (SUM)';
    totRow.getCell(1).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    totRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TOTAL_BG } };
    doubleTotalBorder(totRow.getCell(1));

    report.tableData.headers.forEach((_, cIdx) => {
      if (cIdx === 0) return;
      const cell = totRow.getCell(cIdx + 1);
      if (isNumericCol[cIdx]) {
        const colLetter = ws.getColumn(cIdx + 1).letter;
        cell.value = {
          formula: `SUM(${colLetter}${dataStart}:${colLetter}${dataEnd})`,
          result: Math.round(colSums[cIdx] * 100) / 100,
        };
        cell.numFmt = NUM_FMT;
      }
      cell.font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TOTAL_BG } };
      doubleTotalBorder(cell);
    });
  }
}

export async function exportSingleAnalyticalReportExcel(
  report: AnalyticalTableReport,
  yearLabel = '2027'
) {
  const wb = new ExcelJS.Workbook();
  wb.creator = COMPANY_INFO.nameAr;
  const logoId = await fetchLogoBuffer().then((b) => (b ? wb.addImage({ buffer: b, extension: 'jpeg' }) : null));
  const used = new Set<string>();
  const shName = safeSheetName(report.tableTitle, used, 'تقرير_تحليلي');
  writeAnalyticalReportSheet(wb, logoId, report, yearLabel, shName);
  const safeFile = safeFilePart(report.tableTitle, 'تقرير');
  downloadWorkbook(await wb.xlsx.writeBuffer(), `تقرير_تحليلي_${safeFile}_${safeFilePart(yearLabel, 'الحالية')}.xlsx`);
}

export async function exportAllAnalyticalReportsExcel(
  reports: AnalyticalTableReport[],
  yearLabel = '2027',
  sourceFileName?: string
) {
  const wb = new ExcelJS.Workbook();
  wb.creator = COMPANY_INFO.nameAr;
  const logoId = await fetchLogoBuffer().then((b) => (b ? wb.addImage({ buffer: b, extension: 'jpeg' }) : null));
  const used = new Set<string>(['ملخص_التقارير']);

  const idxWs = wb.addWorksheet('ملخص_التقارير');
  applyCorporateBanner(
    idxWs,
    logoId,
    `ملخص التقارير التحليلية الشاملة — ${yearLabel}`,
    sourceFileName ? `الملف المصدر: ${sourceFileName} · عدد التقارير: ${reports.length}` : `عدد التقارير: ${reports.length}`,
    4,
    5
  );
  idxWs.columns = [{ width: 34 }, { width: 46 }, { width: 22 }, { width: 22 }];
  styleTableHeader(idxWs, 5, ['عنوان الجدول / التقرير', 'ملخص التحليل', 'أهم مؤشر', 'اسم الورقة']);

  reports.forEach((rep, i) => {
    const shName = safeSheetName(rep.tableTitle, used, `جدول_${i + 1}`);
    const row = idxWs.getRow(6 + i);
    row.getCell(1).value = rep.tableTitle;
    row.getCell(1).font = { name: 'Cairo', size: 10, bold: true, color: { argb: NAVY } };
    row.getCell(2).value = rep.narrative;
    row.getCell(2).alignment = { horizontal: 'right', vertical: 'middle', wrapText: true };
    row.getCell(3).value = rep.kpis[2]?.value || rep.kpis[0]?.value || '—';
    row.getCell(4).value = shName;
    for (let c = 1; c <= 4; c++) {
      if (i % 2 === 1) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ZEBRA } };
      thinBorder(row.getCell(c));
    }
    row.height = 38;
    writeAnalyticalReportSheet(wb, logoId, rep, yearLabel, shName);
  });

  const fileTag = sourceFileName ? safeFilePart(sourceFileName.replace(/\.[^.]+$/, ''), 'التقارير') : 'الشاملة';
  downloadWorkbook(await wb.xlsx.writeBuffer(), `التقارير_التحليلية_${fileTag}_${safeFilePart(yearLabel, 'الحالية')}.xlsx`);
}

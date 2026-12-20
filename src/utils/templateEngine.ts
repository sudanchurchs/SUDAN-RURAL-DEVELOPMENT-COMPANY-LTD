import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  BALANCE_CATEGORY_LABELS,
  INCOME_CATEGORY_LABELS,
  type BalanceCategory,
  type IncomeCategory,
  type PayrollSettings,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline4Output,
  type RawSheetPreview,
  type TemplateSlotId,
} from '../types/finance';
import { readSpreadsheetAllSheets } from './ingestionEngine';
import type { SavedTemplateRecord } from './storageEngine';

/**
 * Normalizes Arabic and Latin labels for reliable fuzzy matching between
 * uploaded source statements and Central Bank of Sudan return templates.
 */
export function normalizeArabicLabel(raw: string): string {
  return String(raw ?? '')
    .toLowerCase()
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '') // strip tashkeel & tatweel
    .replace(/[أإآٱ]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/[ىي]/g, 'ي')
    .replace(/[ؤ]/g, 'و')
    .replace(/[ئ]/g, 'ي')
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const KNOWN_INCOME_LABELS = Object.values(INCOME_CATEGORY_LABELS).map(normalizeArabicLabel);
const KNOWN_BALANCE_LABELS = Object.values(BALANCE_CATEGORY_LABELS).map(normalizeArabicLabel);
const KNOWN_PAYROLL_HEADER_RE =
  /^(م|#|رقم|no\.?|id|code|تسلسل)$|ولاي|فرع|موقع|branch|state|اسم|موظف|name|درج|grade|أساسي|اساسي|basic|علاو|increment|ضياف|hosp|سكن|hous|مهني|prof|ميل|مواصل|ترحيل|mile|غلاء|معيش|cost|مصاريف|نفق|exp|أطفال|اطفال|child|عائل|family|إضاف|اضاف|extra|مكاف|منح|bonus|جمل|إجمالي|اجمالي|مجموع|سنوي|شهري|بدل\s*اللبس|لبس|تكلف|total|annual|monthly|clothing/i;

function isSummaryOrNoiseLabel(label: string): boolean {
  const s = label.trim();
  if (!s || s.length < 2) return true;
  if (/^\d+([.,/-]\d+)*$/.test(s)) return true;
  if (/^(م|#|رقم|البند|البيان|اسم الحساب|description|item|no\.?)$/i.test(s)) return true;
  return false;
}

function detectExtraItems(
  slot: TemplateSlotId,
  headers: string[],
  labels: string[]
): string[] {
  const extras = new Set<string>();

  if (slot === 'payroll_template') {
    for (const h of headers) {
      const clean = h.trim();
      if (!clean || /^عمود\s*\d+$/.test(clean)) continue;
      if (!KNOWN_PAYROLL_HEADER_RE.test(clean)) {
        extras.add(clean);
      }
    }
    return Array.from(extras).slice(0, 60);
  }

  const isIncome = slot === 'income_source' || slot === 'income_return_template';
  const known = isIncome ? KNOWN_INCOME_LABELS : KNOWN_BALANCE_LABELS;

  for (const lbl of labels) {
    if (isSummaryOrNoiseLabel(lbl)) continue;
    if (/^(إجمالي|اجمالي|مجموع|صافي\s*الربح|مجمل\s*الربح|أولاً|ثانياً|ثالثاً|رابعاً|total|net\s*profit|gross\s*profit)/i.test(lbl)) {
      continue;
    }
    const norm = normalizeArabicLabel(lbl);
    if (!norm) continue;
    const isKnown = known.some((k) => k === norm || norm.includes(k) || k.includes(norm));
    if (!isKnown) {
      extras.add(lbl.trim());
    }
  }

  return Array.from(extras).slice(0, 80);
}

/**
 * Ensures we always store a valid .xlsx ArrayBuffer so ExcelJS can reopen it
 * preserving layout even when the user uploaded .xls, .xlsm, .xlsb, .ods, or .csv.
 */
async function ensureExcelJsCompatibleBuffer(
  file: File,
  rawBuffer: ArrayBuffer
): Promise<{ xlsxBuffer: ArrayBuffer; isNativeXlsx: boolean }> {
  const lower = file.name.trim().toLowerCase();
  if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
    try {
      const probe = new ExcelJS.Workbook();
      await probe.xlsx.load(rawBuffer.slice(0));
      if (probe.worksheets.length > 0) {
        return { xlsxBuffer: rawBuffer, isNativeXlsx: true };
      }
    } catch {
      // Fall through to SheetJS normalization
    }
  }

  // Convert .xls / .xlsb / .ods / .csv / .txt / .xml / Strict-OpenXML .xlsx to clean .xlsx
  const isText = /\.(csv|tsv|txt)$/i.test(lower);
  let wb: XLSX.WorkBook;
  if (isText) {
    const utf8 = new TextDecoder('utf-8').decode(rawBuffer).replace(/^\uFEFF/, '');
    const text = utf8.includes('\uFFFD')
      ? new TextDecoder('windows-1256').decode(rawBuffer).replace(/^\uFEFF/, '')
      : utf8;
    wb = XLSX.read(text, { type: 'string' });
  } else {
    wb = XLSX.read(new Uint8Array(rawBuffer), { type: 'array', cellDates: true });
  }
  const converted = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  return { xlsxBuffer: converted, isNativeXlsx: false };
}

export async function parseTemplateFile(
  file: File,
  slot: TemplateSlotId
): Promise<SavedTemplateRecord> {
  const originalBuffer = await file.arrayBuffer();
  const { sheets } = await readSpreadsheetAllSheets(file);
  if (sheets.length === 0) {
    throw new Error('ملف النموذج فارغ أو لا يحتوي على أوراق عمل قابلة للقراءة.');
  }

  const { xlsxBuffer, isNativeXlsx } = await ensureExcelJsCompatibleBuffer(
    file,
    originalBuffer
  );

  const sheetNames = sheets.map((s) => s.sheetName);
  const rowCount = sheets.reduce((sum, s) => sum + s.rows.length, 0);
  const colCount = sheets.reduce((max, s) => Math.max(max, s.headers.length), 0);

  const headersSet = new Set<string>();
  const labelsSet = new Set<string>();
  for (const sh of sheets) {
    sh.headers.forEach((h) => {
      const c = String(h ?? '').trim();
      if (c) headersSet.add(c);
    });
    const labelIdx = sh.headers.findIndex((h) =>
      /اسم|حساب|بيان|بند|وصف|name|account|label|description|item/i.test(h)
    );
    const effIdx = labelIdx >= 0 ? labelIdx : 0;
    sh.rows.forEach((row) => {
      const lbl = String(row[effIdx] ?? '').trim();
      if (!isSummaryOrNoiseLabel(lbl)) labelsSet.add(lbl);
    });
  }

  const detectedHeaders = Array.from(headersSet).slice(0, 80);
  const detectedLabels = Array.from(labelsSet).slice(0, 200);
  const extraItems = detectExtraItems(slot, detectedHeaders, detectedLabels);

  const previewSheets: RawSheetPreview[] = sheets.slice(0, 5).map((sh) => ({
    sheetName: sh.sheetName,
    headers: sh.headers.slice(0, 25),
    rows: sh.rows.slice(0, 25).map((r) => r.slice(0, 25)),
  }));

  return {
    slot,
    fileName: file.name,
    fileSize: file.size,
    mimeType:
      file.type ||
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    uploadedAt: new Date().toLocaleString('ar-SD'),
    sheetNames,
    rowCount,
    colCount,
    detectedHeaders,
    detectedLabels,
    extraItems,
    isNativeXlsx,
    previewSheets,
    data: xlsxBuffer,
    originalData: isNativeXlsx ? undefined : originalBuffer,
  };
}

// =====================================================================
// Template-Preserving Excel Builders
// =====================================================================
function isFormulaCell(cell: ExcelJS.Cell): boolean {
  const v = cell.value;
  return Boolean(v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v));
}

function setCellNumberPreservingFormula(cell: ExcelJS.Cell, value: number) {
  const rounded = Math.round((Number.isFinite(value) ? value : 0) * 100) / 100;
  if (isFormulaCell(cell)) {
    // Never destroy live Excel formulas inside the user's official template!
    const v = cell.value as { formula?: string; sharedFormula?: string; result?: unknown };
    cell.value = { ...v, result: rounded } as ExcelJS.CellValue;
    return;
  }
  cell.value = rounded;
}

function findTemplateHeaderAndCols(ws: ExcelJS.Worksheet): {
  headerRow: number;
  labelCol: number;
  currentCol: number;
  previousCol: number;
} {
  let bestRow = 1;
  let bestScore = -1;
  let bestLabelCol = 1;
  let bestCurrCol = 2;
  let bestPrevCol = 0;

  const scanLimit = Math.min(ws.rowCount, 30);
  for (let r = 1; r <= scanLimit; r++) {
    const row = ws.getRow(r);
    const colMax = Math.max(ws.columnCount, row.cellCount, 1);
    const texts: string[] = [];
    for (let c = 1; c <= colMax; c++) {
      const val = row.getCell(c).value;
      const txt =
        val && typeof val === 'object' && 'richText' in val && Array.isArray(val.richText)
          ? val.richText.map((t) => t.text).join('')
          : val && typeof val === 'object' && 'text' in val
            ? String(val.text ?? '')
            : String(val ?? '');
      texts.push(txt.trim().toLowerCase());
    }
    const labelIdx = texts.findIndex((t) =>
      /بند|بيان|حساب|وصف|اسم|item|description|account|label/.test(t)
    );
    const currIdx = texts.findIndex(
      (t, i) => i !== labelIdx && /حالي|مبلغ|رصيد|قيمة|فعل|current|amount|balance|2026|2027|total/.test(t)
    );
    const prevIdx = texts.findIndex(
      (t, i) => i !== labelIdx && i !== currIdx && /سابق|مقارن|previous|prior|2025/.test(t)
    );
    const score = (labelIdx >= 0 ? 2 : 0) + (currIdx >= 0 ? 2 : 0) + (prevIdx >= 0 ? 1 : 0);
    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
      bestLabelCol = labelIdx >= 0 ? labelIdx + 1 : 1;
      bestCurrCol = currIdx >= 0 ? currIdx + 1 : bestLabelCol + 1;
      bestPrevCol = prevIdx >= 0 ? prevIdx + 1 : 0;
    }
  }

  return {
    headerRow: bestRow,
    labelCol: bestLabelCol,
    currentCol: bestCurrCol,
    previousCol: bestPrevCol,
  };
}

function getRowLabelText(row: ExcelJS.Row, labelCol: number): string {
  const val = row.getCell(labelCol).value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((t) => t.text).join('').trim();
    }
    if ('text' in val && val.text !== undefined) return String(val.text).trim();
    if ('result' in val && val.result !== undefined) return String(val.result).trim();
    return '';
  }
  return String(val).trim();
}

function matchIncomeSummaryValue(
  norm: string,
  p1: Pipeline1Output
): { current: number; previous?: number } | null {
  if (/اجمالي.*ايراد|مجموع.*ايراد|total.*rev/.test(norm)) {
    return { current: p1.totalRevenues, previous: p1.previousTotalRevenues };
  }
  if (/مجمل.*ربح|دخل.*تشغيل|gross.*profit/.test(norm)) {
    return { current: p1.grossProfit };
  }
  if (/اجمالي.*مصروف|مجموع.*مصروف|total.*exp/.test(norm)) {
    return { current: p1.totalOpexAndAdmin };
  }
  if (/صافي.*ربح.*قبل|قبل.*ضريب|profit.*before.*tax/.test(norm)) {
    return { current: p1.profitBeforeTax };
  }
  if (/صافي.*ربح|صافي.*دخل|خساره.*فتره|net.*profit|net.*income/.test(norm)) {
    return { current: p1.netProfit, previous: p1.previousNetProfit };
  }
  return null;
}

function matchBalanceSummaryValue(norm: string, p2: Pipeline2Output): number | null {
  if (/اجمالي.*اصول.*متداول|total.*current.*asset/.test(norm)) return p2.totalCurrentAssets;
  if (/صافي.*اصول.*ثابت|net.*fixed.*asset/.test(norm)) return p2.netFixedAssets;
  if (/اجمالي.*اصول|مجموع.*اصول|total.*asset/.test(norm)) return p2.totalAssets;
  if (/اجمالي.*خصوم.*حقوق|اجمالي.*التزامات.*حقوق|total.*liabilit.*equity/.test(norm)) {
    return p2.totalLiabilitiesAndEquity;
  }
  if (/اجمالي.*خصوم|اجمالي.*التزامات|مجموع.*خصوم|total.*liabilit/.test(norm)) {
    return p2.totalLiabilities;
  }
  if (/اجمالي.*حقوق|مجموع.*حقوق|total.*equity/.test(norm)) return p2.totalEquity;
  return null;
}

function addPreservedDetailsSheet(
  wb: ExcelJS.Workbook,
  sheetTitle: string,
  bannerText: string,
  headers: string[],
  rows: (string | number)[][]
) {
  const existing = wb.getWorksheet(sheetTitle);
  const name = existing ? `${sheetTitle}_2` : sheetTitle;
  const ws = wb.addWorksheet(name);
  ws.views = [{ rightToLeft: true, showGridLines: true }];
  const lastColLetter = ws.getColumn(Math.max(headers.length, 3)).letter;
  ws.mergeCells(`A1:${lastColLetter}1`);
  const titleCell = ws.getCell('A1');
  titleCell.value = bannerText;
  titleCell.font = { name: 'Cairo', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1F3A' } };
  titleCell.alignment = { horizontal: 'right', vertical: 'middle' };
  ws.getRow(1).height = 28;

  headers.forEach((h, i) => {
    const c = ws.getCell(3, i + 1);
    c.value = h;
    c.font = { name: 'Cairo', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A5F' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });
  ws.columns = headers.map((_, i) => ({ width: i === 0 ? 42 : 22 }));

  rows.forEach((rVals, rIdx) => {
    const row = ws.getRow(4 + rIdx);
    rVals.forEach((v, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = v;
      if (typeof v === 'number') cell.numFmt = '#,##0.00';
      if (rIdx % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      };
    });
  });
}

export async function buildIncomeWorkbookFromTemplate(
  templateBuffer: ArrayBuffer,
  p1: Pipeline1Output,
  periodLabel: string
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer.slice(0));

  const matchedLineIds = new Set<string>();
  const lineNormMap = p1.lines.map((l) => ({
    line: l,
    norm: normalizeArabicLabel(l.label),
  }));
  const catNormMap: { cat: IncomeCategory; norm: string; curr: number; prev: number }[] =
    p1.grouped.map((g) => ({
      cat: g.category,
      norm: normalizeArabicLabel(g.labelAr),
      curr: g.currentAmount,
      prev: g.previousAmount,
    }));

  // Replace placeholder {{PERIOD}} if present, and populate matching rows across template sheets
  for (const ws of wb.worksheets) {
    ws.views = [{ rightToLeft: true, showGridLines: true }];
    const { headerRow, labelCol, currentCol, previousCol } = findTemplateHeaderAndCols(ws);

    // Update period label tokens anywhere in header area
    for (let r = 1; r <= Math.min(ws.rowCount, headerRow + 1); r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= Math.max(ws.columnCount, row.cellCount, 1); c++) {
        const cell = row.getCell(c);
        if (typeof cell.value === 'string' && cell.value.includes('{{PERIOD}}')) {
          cell.value = cell.value.replace(/\{\{PERIOD\}\}/g, periodLabel);
        }
      }
    }

    for (let r = headerRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const lbl = getRowLabelText(row, labelCol);
      if (!lbl) continue;
      const norm = normalizeArabicLabel(lbl);
      if (!norm) continue;

      // 1) Exact match to an individual line item
      const exactLine = lineNormMap.find((x) => x.norm === norm);
      if (exactLine) {
        setCellNumberPreservingFormula(row.getCell(currentCol), exactLine.line.currentAmount);
        if (previousCol > 0) {
          setCellNumberPreservingFormula(row.getCell(previousCol), exactLine.line.previousAmount);
        }
        matchedLineIds.add(exactLine.line.id);
        continue;
      }

      // 2) Summary total row (preserves template formulas!)
      const sumMatch = matchIncomeSummaryValue(norm, p1);
      if (sumMatch) {
        setCellNumberPreservingFormula(row.getCell(currentCol), sumMatch.current);
        if (previousCol > 0 && sumMatch.previous !== undefined) {
          setCellNumberPreservingFormula(row.getCell(previousCol), sumMatch.previous);
        }
        continue;
      }

      // 3) Category / grouped row match
      const catMatch = catNormMap.find(
        (c) => c.norm === norm || norm.includes(c.norm) || c.norm.includes(norm)
      );
      if (catMatch) {
        setCellNumberPreservingFormula(row.getCell(currentCol), catMatch.curr);
        if (previousCol > 0) {
          setCellNumberPreservingFormula(row.getCell(previousCol), catMatch.prev);
        }
        p1.lines
          .filter((l) => l.category === catMatch.cat)
          .forEach((l) => matchedLineIds.add(l.id));
      }
    }
  }

  // Always attach full itemized breakdown & highlight any extra items not found directly in the template
  const extraLines = p1.lines.filter((l) => !matchedLineIds.has(l.id));
  if (extraLines.length > 0) {
    addPreservedDetailsSheet(
      wb,
      'بنود_إضافية_مكتشفة',
      `بنود قائمة الدخل الإضافية غير الموجودة في النموذج الأساسي — الفترة: ${periodLabel}`,
      ['البند الإضافي', 'التصنيف المحاسبي', 'الشهر الحالي', 'الشهر السابق'],
      extraLines.map((l) => [
        l.label,
        INCOME_CATEGORY_LABELS[l.category],
        l.currentAmount,
        l.previousAmount,
      ])
    );
  }
  if (p1.lines.length > 0) {
    addPreservedDetailsSheet(
      wb,
      'تفاصيل_بنود_الدخل',
      `كافة تفاصيل بنود قائمة الدخل المستوردة — الفترة: ${periodLabel}`,
      ['البند الأصلي', 'التصنيف في الراجعة', 'الشهر الحالي', 'الشهر السابق'],
      p1.lines.map((l) => [
        l.label,
        INCOME_CATEGORY_LABELS[l.category],
        l.currentAmount,
        l.previousAmount,
      ])
    );
  }

  return wb;
}

export async function buildBalanceWorkbookFromTemplate(
  templateBuffer: ArrayBuffer,
  p2: Pipeline2Output,
  periodLabel: string
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer.slice(0));

  const categoryTotals: Record<BalanceCategory, number> = {
    current_asset_cash: p2.cashAndBanks,
    current_asset_cb: p2.centralBankBalances,
    current_asset_receivables: p2.receivables,
    investment_asset: p2.investments,
    fixed_asset_gross: p2.grossFixedAssets,
    accumulated_depreciation: p2.accumulatedDepreciation,
    other_asset: p2.otherAssets,
    current_liability: p2.currentLiabilities,
    provisions_liability: p2.provisionsLiabilities,
    long_term_liability: p2.longTermLiabilities,
    other_liability: p2.otherLiabilities,
    capital: p2.paidUpCapital,
    reserves: p2.reserves,
    retained_earnings: p2.retainedEarnings,
    period_profit: p2.periodProfit,
  };

  const matchedLineIds = new Set<string>();
  const lineNormMap = p2.lines.map((l) => ({
    line: l,
    norm: normalizeArabicLabel(l.label),
  }));
  const catNormMap = (Object.entries(BALANCE_CATEGORY_LABELS) as [BalanceCategory, string][]).map(
    ([cat, labelAr]) => ({
      cat,
      norm: normalizeArabicLabel(labelAr),
      amount: categoryTotals[cat],
    })
  );

  for (const ws of wb.worksheets) {
    ws.views = [{ rightToLeft: true, showGridLines: true }];
    const { headerRow, labelCol, currentCol } = findTemplateHeaderAndCols(ws);

    for (let r = 1; r <= Math.min(ws.rowCount, headerRow + 1); r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= Math.max(ws.columnCount, row.cellCount, 1); c++) {
        const cell = row.getCell(c);
        if (typeof cell.value === 'string' && cell.value.includes('{{PERIOD}}')) {
          cell.value = cell.value.replace(/\{\{PERIOD\}\}/g, periodLabel);
        }
      }
    }

    for (let r = headerRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const lbl = getRowLabelText(row, labelCol);
      if (!lbl) continue;
      const norm = normalizeArabicLabel(lbl);
      if (!norm) continue;

      const exactLine = lineNormMap.find((x) => x.norm === norm);
      if (exactLine) {
        setCellNumberPreservingFormula(row.getCell(currentCol), exactLine.line.amount);
        matchedLineIds.add(exactLine.line.id);
        continue;
      }

      const sumMatch = matchBalanceSummaryValue(norm, p2);
      if (sumMatch !== null) {
        setCellNumberPreservingFormula(row.getCell(currentCol), sumMatch);
        continue;
      }

      const catMatch = catNormMap.find(
        (c) => c.norm === norm || norm.includes(c.norm) || c.norm.includes(norm)
      );
      if (catMatch) {
        setCellNumberPreservingFormula(row.getCell(currentCol), catMatch.amount);
        p2.lines
          .filter((l) => l.category === catMatch.cat)
          .forEach((l) => matchedLineIds.add(l.id));
      }
    }
  }

  const extraLines = p2.lines.filter((l) => !matchedLineIds.has(l.id));
  if (extraLines.length > 0) {
    addPreservedDetailsSheet(
      wb,
      'بنود_إضافية_مكتشفة',
      `بنود الميزانية / المركز المالي الإضافية غير الموجودة في النموذج الأساسي — الفترة: ${periodLabel}`,
      ['البند الإضافي', 'الكتلة المحاسبية', 'الرصيد'],
      extraLines.map((l) => [l.label, BALANCE_CATEGORY_LABELS[l.category], l.amount])
    );
  }
  if (p2.lines.length > 0) {
    addPreservedDetailsSheet(
      wb,
      'تفاصيل_بنود_الميزانية',
      `كافة تفاصيل بنود الميزانية / المركز المالي المستوردة — الفترة: ${periodLabel}`,
      ['البند الأصلي', 'التصنيف في الراجعة', 'الرصيد'],
      p2.lines.map((l) => [l.label, BALANCE_CATEGORY_LABELS[l.category], l.amount])
    );
  }

  return wb;
}

export async function buildPayrollWorkbookFromTemplate(
  templateBuffer: ArrayBuffer,
  p4: Pipeline4Output,
  settings: PayrollSettings,
  yearLabel: string
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer.slice(0));

  const ws = wb.worksheets[0];
  if (!ws) throw new Error('نموذج المرتبات فارغ.');
  ws.views = [{ rightToLeft: true, showGridLines: true }];

  // Locate header row in template
  let headerRowNum = 1;
  let bestScore = -1;
  for (let r = 1; r <= Math.min(ws.rowCount, 25); r++) {
    const row = ws.getRow(r);
    let score = 0;
    const maxC = Math.max(ws.columnCount, row.cellCount, 1);
    for (let c = 1; c <= maxC; c++) {
      const txt = String(row.getCell(c).value ?? '').toLowerCase();
      if (/اسم|name/.test(txt)) score += 3;
      if (/أساسي|اساسي|basic/.test(txt)) score += 3;
      if (/درج|grade|ضياف|سكن|مهني|غلاء|جمل|مرتب|total/.test(txt)) score += 1;
    }
    if (score > bestScore) {
      bestScore = score;
      headerRowNum = r;
    }
  }

  const headerRow = ws.getRow(headerRowNum);
  const existingColCount = Math.max(ws.columnCount, headerRow.cellCount, 1);
  const headerTexts: string[] = [];
  for (let c = 1; c <= existingColCount; c++) {
    headerTexts.push(getRowLabelText(headerRow, c));
  }

  // Sample style from first data row right beneath the header
  const sampleDataRow = ws.getRow(headerRowNum + 1);
  const cloneCellStyle = (src: ExcelJS.Cell, dest: ExcelJS.Cell) => {
    if (src.font) dest.font = { ...src.font };
    if (src.fill) dest.fill = { ...src.fill } as ExcelJS.Fill;
    if (src.border) dest.border = { ...src.border };
    if (src.alignment) dest.alignment = { ...src.alignment };
  };

  // Discover any extra custom numeric/meta columns not already in the template header
  const normHeaders = headerTexts.map(normalizeArabicLabel);
  const extraMetaKeys = Array.from(
    new Set(
      p4.rows.flatMap((r) => (r.raw.extraMeta ? Object.keys(r.raw.extraMeta) : []))
    )
  );
  const colGetters: {
    colIdx: number;
    label: string;
    getVal: (row: Pipeline4Output['rows'][number], seq: number) => string | number;
    isNumeric: boolean;
  }[] = [];

  headerTexts.forEach((lbl, idx) => {
    const colIdx = idx + 1;
    const low = lbl.toLowerCase();
    const customMatch = settings.customColumns.find(
      (cc) => normalizeArabicLabel(cc.label) === normHeaders[idx]
    );
    if (customMatch) {
      colGetters.push({
        colIdx,
        label: lbl,
        getVal: (r) => r.customValues[customMatch.id] ?? 0,
        isNumeric: true,
      });
    } else if (/^(م|#|تسلسل|no\.?)$/.test(low.trim())) {
      colGetters.push({ colIdx, label: lbl, getVal: (_r, seq) => seq, isNumeric: false });
    } else if (/ولاي|فرع|موقع|branch|state/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.raw.branch, isNumeric: false });
    } else if (/اسم|موظف|name/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.raw.name, isNumeric: false });
    } else if (/درج|grade/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.raw.grade, isNumeric: false });
    } else if (/بعد\s*العلاو|after\s*inc|الاساسي\s*الجديد|أساسي\s*جديد/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.basicAfterIncrement, isNumeric: true });
    } else if (/علاو|زياد|increment/.test(low) && !/أطفال|اطفال|عائل|child|family/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.increment, isNumeric: true });
    } else if (/أساسي|اساسي|basic/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.raw.basic, isNumeric: true });
    } else if (/ضياف|hosp/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.hospitality, isNumeric: true });
    } else if (/سكن|hous/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.housing, isNumeric: true });
    } else if (/مهني|prof/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.professional, isNumeric: true });
    } else if (/ميل|مواصل|ترحيل|mile/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.mileage, isNumeric: true });
    } else if (/غلاء|معيش|cost/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.costOfLiving, isNumeric: true });
    } else if (/مصاريف|نفق|exp/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.expenses, isNumeric: true });
    } else if (/أطفال|اطفال|child/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.childrenAllowance, isNumeric: true });
    } else if (/عائل|family/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.familyAllowance, isNumeric: true });
    } else if (/إضاف|اضاف|extra/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.extraAllowances, isNumeric: true });
    } else if (/جمل|إجمالي.*شهر|اجمالي.*شهر|مرتب.*شهر|monthly/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.monthlyTotal, isNumeric: true });
    } else if (/تكلف.*شامل|comprehensive/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.comprehensiveAnnualCost, isNumeric: true });
    } else if (/بدل\s*اللبس|لبس|clothing/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.clothingAllowance, isNumeric: true });
    } else if (/مكاف|منح|bonus/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.annualBonus, isNumeric: true });
    } else if (/سنوي|annual/.test(low)) {
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.annualTotal, isNumeric: true });
    } else {
      const metaKey = extraMetaKeys.find((mk) => normalizeArabicLabel(mk) === normHeaders[idx]);
      if (metaKey) {
        colGetters.push({
          colIdx,
          label: lbl,
          getVal: (r) => r.raw.extraMeta?.[metaKey] ?? '',
          isNumeric: false,
        });
      }
    }
  });

  // Append any custom/extra columns & totals NOT already present in the template header!
  let nextCol = existingColCount + 1;
  const ensureColumn = (
    label: string,
    alreadyTest: (l: string) => boolean,
    getVal: (row: Pipeline4Output['rows'][number], seq: number) => string | number,
    isNumeric: boolean
  ) => {
    if (colGetters.some((g) => alreadyTest(g.label))) return;
    const hCell = headerRow.getCell(nextCol);
    hCell.value = label;
    cloneCellStyle(headerRow.getCell(Math.max(1, existingColCount)), hCell);
    colGetters.push({ colIdx: nextCol, label, getVal, isNumeric });
    ws.getColumn(nextCol).width = Math.max(16, label.length + 5);
    nextCol++;
  };

  for (const cc of settings.customColumns) {
    ensureColumn(
      cc.label,
      (l) => normalizeArabicLabel(l) === normalizeArabicLabel(cc.label),
      (r) => r.customValues[cc.id] ?? 0,
      true
    );
  }
  for (const mk of extraMetaKeys) {
    ensureColumn(
      mk,
      (l) => normalizeArabicLabel(l) === normalizeArabicLabel(mk),
      (r) => r.raw.extraMeta?.[mk] ?? '',
      false
    );
  }
  ensureColumn(
    'العلاوة (الزيادة)',
    (l) => /علاو|زياد|increment/i.test(l) && !/أطفال|اطفال|عائل|بعد/i.test(l),
    (r) => r.increment,
    true
  );
  ensureColumn(
    'الأساسي بعد العلاوة',
    (l) => /بعد\s*العلاو|after\s*inc|جديد/i.test(l),
    (r) => r.basicAfterIncrement,
    true
  );
  ensureColumn(
    'جملة المرتب الشهري',
    (l) => /جمل|شهر|monthly/i.test(l),
    (r) => r.monthlyTotal,
    true
  );
  ensureColumn(
    'الإجمالي السنوي',
    (l) => /سنوي|annual/i.test(l) && !/شامل|مكاف/i.test(l),
    (r) => r.annualTotal,
    true
  );
  ensureColumn(
    'بدل اللبس',
    (l) => /لبس|clothing/i.test(l),
    (r) => r.clothingAllowance,
    true
  );
  ensureColumn(
    'التكلفة السنوية الشاملة',
    (l) => /شامل|comprehensive/i.test(l),
    (r) => r.comprehensiveAnnualCost,
    true
  );

  // Clear old placeholder rows beneath headerRowNum safely
  for (let r = headerRowNum + 1; r <= ws.rowCount; r++) {
    const oldRow = ws.getRow(r);
    for (let c = 1; c < nextCol; c++) {
      oldRow.getCell(c).value = null;
    }
  }

  // Write updated employee rows preserving template styling
  const startRow = headerRowNum + 1;
  p4.rows.forEach((empRow, idx) => {
    const destRow = ws.getRow(startRow + idx);
    for (const g of colGetters) {
      const destCell = destRow.getCell(g.colIdx);
      const val = g.getVal(empRow, idx + 1);
      destCell.value = val;
      cloneCellStyle(sampleDataRow.getCell(Math.min(g.colIdx, existingColCount)), destCell);
      if (g.isNumeric) destCell.numFmt = '#,##0.00';
      if (idx % 2 === 1 && !destCell.fill) {
        destCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
    }
  });

  // Grand Total row with live SUM formulas
  const endDataRow = startRow + Math.max(p4.rows.length - 1, 0);
  const totalRow = ws.getRow(startRow + p4.rows.length);
  const nameCol = colGetters.find((g) => /اسم|name/i.test(g.label))?.colIdx ?? 2;
  totalRow.getCell(nameCol).value = `الإجمالي العام (${p4.grandTotals.employeeCount} موظف) — زيادة ${settings.ratePercent}%`;
  for (const g of colGetters) {
    const cell = totalRow.getCell(g.colIdx);
    if (g.isNumeric && p4.rows.length > 0) {
      const letter = ws.getColumn(g.colIdx).letter;
      cell.value = { formula: `SUM(${letter}${startRow}:${letter}${endDataRow})` };
      cell.numFmt = '#,##0.00';
    }
    cell.font = { name: 'Cairo', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1F3A' } };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF0B1F3A' } },
      bottom: { style: 'double', color: { argb: 'FF0B1F3A' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  }

  // Also add linked Human Capital summary sheet
  addPreservedDetailsSheet(
    wb,
    'العنصر_البشري',
    `ملخص العنصر البشري — المرتبات المعدلة (${yearLabel}) · نسبة الزيادة: ${settings.ratePercent}%`,
    ['الولاية / الفرع', 'عدد الموظفين', 'المرتب الشهري', 'الإجمالي السنوي', 'بدل اللبس', 'المكافآت السنوية', 'التكلفة السنوية الشاملة'],
    p4.humanCapitalTable.map((hc) => [
      hc.branch,
      hc.employeeCount,
      hc.monthlyPayroll,
      hc.annualPayroll,
      hc.clothingAllowance,
      hc.annualBonus,
      hc.comprehensiveAnnualCost,
    ])
  );

  return wb;
}

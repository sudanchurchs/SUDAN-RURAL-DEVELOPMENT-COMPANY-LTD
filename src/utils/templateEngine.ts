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
function isStructuralFormula(cell: ExcelJS.Cell): boolean {
  const v = cell.value;
  if (!v || typeof v !== 'object') return false;
  const f = 'formula' in v ? String(v.formula ?? '') : 'sharedFormula' in v ? String(v.sharedFormula ?? '') : '';
  if (!f) return false;
  // A literal constant like "=1000000" (no cell reference or function) is NOT a structural formula!
  if (/^[0-9.,+\-*/()\s]+$/.test(f)) return false;
  return true;
}

function isCrossSheetRefFormula(cell: ExcelJS.Cell): boolean {
  const v = cell.value;
  if (!v || typeof v !== 'object' || !('formula' in v)) return false;
  return String(v.formula ?? '').includes('!');
}

function setCellNumberPreservingFormula(cell: ExcelJS.Cell, value: number) {
  const rounded = Math.round((Number.isFinite(value) ? value : 0) * 100) / 100;
  if (isStructuralFormula(cell)) {
    const v = cell.value as { formula?: string; sharedFormula?: string; result?: unknown };
    cell.value = { ...v, result: rounded } as ExcelJS.CellValue;
    return;
  }
  cell.value = rounded;
}

function setFormulaWithResult(cell: ExcelJS.Cell, formula: string, result: number) {
  const rounded = Math.round((Number.isFinite(result) ? result : 0) * 100) / 100;
  cell.value = { formula, result: rounded } as ExcelJS.CellValue;
  cell.numFmt = '#,##0.00';
}

function findTemplateHeaderAndCols(ws: ExcelJS.Worksheet): {
  headerRow: number;
  codeCol: number;
  labelCol: number;
  currentCol: number;
  previousCol: number;
} {
  let bestRow = 1;
  let bestScore = -1;
  let bestCodeCol = 0;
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
    const codeIdx = texts.findIndex((t) => /^(الرمز|رمز|كود|code|account\s*code)$/.test(t));
    const labelIdx = texts.findIndex((t) =>
      /بند|بنود|بيان|حساب|وصف|اسم|item|description|account|label/.test(t) &&
      !/مؤسس|تاريخ/.test(t)
    );
    const currIdx = texts.findIndex(
      (t, i) =>
        i !== labelIdx &&
        i !== codeIdx &&
        /حالي|مبلغ|مبالغ|رصيد|قيمة|فعل|current|amount|balance|2026|2027|total/.test(t)
    );
    const prevIdx = texts.findIndex(
      (t, i) => i !== labelIdx && i !== currIdx && i !== codeIdx && /سابق|مقارن|previous|prior|2025/.test(t)
    );
    const score =
      (codeIdx >= 0 ? 1 : 0) +
      (labelIdx >= 0 ? 2 : 0) +
      (currIdx >= 0 ? 2 : 0) +
      (prevIdx >= 0 ? 1 : 0);
    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
      bestCodeCol = codeIdx >= 0 ? codeIdx + 1 : 0;
      bestLabelCol = labelIdx >= 0 ? labelIdx + 1 : 1;
      bestCurrCol = currIdx >= 0 ? currIdx + 1 : bestLabelCol + 1;
      bestPrevCol = prevIdx >= 0 ? prevIdx + 1 : 0;
    }
  }

  return {
    headerRow: bestRow,
    codeCol: bestCodeCol,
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

function mapIncomeLineToCbsCode(label: string, category: IncomeCategory): string {
  const n = normalizeArabicLabel(label);
  // 1. Strict revenue routing FIRST so labels like "إيراد رسوم إدارية" NEVER fall into expense code 4120!
  if (category === 'operating_revenue' || category === 'investment_revenue' || category === 'other_revenue') {
    if (/مرابح/.test(n)) return '3110';
    if (/سلم/.test(n)) return '3120';
    if (/استصناع|مقاول/.test(n)) return '3130';
    if (/مضارب/.test(n)) return '3140';
    if (/مشارك/.test(n)) return '3150';
    if (/اجار/.test(n)) return '3160';
    if (/مكاسب راس مال|ارباح بيع اصول/.test(n)) return '3500';
    if (/معدوم.*مسترد/.test(n)) return '3600';
    if (/مخصص.*مسترد/.test(n)) return '3700';
    if (category === 'other_revenue') return '3800';
    return '3170';
  }
  // 2. Financing costs & bank commissions
  if (/ارباح مدفوع/.test(n) || (category === 'direct_cost' && /مضارب|مشارك|ودائع|استثمار/.test(n))) return '3200';
  if (/عمولات مصرف/.test(n)) return '3300';
  // 3. Employee expenses (including Eid bonuses "منحة العيدين") BEFORE external grants (4800)
  if (/عاملين|موظف|مرتب|رواتب|اجور|بدل|مزايا|منحه العيد|العيدين/.test(n) || category === 'payroll_expense') return '4110';
  if (/اطفاء|اطفاءات/.test(n)) return '4150';
  if (/اهلاك|استهلاك/.test(n) || category === 'depreciation') return '4140';
  if (/مخصص/.test(n) || category === 'provisions') return '4160';
  if (/جزاء|غرام/.test(n)) return '4170';
  if (/زكاه|زكا|ضريب|ضرائب/.test(n) || category === 'tax_zakat') return '4600';
  if (/منح|تبرع/.test(n) && !/عيد|عاملين|موظف/.test(n)) return '4800';
  if (/اداري|عمومي/.test(n) || category === 'admin_expense') return '4120';
  if (/مصروفات التمويل|تكلفه التمويل|وثائق تامين/.test(n) || category === 'direct_cost') return '4130';
  return '4180';
}

function mapBalanceLineToCbsKey(label: string, category: BalanceCategory): string {
  const n = normalizeArabicLabel(label);
  // Liabilities / Equity first where names collide
  if (category === 'accumulated_depreciation' || /مجمع.*اهلاك|مجمع.*استهلاك|استهلاك متراكم/.test(n)) return '2440';
  if (category === 'capital' || /راس مال|راس المال/.test(n)) return '2810';
  if (/علاوه اصدار/.test(n)) return '2820';
  if (category === 'retained_earnings' || /متراكم|مرحل|مدور|مبقا/.test(n)) return '2830';
  if (/احتياطي راس المال/.test(n)) return '2840';
  if (/احتياطي عام/.test(n)) return '2850';
  if (/اعاده تقييم اصول/.test(n)) return '2870_reval';
  if (/نقد اجنبي/.test(n) && /احتياطي/.test(n)) return '2870_fx';
  if (category === 'reserves') return '2860';
  if (category === 'period_profit') return '2740';

  if (category === 'current_asset_cash') {
    if (/طريق/.test(n)) return '1020';
    if (/خزين|صندوق|عهدة نثرية/.test(n)) return '1010';
    return '1030';
  }
  if (category === 'current_asset_cb') return '1040';
  if (category === 'investment_asset' || (category === 'current_asset_receivables' && /مرابح|سلم|استصناع|مضارب|مشارك|اجار|تمويل/.test(n))) {
    if (/سلم/.test(n)) return '1121';
    if (/استصناع|مقاول/.test(n)) return '1131';
    if (/مضارب/.test(n)) return '1141';
    if (/مشارك/.test(n)) return '1151';
    if (/اجار/.test(n)) return '1161';
    if (/قرض حسن/.test(n)) return '1171';
    return '1111';
  }
  if (category === 'current_asset_receivables') {
    if (/ايراد.*مستحق/.test(n)) return '1310';
    if (/مقدم/.test(n)) return '1320';
    if (/جاري.*رئاس|فروع/.test(n)) return '1330';
    if (/سلفي|عامل/.test(n)) return '1340';
    return '1350';
  }
  if (category === 'fixed_asset_gross') {
    if (/اراضي|ارض/.test(n)) return '1510';
    if (/مباني|مبني|عقار/.test(n)) return '1520';
    if (/سيار|مركب|نقل/.test(n)) return '1530';
    if (/اثاث/.test(n)) return '1540';
    if (/تحت التاسيس|تحت التنفيذ/.test(n)) return '1550';
    if (/اجهز|الكترون|معدات|حاسوب|الات/.test(n)) return '1560_equip';
    return '1560_other';
  }
  if (category === 'other_asset') {
    if (/برمجي|نظم/.test(n)) return '1410';
    if (/غير ملموس/.test(n)) return '1420';
    return '1350';
  }
  if (category === 'provisions_liability') {
    if (/عادي/.test(n)) return '2410';
    if (/متعثر|ديون|تمويل/.test(n)) return '2420';
    if (/ضريب|زكا/.test(n)) return '2430';
    if (/بعد الخدم|مكافاه/.test(n)) return '2450';
    return '2460';
  }
  if (category === 'long_term_liability') {
    if (/مضارب|مشارك/.test(n) && /مركزي/.test(n)) return '2310';
    if (/تيسير/.test(n) && /غير/.test(n)) return '2322';
    if (/مضارب|مشارك/.test(n)) return '2321';
    if (/قرض|قروض/.test(n)) return '2120_local';
    return '2322';
  }
  if (category === 'current_liability') {
    if (/ادخار اجباري/.test(n)) return '2010';
    if (/ادخار/.test(n)) return '2020';
    if (/ارباح مؤجل/.test(n)) return '2500';
    if (/مستحق/.test(n) && /ارباح/.test(n)) return '2712';
    if (/مصروف.*مستحق/.test(n)) return '2720';
    if (/جاري.*رئاس|فروع/.test(n)) return '2730';
    return '2600';
  }
  return '2750';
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
  if (/اجمالي.*مصروف|مجموع.*مصروف|مصروفات.*تشغيل|total.*exp/.test(norm)) {
    return { current: p1.totalOpexAndAdmin };
  }
  if (/صافي.*ربح.*قبل|قبل.*ضريب|قبل.*الزكا|profit.*before.*tax/.test(norm)) {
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
  if (/اجمالي.*خصوم.*حقوق|اجمالي.*التزامات.*حقوق|اجمالي.*التزامات|total.*liabilit.*equity/.test(norm)) {
    return p2.totalLiabilitiesAndEquity;
  }
  if (/اجمالي.*خصوم|مجموع.*خصوم|total.*liabilit/.test(norm)) {
    return p2.totalLiabilities;
  }
  if (/اجمالي.*حقوق|مجموع.*حقوق|حقوق.*ملكي|total.*equity/.test(norm)) return p2.totalEquity;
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

  // Bucket every single imported line into its exact Central Bank of Sudan return code (3110..4800)
  const codeTotals = new Map<string, { curr: number; prev: number }>();
  const lineMappedCodes = new Map<string, string>();
  for (const l of p1.lines) {
    const code = mapIncomeLineToCbsCode(l.label, l.category);
    lineMappedCodes.set(l.id, code);
    const cur = codeTotals.get(code) ?? { curr: 0, prev: 0 };
    cur.curr += l.currentAmount;
    cur.prev += l.previousAmount;
    codeTotals.set(code, cur);
  }
  const cVal = (code: string) => codeTotals.get(code)?.curr ?? 0;

  // Precomputed CBS rollup totals so formula cached results stay 100% accurate immediately
  const r3100 = ['3110', '3120', '3130', '3140', '3150', '3160', '3170'].reduce((s, k) => s + cVal(k), 0);
  const r3400 = r3100 - cVal('3200') - cVal('3300');
  const r3000 = r3400 + cVal('3500') + cVal('3600') + cVal('3700') + cVal('3800');
  const r4100 = ['4110', '4120', '4130', '4140', '4150', '4160', '4170', '4180'].reduce((s, k) => s + cVal(k), 0);
  const r4500 = r3000 - r4100;
  const r4600 = cVal('4600');
  const r4700 = r4500 - r4600;
  const r4900 = r4700 - cVal('4800');
  const rollupByCode: Record<string, number> = {
    '3100': r3100,
    '3400': r3400,
    '3000': r3000,
    '4100': r4100,
    '4500': r4500,
    '4700': r4700,
    '4900': r4900,
  };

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

  for (const ws of wb.worksheets) {
    if (ws.rowCount === 0) continue;
    ws.views = [{ rightToLeft: true, showGridLines: true }];
    const { headerRow, codeCol, labelCol, currentCol, previousCol } = findTemplateHeaderAndCols(ws);

    // Update period tokens / metadata date row when template has CBS "تاريخ البيانات"
    for (let r = 1; r <= Math.min(ws.rowCount, headerRow + 1); r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= Math.max(ws.columnCount, row.cellCount, 1); c++) {
        const cell = row.getCell(c);
        if (typeof cell.value === 'string' && cell.value.includes('{{PERIOD}}')) {
          cell.value = cell.value.replace(/\{\{PERIOD\}\}/g, periodLabel);
        }
      }
    }
    if (codeCol > 0 && headerRow >= 3 && periodLabel) {
      const dateCell = ws.getCell(headerRow + 1, 1);
      if (!dateCell.value || String(dateCell.value).trim() === '') {
        dateCell.value = periodLabel;
      }
      const instCell = ws.getCell(headerRow + 1, 2);
      if (!instCell.value || String(instCell.value).trim() === '') {
        instCell.value = 'شركة التنمية الريفية السودانية المحدودة';
      }
    }

    const usedCbsTemplate = codeCol > 0;

    for (let r = headerRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const lbl = getRowLabelText(row, labelCol);
      const rawCode = codeCol > 0 ? String(row.getCell(codeCol).value ?? '').trim() : '';
      if (!lbl && !rawCode) continue;

      const amtCell = row.getCell(currentCol);

      // A) Exact Central Bank of Sudan code-based template (e.g. راجعة_الدخل_new.xlsx)
      if (usedCbsTemplate && /^\d{4}$/.test(rawCode)) {
        if (rawCode === '4000') continue; // Section banner "المصروفات"
        if (rawCode in rollupByCode) {
          setCellNumberPreservingFormula(amtCell, rollupByCode[rawCode]);
          continue;
        }
        const bucket = codeTotals.get(rawCode);
        // Always overwrite stale hardcoded values OR constant literal formulas like "=1000000" on leaf rows
        setCellNumberPreservingFormula(amtCell, bucket ? bucket.curr : 0);
        if (previousCol > 0) {
          setCellNumberPreservingFormula(row.getCell(previousCol), bucket ? bucket.prev : 0);
        }
        if (bucket) {
          p1.lines
            .filter((l) => lineMappedCodes.get(l.id) === rawCode)
            .forEach((l) => matchedLineIds.add(l.id));
        }
        continue;
      }

      // B) Generic non-coded custom template
      const norm = normalizeArabicLabel(lbl);
      if (!norm) continue;

      const exactLine = lineNormMap.find((x) => x.norm === norm);
      if (exactLine) {
        setCellNumberPreservingFormula(amtCell, exactLine.line.currentAmount);
        if (previousCol > 0) {
          setCellNumberPreservingFormula(row.getCell(previousCol), exactLine.line.previousAmount);
        }
        matchedLineIds.add(exactLine.line.id);
        continue;
      }

      const sumMatch = matchIncomeSummaryValue(norm, p1);
      if (sumMatch) {
        setCellNumberPreservingFormula(amtCell, sumMatch.current);
        if (previousCol > 0 && sumMatch.previous !== undefined) {
          setCellNumberPreservingFormula(row.getCell(previousCol), sumMatch.previous);
        }
        continue;
      }

      const catMatch = catNormMap.find(
        (c) => c.norm === norm || norm.includes(c.norm) || c.norm.includes(norm)
      );
      if (catMatch) {
        setCellNumberPreservingFormula(amtCell, catMatch.curr);
        if (previousCol > 0) {
          setCellNumberPreservingFormula(row.getCell(previousCol), catMatch.prev);
        }
        p1.lines
          .filter((l) => l.category === catMatch.cat)
          .forEach((l) => matchedLineIds.add(l.id));
      }
    }
  }

  const extraLines = p1.lines.filter((l) => !matchedLineIds.has(l.id));
  if (extraLines.length > 0) {
    addPreservedDetailsSheet(
      wb,
      'بنود_إضافية_مكتشفة',
      `بنود قائمة الدخل الإضافية غير الموجودة في النموذج الأساسي — الفترة: ${periodLabel}`,
      ['البند الإضافي', 'رمز الراجعة', 'التصنيف المحاسبي', 'الشهر الحالي', 'الشهر السابق'],
      extraLines.map((l) => [
        l.label,
        lineMappedCodes.get(l.id) ?? '',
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
      ['البند الأصلي', 'رمز الراجعة', 'التصنيف في الراجعة', 'الشهر الحالي', 'الشهر السابق'],
      p1.lines.map((l) => [
        l.label,
        lineMappedCodes.get(l.id) ?? '',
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

  // Bucket every single imported line into its exact CBS Balance Sheet key (handles duplicate codes 1560/2120/2870!)
  const keyTotals = new Map<string, number>();
  const lineMappedKeys = new Map<string, string>();
  for (const l of p2.lines) {
    const key = mapBalanceLineToCbsKey(l.label, l.category);
    lineMappedKeys.set(l.id, key);
    keyTotals.set(key, (keyTotals.get(key) ?? 0) + l.amount);
  }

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

  // Disambiguator for duplicate official CBS codes
  const resolveRowKey = (code: string, normLabel: string): string => {
    if (code === '1560') return /اجهز|الكترون|معدات/.test(normLabel) ? '1560_equip' : '1560_other';
    if (code === '2120') return /اجنب/.test(normLabel) ? '2120_foreign' : '2120_local';
    if (code === '2870') return /اجنب|نقد/.test(normLabel) ? '2870_fx' : '2870_reval';
    return code;
  };

  for (const ws of wb.worksheets) {
    if (ws.rowCount === 0) continue;
    ws.views = [{ rightToLeft: true, showGridLines: true }];
    const { headerRow, codeCol, labelCol, currentCol } = findTemplateHeaderAndCols(ws);
    const amtLetter = ws.getColumn(currentCol).letter;

    for (let r = 1; r <= Math.min(ws.rowCount, headerRow + 1); r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= Math.max(ws.columnCount, row.cellCount, 1); c++) {
        const cell = row.getCell(c);
        if (typeof cell.value === 'string' && cell.value.includes('{{PERIOD}}')) {
          cell.value = cell.value.replace(/\{\{PERIOD\}\}/g, periodLabel);
        }
      }
    }

    const usedCbsTemplate = codeCol > 0;
    const rowByCode = new Map<string, number>();

    // First pass: fill every leaf row accurately & record row numbers for parent rollup SUM formulas
    for (let r = headerRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const lbl = getRowLabelText(row, labelCol);
      const rawCode = codeCol > 0 ? String(row.getCell(codeCol).value ?? '').trim() : '';
      if (!lbl && !rawCode) continue;

      const norm = normalizeArabicLabel(lbl);
      const amtCell = row.getCell(currentCol);

      if (usedCbsTemplate && (/^\d{1,4}$/.test(rawCode) || /تدقيق|فرق/.test(norm))) {
        if (rawCode && !rowByCode.has(rawCode)) rowByCode.set(rawCode, r);
        if (rawCode === '1' || rawCode === '2' || /تدقيق|فرق/.test(norm)) continue;

        const isParent = new Set([
          '1000', '1100', '1110', '1120', '1130', '1140', '1150', '1160', '1170', '1180',
          '1200', '1300', '1400', '1500', '100',
          '2000', '2100', '2200', '2300', '2320', '2400', '2700', '2710', '2800', '200',
        ]).has(rawCode);
        if (isParent) continue;

        const key = resolveRowKey(rawCode, norm);
        const val = keyTotals.get(key) ?? 0;
        setCellNumberPreservingFormula(amtCell, val);
        if (keyTotals.has(key)) {
          p2.lines
            .filter((l) => lineMappedKeys.get(l.id) === key)
            .forEach((l) => matchedLineIds.add(l.id));
        }
        continue;
      }

      // Generic non-coded template
      if (!norm) continue;
      const exactLine = lineNormMap.find((x) => x.norm === norm);
      if (exactLine) {
        setCellNumberPreservingFormula(amtCell, exactLine.line.amount);
        matchedLineIds.add(exactLine.line.id);
        continue;
      }
      const sumMatch = matchBalanceSummaryValue(norm, p2);
      if (sumMatch !== null) {
        setCellNumberPreservingFormula(amtCell, sumMatch);
        continue;
      }
      const catMatch = catNormMap.find(
        (c) => c.norm === norm || norm.includes(c.norm) || c.norm.includes(norm)
      );
      if (catMatch) {
        setCellNumberPreservingFormula(amtCell, catMatch.amount);
        p2.lines
          .filter((l) => l.category === catMatch.cat)
          .forEach((l) => matchedLineIds.add(l.id));
      }
    }

    // Second pass (CBS Return Template): inject live Excel SUM formulas on EVERY parent rollup row & Audit row!
    if (usedCbsTemplate && rowByCode.size >= 10) {
      const valAt = (rNum: number): number => {
        const cv = ws.getCell(rNum, currentCol).value;
        if (typeof cv === 'number') return cv;
        if (cv && typeof cv === 'object' && 'result' in cv && typeof cv.result === 'number') return cv.result;
        return 0;
      };
      const setParentSum = (parentCode: string, childCodes: string[]) => {
        const pRow = rowByCode.get(parentCode);
        if (!pRow) return;
        const childRefs: string[] = [];
        let sum = 0;
        for (const cc of childCodes) {
          // Handle duplicate codes (e.g. 1560, 2120, 2870) by scanning matching rows
          for (let r = headerRow + 1; r <= ws.rowCount; r++) {
            const cText = String(ws.getCell(r, codeCol).value ?? '').trim();
            if (cText === cc) {
              childRefs.push(`${amtLetter}${r}`);
              sum += valAt(r);
            }
          }
        }
        if (childRefs.length > 0) {
          setFormulaWithResult(ws.getCell(pRow, currentCol), childRefs.join('+'), sum);
        }
      };

      setParentSum('1000', ['1010', '1020', '1030', '1040']);
      setParentSum('1110', ['1111', '1112', '1113', '1114', '1115']);
      setParentSum('1120', ['1121', '1122', '1123', '1124', '1125']);
      setParentSum('1130', ['1131', '1132', '1133', '1134', '1135']);
      setParentSum('1140', ['1141', '1142', '1143', '1144', '1145']);
      setParentSum('1150', ['1151', '1152', '1153', '1154', '1155']);
      setParentSum('1160', ['1161', '1162', '1163', '1164', '1165']);
      setParentSum('1170', ['1171', '1172', '1173', '1174', '1175']);
      setParentSum('1180', ['1181', '1182', '1183', '1184', '1185']);
      setParentSum('1100', ['1110', '1120', '1130', '1140', '1150', '1160', '1170', '1180']);
      setParentSum('1200', ['1210', '1220', '1230', '1240', '1250']);
      setParentSum('1300', ['1310', '1320', '1330', '1340', '1350']);
      setParentSum('1400', ['1410', '1420']);
      setParentSum('1500', ['1510', '1520', '1530', '1540', '1550', '1560']);
      setParentSum('100', ['1000', '1100', '1200', '1300', '1400', '1500']);

      setParentSum('2000', ['2010', '2020']);
      setParentSum('2100', ['2110', '2120', '2130']);
      setParentSum('2200', ['2210', '2220', '2230']);
      setParentSum('2320', ['2321', '2322']);
      setParentSum('2300', ['2310', '2320', '2330']);
      setParentSum('2400', ['2410', '2420', '2430', '2440', '2450', '2460']);
      setParentSum('2710', ['2711', '2712']);
      setParentSum('2700', ['2710', '2720', '2730', '2740', '2750']);
      setParentSum('2800', ['2810', '2820', '2830', '2840', '2850', '2860', '2870']);
      setParentSum('200', ['2000', '2100', '2200', '2300', '2400', '2500', '2600', '2700', '2800']);

      // Audit row: إجمالي الأصول - إجمالي الالتزامات وحقوق الملكية = 0.00
      const aRow = rowByCode.get('100');
      const lRow = rowByCode.get('200');
      if (aRow && lRow) {
        for (let r = headerRow + 1; r <= ws.rowCount; r++) {
          const n = normalizeArabicLabel(getRowLabelText(ws.getRow(r), labelCol));
          if (/تدقيق|فرق/.test(n)) {
            const diffVal = valAt(aRow) - valAt(lRow);
            setFormulaWithResult(ws.getCell(r, currentCol), `${amtLetter}${aRow}-${amtLetter}${lRow}`, diffVal);
            break;
          }
        }
      }
    }
  }

  const extraLines = p2.lines.filter((l) => !matchedLineIds.has(l.id));
  if (extraLines.length > 0) {
    addPreservedDetailsSheet(
      wb,
      'بنود_إضافية_مكتشفة',
      `بنود الميزانية / المركز المالي الإضافية غير الموجودة في النموذج الأساسي — الفترة: ${periodLabel}`,
      ['البند الإضافي', 'رمز الراجعة', 'الكتلة المحاسبية', 'الرصيد'],
      extraLines.map((l) => [
        l.label,
        lineMappedKeys.get(l.id) ?? '',
        BALANCE_CATEGORY_LABELS[l.category],
        l.amount,
      ])
    );
  }
  if (p2.lines.length > 0) {
    addPreservedDetailsSheet(
      wb,
      'تفاصيل_بنود_الميزانية',
      `كافة تفاصيل بنود الميزانية / المركز المالي المستوردة — الفترة: ${periodLabel}`,
      ['البند الأصلي', 'رمز الراجعة', 'التصنيف في الراجعة', 'الرصيد'],
      p2.lines.map((l) => [
        l.label,
        lineMappedKeys.get(l.id) ?? '',
        BALANCE_CATEGORY_LABELS[l.category],
        l.amount,
      ])
    );
  }

  return wb;
}

function appendRecalculatedPayrollSheet(
  wb: ExcelJS.Workbook,
  sheetName: string,
  title: string,
  rows: Pipeline4Output['rows'],
  settings: PayrollSettings
) {
  const safeName = wb.getWorksheet(sheetName) ? `${sheetName}_جديد` : sheetName;
  const ws = wb.addWorksheet(safeName);
  ws.views = [{ rightToLeft: true, showGridLines: true }];

  const extraMetaKeys = Array.from(
    new Set(rows.flatMap((r) => (r.raw.extraMeta ? Object.keys(r.raw.extraMeta) : [])))
  ).filter((k) => !settings.customColumns.some((cc) => normalizeArabicLabel(cc.label) === normalizeArabicLabel(k)));

  const cols: { label: string; isNum: boolean; get: (r: Pipeline4Output['rows'][number], i: number) => string | number }[] = [
    { label: 'م', isNum: false, get: (_r, i) => i + 1 },
    { label: 'الولاية / الفرع', isNum: false, get: (r) => r.raw.branch },
    { label: 'اسم الموظف', isNum: false, get: (r) => r.raw.name },
    { label: 'الدرجة', isNum: false, get: (r) => r.raw.grade },
    { label: 'الأساسي', isNum: true, get: (r) => r.raw.basic },
    { label: 'العلاوة / الزيادة', isNum: true, get: (r) => r.increment },
    { label: 'الأساسي بعد الزيادة', isNum: true, get: (r) => r.basicAfterIncrement },
    { label: 'الضيافة', isNum: true, get: (r) => r.hospitality },
    { label: 'السكن', isNum: true, get: (r) => r.housing },
    { label: 'المهنية', isNum: true, get: (r) => r.professional },
    { label: 'الميل', isNum: true, get: (r) => r.mileage },
    { label: 'غلاء المعيشة', isNum: true, get: (r) => r.costOfLiving },
    { label: 'المصاريف', isNum: true, get: (r) => r.expenses },
    { label: 'الأطفال', isNum: true, get: (r) => r.childrenAllowance },
    { label: 'العائلية', isNum: true, get: (r) => r.familyAllowance },
    { label: 'بدلات إضافية', isNum: true, get: (r) => r.extraAllowances },
    ...settings.customColumns.map((cc) => ({
      label: cc.label,
      isNum: true,
      get: (r: Pipeline4Output['rows'][number]) => r.customValues[cc.id] ?? 0,
    })),
    ...extraMetaKeys.map((mk) => ({
      label: mk,
      isNum: false,
      get: (r: Pipeline4Output['rows'][number]) => r.raw.extraMeta?.[mk] ?? '',
    })),
    { label: 'جملة المرتب الشهري', isNum: true, get: (r) => r.monthlyTotal },
    { label: 'الإجمالي السنوي', isNum: true, get: (r) => r.annualTotal },
    { label: 'بدل اللبس', isNum: true, get: (r) => r.clothingAllowance },
    { label: 'المكافآت السنوية', isNum: true, get: (r) => r.annualBonus },
    { label: 'التكلفة السنوية الشاملة', isNum: true, get: (r) => r.comprehensiveAnnualCost },
  ];

  const lastLetter = ws.getColumn(cols.length).letter;
  ws.mergeCells(`A1:${lastLetter}1`);
  const t = ws.getCell('A1');
  t.value = title;
  t.font = { name: 'Cairo', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1F3A' } };
  t.alignment = { horizontal: 'right', vertical: 'middle' };
  ws.getRow(1).height = 28;

  cols.forEach((c, i) => {
    const cell = ws.getCell(3, i + 1);
    cell.value = c.label;
    cell.font = { name: 'Cairo', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A5F' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });
  ws.columns = cols.map((c) => ({ width: c.label.includes('اسم') ? 28 : Math.max(14, c.label.length + 4) }));

  const startRow = 4;
  rows.forEach((r, idx) => {
    const er = ws.getRow(startRow + idx);
    cols.forEach((c, ci) => {
      const cell = er.getCell(ci + 1);
      cell.value = c.get(r, idx);
      if (c.isNum) cell.numFmt = '#,##0.00';
      if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      };
    });
  });

  if (rows.length > 0) {
    const endRow = startRow + rows.length - 1;
    const tot = ws.getRow(endRow + 1);
    tot.getCell(3).value = `الإجمالي العام (${rows.length} موظف) — نسبة الزيادة ${settings.ratePercent}%`;
    cols.forEach((c, ci) => {
      const cell = tot.getCell(ci + 1);
      if (c.isNum) {
        const ltr = ws.getColumn(ci + 1).letter;
        const sum = rows.reduce((s, r, idx) => s + Number(c.get(r, idx) || 0), 0);
        setFormulaWithResult(cell, `SUM(${ltr}${startRow}:${ltr}${endRow})`, sum);
      }
      cell.font = { name: 'Cairo', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1F3A' } };
    });
  }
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

  // Detect whether this template is a multi-branch / formula-rich workbook (like مرتبات 2026.xlsx)
  const headerRowsFound: number[] = [];
  let formulaCount = 0;
  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    let hasName = false;
    let hasBasic = false;
    const maxC = Math.max(ws.columnCount, row.cellCount, 1);
    for (let c = 1; c <= maxC; c++) {
      const cell = row.getCell(c);
      if (isStructuralFormula(cell)) formulaCount++;
      const txt = getRowLabelText(row, c).toLowerCase();
      if (/اسم|موظف|name/.test(txt)) hasName = true;
      if (/أساسي|اساسي|basic/.test(txt)) hasBasic = true;
    }
    if (hasName && hasBasic) headerRowsFound.push(r);
  }

  const isMultiBlockOrFormulaRich = headerRowsFound.length > 1 || formulaCount >= 20;

  if (isMultiBlockOrFormulaRich) {
    // Preserve EVERY branch block, formatting, and live formula inside the user's real template!
    const empByNormName = new Map<string, Pipeline4Output['rows'][number]>();
    for (const row of p4.rows) empByNormName.set(normalizeArabicLabel(row.raw.name), row);
    const matchedEmpIds = new Set<string>();

    let colMap: { colIdx: number; label: string; norm: string }[] = [];
    for (let r = 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      if (headerRowsFound.includes(r)) {
        colMap = [];
        const maxC = Math.max(ws.columnCount, row.cellCount, 1);
        for (let c = 1; c <= maxC; c++) {
          const lbl = getRowLabelText(row, c);
          if (lbl) colMap.push({ colIdx: c, label: lbl, norm: normalizeArabicLabel(lbl) });
        }
        continue;
      }
      if (colMap.length === 0) continue;

      const nameColInfo = colMap.find((x) => /اسم|موظف|name/.test(x.label.toLowerCase()));
      if (!nameColInfo) continue;
      const empName = getRowLabelText(row, nameColInfo.colIdx);
      if (!empName) continue;
      const matched = empByNormName.get(normalizeArabicLabel(empName));
      if (!matched) continue;
      matchedEmpIds.add(matched.raw.id);

      for (const cm of colMap) {
        const cell = row.getCell(cm.colIdx);
        const low = cm.label.toLowerCase();
        const customMatch = settings.customColumns.find(
          (cc) => normalizeArabicLabel(cc.label) === cm.norm
        );
        if (customMatch) {
          setCellNumberPreservingFormula(cell, matched.customValues[customMatch.id] ?? 0);
        } else if (/بعد\s*العلاو|after\s*inc|بعد\s*(ال\s*)?\d+%/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.basicAfterIncrement);
        } else if (/علاو|زياد|increment/.test(low) && !/أطفال|اطفال|عائل|child|family/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.increment);
        } else if (/أساسي|اساسي|basic/.test(low)) {
          // Cross-sheet reference like ='ورقة1 (2025 (5%) (2)'!F9 gets updated cleanly with the real value
          if (isCrossSheetRefFormula(cell)) {
            cell.value = Math.round(matched.raw.basic * 100) / 100;
          } else {
            setCellNumberPreservingFormula(cell, matched.raw.basic);
          }
        } else if (/ضياف|hosp/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.hospitality);
        } else if (/سكن|hous/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.housing);
        } else if (/مهني|prof/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.professional);
        } else if (/ميل|مواصل|ترحيل|mile/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.mileage);
        } else if (/غلاء|معيش|cost/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.costOfLiving);
        } else if (/مصاريف|نفق|exp/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.expenses);
        } else if (/أطفال|اطفال|child/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.childrenAllowance);
        } else if (/عائل|family/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.familyAllowance);
        } else if (/جمل|إجمالي.*شهر|اجمالي.*شهر|مرتب.*شهر|monthly/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.monthlyTotal);
        } else if (/بدل\s*اللبس|لبس|clothing/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.clothingAllowance);
        } else if (/سنوي|annual/.test(low) && !/شامل/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.annualTotal);
        } else if (/شامل|comprehensive/.test(low)) {
          setCellNumberPreservingFormula(cell, matched.comprehensiveAnnualCost);
        }
      }
    }

    const newEmps = p4.rows.filter((r) => !matchedEmpIds.has(r.raw.id));
    if (newEmps.length > 0) {
      appendRecalculatedPayrollSheet(
        wb,
        'موظفون_جدد',
        `موظفون مضافون جدد غير موجودين في النموذج الأصلي (${yearLabel}) — زيادة ${settings.ratePercent}%`,
        newEmps,
        settings
      );
    }

    appendRecalculatedPayrollSheet(
      wb,
      'المرتبات_المعدلة_كاملة',
      `كشف المرتبات المعدّل بالكامل (${yearLabel}) · نسبة الزيادة: ${settings.ratePercent}%`,
      p4.rows,
      settings
    );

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

  // Simple single-table template: preserve style & rebuild rows cleanly with live SUM totals
  const headerRowNum = headerRowsFound[0] ?? 1;
  const headerRow = ws.getRow(headerRowNum);
  const existingColCount = Math.max(ws.columnCount, headerRow.cellCount, 1);
  const headerTexts: string[] = [];
  for (let c = 1; c <= existingColCount; c++) {
    headerTexts.push(getRowLabelText(headerRow, c));
  }

  const sampleDataRow = ws.getRow(headerRowNum + 1);
  const cloneCellStyle = (src: ExcelJS.Cell, dest: ExcelJS.Cell) => {
    if (src.font) dest.font = { ...src.font };
    if (src.fill) dest.fill = { ...src.fill } as ExcelJS.Fill;
    if (src.border) dest.border = { ...src.border };
    if (src.alignment) dest.alignment = { ...src.alignment };
  };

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
      colGetters.push({ colIdx, label: lbl, getVal: (r) => r.customValues[customMatch.id] ?? 0, isNumeric: true });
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
        colGetters.push({ colIdx, label: lbl, getVal: (r) => r.raw.extraMeta?.[metaKey] ?? '', isNumeric: false });
      }
    }
  });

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
    ensureColumn(cc.label, (l) => normalizeArabicLabel(l) === normalizeArabicLabel(cc.label), (r) => r.customValues[cc.id] ?? 0, true);
  }
  for (const mk of extraMetaKeys) {
    ensureColumn(mk, (l) => normalizeArabicLabel(l) === normalizeArabicLabel(mk), (r) => r.raw.extraMeta?.[mk] ?? '', false);
  }
  ensureColumn('العلاوة (الزيادة)', (l) => /علاو|زياد|increment/i.test(l) && !/أطفال|اطفال|عائل|بعد/i.test(l), (r) => r.increment, true);
  ensureColumn('الأساسي بعد العلاوة', (l) => /بعد\s*العلاو|after\s*inc|جديد/i.test(l), (r) => r.basicAfterIncrement, true);
  ensureColumn('جملة المرتب الشهري', (l) => /جمل|شهر|monthly/i.test(l), (r) => r.monthlyTotal, true);
  ensureColumn('الإجمالي السنوي', (l) => /سنوي|annual/i.test(l) && !/شامل|مكاف/i.test(l), (r) => r.annualTotal, true);
  ensureColumn('بدل اللبس', (l) => /لبس|clothing/i.test(l), (r) => r.clothingAllowance, true);
  ensureColumn('التكلفة السنوية الشاملة', (l) => /شامل|comprehensive/i.test(l), (r) => r.comprehensiveAnnualCost, true);

  for (let r = headerRowNum + 1; r <= ws.rowCount; r++) {
    const oldRow = ws.getRow(r);
    for (let c = 1; c < nextCol; c++) oldRow.getCell(c).value = null;
  }

  const startRow = headerRowNum + 1;
  p4.rows.forEach((empRow, idx) => {
    const destRow = ws.getRow(startRow + idx);
    for (const g of colGetters) {
      const destCell = destRow.getCell(g.colIdx);
      destCell.value = g.getVal(empRow, idx + 1);
      cloneCellStyle(sampleDataRow.getCell(Math.min(g.colIdx, existingColCount)), destCell);
      if (g.isNumeric) destCell.numFmt = '#,##0.00';
      if (idx % 2 === 1 && !destCell.fill) {
        destCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
    }
  });

  const endDataRow = startRow + Math.max(p4.rows.length - 1, 0);
  const totalRow = ws.getRow(startRow + p4.rows.length);
  const nameCol = colGetters.find((g) => /اسم|name/i.test(g.label))?.colIdx ?? 2;
  totalRow.getCell(nameCol).value = `الإجمالي العام (${p4.grandTotals.employeeCount} موظف) — زيادة ${settings.ratePercent}%`;
  for (const g of colGetters) {
    const cell = totalRow.getCell(g.colIdx);
    if (g.isNumeric && p4.rows.length > 0) {
      const letter = ws.getColumn(g.colIdx).letter;
      const sum = p4.rows.reduce((s, r, idx) => s + Number(g.getVal(r, idx + 1) || 0), 0);
      setFormulaWithResult(cell, `SUM(${letter}${startRow}:${letter}${endDataRow})`, sum);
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

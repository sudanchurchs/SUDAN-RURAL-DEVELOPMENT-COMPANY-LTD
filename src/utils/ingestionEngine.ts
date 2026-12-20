import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import type {
  AnalyticalTableReport,
  BalanceCategory,
  BalanceSheetLine,
  CustomPayrollColumn,
  IncomeCategory,
  IncomeStatementLine,
  IngestionStats,
  PayrollEmployeeRaw,
  RawSheetPreview,
} from '../types/finance';
import { cleanNumericCell } from './financialEngine';

function cellToPrimitive(val: ExcelJS.CellValue): string | number {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number') return Number.isFinite(val) ? val : '';
  if (typeof val === 'boolean') return val ? 'نعم' : 'لا';
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return typeof val.result === 'number' ? val.result : String(val.result).trim();
    }
    if ('text' in val && val.text !== undefined) return String(val.text).trim();
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text).join('').trim();
    }
  }
  return String(val).trim();
}

function splitDelimitedLine(line: string, delimiter: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === delimiter && !inQuotes) {
      out.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

function detectDelimiter(sampleLines: string[]): string {
  const candidates = ['\t', ';', ','];
  let best = ',';
  let bestScore = -1;
  for (const delim of candidates) {
    const counts = sampleLines.map((l) => splitDelimitedLine(l, delim).length);
    const maxCount = Math.max(...counts, 1);
    const avgCount = counts.reduce((a, b) => a + b, 0) / Math.max(counts.length, 1);
    const score = maxCount > 1 ? avgCount : 0;
    if (score > bestScore) {
      bestScore = score;
      best = delim;
    }
  }
  return best;
}

function normalizeAnyCell(val: unknown): string | number {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number') return Number.isFinite(val) ? val : '';
  if (typeof val === 'boolean') return val ? 'نعم' : 'لا';
  if (val instanceof Date) return Number.isNaN(val.getTime()) ? '' : val.toISOString().slice(0, 10);
  return String(val).trim();
}

async function decodeTextFileSmart(file: File): Promise<string> {
  const buf = await file.arrayBuffer();
  const utf8 = new TextDecoder('utf-8').decode(buf).replace(/^\uFEFF/, '');
  // If Excel saved plain CSV in Windows-1256 (Arabic ANSI), UTF-8 produces replacement chars
  if (utf8.includes('\uFFFD')) {
    try {
      return new TextDecoder('windows-1256').decode(buf).replace(/^\uFEFF/, '');
    } catch {
      return utf8;
    }
  }
  return utf8;
}

interface RawSheetMatrix {
  sheetName: string;
  rows: (string | number)[][];
  indents?: number[][];
}

async function loadWorkbookSheetsAsMatrix(file: File): Promise<{
  sheets: RawSheetMatrix[];
  ignoredBlankRows: number;
}> {
  const lower = file.name.trim().toLowerCase();
  if (lower.endsWith('.pdf') || lower.endsWith('.xps')) {
    throw new Error(
      'ملفات PDF/XPS غير مخصصة للرفع والتحليل الجدولي. يرجى رفع ملف Excel (.xlsx / .xls / .xlsm / .xlsb / .ods) أو ملف CSV/TXT.'
    );
  }

  let ignoredBlankRows = 0;

  if (lower.endsWith('.csv') || lower.endsWith('.tsv') || lower.endsWith('.txt')) {
    const text = await decodeTextFileSmart(file);
    const allLines = text.split(/\r?\n/);
    const sample = allLines.filter((l) => l.trim() !== '').slice(0, 10);
    const delim = lower.endsWith('.tsv') ? '\t' : detectDelimiter(sample);
    const rows: (string | number)[][] = [];
    for (const line of allLines) {
      if (!line.trim()) {
        ignoredBlankRows++;
        rows.push([]);
        continue;
      }
      const cols = splitDelimitedLine(line, delim);
      if (cols.every((c) => !c)) {
        ignoredBlankRows++;
        rows.push([]);
        continue;
      }
      rows.push(cols);
    }
    return {
      sheets: [{ sheetName: 'البيانات', rows }],
      ignoredBlankRows,
    };
  }

  const buf = await file.arrayBuffer();
  const tryExcelJsFirst = lower.endsWith('.xlsx') || lower.endsWith('.xlsm');

  if (tryExcelJsFirst) {
    try {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buf);
      const sheets: RawSheetMatrix[] = [];
      for (const ws of wb.worksheets) {
        if (ws.rowCount === 0) continue;
        const rows: (string | number)[][] = [];
        for (let r = 1; r <= ws.rowCount; r++) {
          const row = ws.getRow(r);
          const colCount = Math.max(ws.columnCount, row.cellCount, 1);
          const vals: (string | number)[] = [];
          let hasData = false;
          for (let c = 1; c <= colCount; c++) {
            const v = cellToPrimitive(row.getCell(c).value);
            if (v !== '') hasData = true;
            vals.push(v);
          }
          if (!hasData) {
            ignoredBlankRows++;
            rows.push([]);
          } else {
            rows.push(vals);
          }
        }
        if (rows.some((r) => r.length > 0)) {
          sheets.push({
            sheetName: ws.name || `ورقة ${sheets.length + 1}`,
            rows,
          });
        }
      }
      if (sheets.length > 0) {
        return { sheets, ignoredBlankRows };
      }
    } catch {
      // Fall through to universal SheetJS parser (handles Strict Open XML, charts/comments quirks, etc.)
      ignoredBlankRows = 0;
    }
  }

  try {
    const wb = XLSX.read(new Uint8Array(buf), {
      type: 'array',
      cellDates: true,
      dense: false,
    });
    const sheets: RawSheetMatrix[] = [];
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      if (!ws) continue;
      const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
        header: 1,
        defval: '',
        raw: true,
        blankrows: true,
      });
      if (!Array.isArray(matrix) || matrix.length === 0) continue;
      const rows: (string | number)[][] = [];
      const indents: number[][] = [];
      for (const rawRow of matrix) {
        if (!Array.isArray(rawRow)) continue;
        const vals = rawRow.map(normalizeAnyCell);
        if (vals.every((c) => c === '')) {
          ignoredBlankRows++;
          rows.push([]);
          indents.push([]);
        } else {
          rows.push(vals);
          indents.push(
            rawRow.map((cell) =>
              typeof cell === 'string' ? cell.length - cell.trimStart().length : 0
            )
          );
        }
      }
      if (rows.some((r) => r.length > 0)) {
        sheets.push({
          sheetName: name || `ورقة ${sheets.length + 1}`,
          rows,
          indents,
        });
      }
    }
    return { sheets, ignoredBlankRows };
  } catch {
    throw new Error(
      `تعذر قراءة الملف «${file.name}». تأكد أنه ملف جدول بيانات غير محمي بكلمة مرور بصيغة .xlsx أو .xls أو .xlsm أو .xlsb أو .ods أو .csv.`
    );
  }
}

export async function readSpreadsheetAllSheets(file: File): Promise<{
  sheets: RawSheetPreview[];
  ignoredBlankRows: number;
  ignoredDuplicateHeaders: number;
}> {
  const { sheets: rawSheets, ignoredBlankRows } = await loadWorkbookSheetsAsMatrix(file);
  let ignoredDuplicateHeaders = 0;
  const sheets: RawSheetPreview[] = [];

  for (const rs of rawSheets) {
    const rawRows = rs.rows.filter((r) => r.length > 0);
    if (rawRows.length === 0) continue;

    const maxCols = rawRows.reduce((m, r) => Math.max(m, r.length), 1);

    // Pick first row with >=2 non-empty cells as header row
    let headerIdx = rawRows.findIndex((r) => r.filter((c) => String(c).trim() !== '').length >= 2);
    if (headerIdx < 0) headerIdx = 0;

    const headers = rawRows[headerIdx].map((h, i) =>
      String(h ?? '').trim() !== '' ? String(h).trim() : `عمود ${i + 1}`
    );
    while (headers.length < maxCols) headers.push(`عمود ${headers.length + 1}`);
    const headerSig = headers.map((h) => h.trim()).join('|');

    const bodyRows: (string | number)[][] = [];
    for (let r = headerIdx + 1; r < rawRows.length; r++) {
      const row = [...rawRows[r]];
      while (row.length < maxCols) row.push('');
      const sig = row.map((c) => String(c).trim()).join('|');
      if (sig === headerSig) {
        ignoredDuplicateHeaders++;
        continue;
      }
      bodyRows.push(row.slice(0, maxCols));
    }

    sheets.push({
      sheetName: rs.sheetName,
      headers,
      rows: bodyRows,
    });
  }

  return { sheets, ignoredBlankRows, ignoredDuplicateHeaders };
}

export function classifyIncomeCategory(label: string): IncomeCategory {
  const s = label.toLowerCase();
  if (/ضريب|زكا|tax|zakat/.test(s)) return 'tax_zakat';
  if (/إهلاك|اهلاك|استهلاك|depreciat|amortiz/.test(s)) return 'depreciation';
  if (/مخصص|تحوط|خسائر ائتمان|provision|impairment/.test(s)) return 'provisions';
  if (/مرتب|رواتب|أجور|اجور|عاملين|موظف|بدل|مزايا|salary|payroll|staff/.test(s)) return 'payroll_expense';
  if (/تكلفة الإيراد|تكلفه الايراد|مباشر|تكلفة التمويل|تكلفة الأموال|cost of|direct cost/.test(s)) return 'direct_cost';
  if (/إداري|اداري|عمومي|تشغيلي|admin|general/.test(s)) return 'admin_expense';
  if (/استثمار|تمويل.*إيراد|عائد.*ودائع|investment.*income/.test(s)) return 'investment_revenue';
  if (/إيرادات أخرى|ايرادات اخرى|متنوع|أرباح بيع|other income|other revenue/.test(s)) return 'other_revenue';
  if (/إيراد|ايراد|مرابحة|عمول|دخل|revenue|income|commission/.test(s)) return 'operating_revenue';
  return 'other_expense';
}

type BalanceSectionHint = 'asset' | 'liability' | 'equity' | null;

function detectBalanceSection(label: string): BalanceSectionHint {
  const s = label.toLowerCase();
  if (/حقوق\s*الملكي|equity|shareholders/.test(s)) return 'equity';
  if (/الخصوم|الالتزامات|المطلوبات|liabilit/.test(s)) return 'liability';
  if (/الأصول|الاصول|الموجودات|assets/.test(s)) return 'asset';
  return null;
}

function findLabelCol(headers: string[]): number {
  const hLower = headers.map((h) => h.toLowerCase().trim());
  const isCodeCol = (h: string) =>
    /^(م|#|no\.?|id|code|رقم|كود|رمز|تسلسل)$|رقم\s*الحساب|كود\s*الحساب|account\s*(no|code|id)/.test(h);

  const exactLabel = hLower.findIndex(
    (h) => !isCodeCol(h) && /اسم\s*الحساب|اسم\s*البند|البيان|البند|الوصف|description|account\s*name|item|particular/.test(h)
  );
  if (exactLabel >= 0) return exactLabel;

  const nonCode = hLower.findIndex(
    (h) => !isCodeCol(h) && /اسم|حساب|بيان|بند|وصف|name|account|label/.test(h)
  );
  if (nonCode >= 0) return nonCode;

  const firstNonCode = hLower.findIndex((h) => !isCodeCol(h));
  return firstNonCode >= 0 ? firstNonCode : 0;
}

export function classifyBalanceCategory(
  label: string,
  sectionHint: BalanceSectionHint = null
): BalanceCategory {
  const s = label.toLowerCase();
  // 1. Contra-asset & accumulated depreciation (matches abbreviated ERP labels like "م اهلاك مبانى" / "م.اهلاك سيارات")
  if (/مجمع.*إهلاك|مجمع.*اهلاك|مجمع.*استهلاك|استهلاك\s*متراكم|(?:^|\s)م\.?\s*(?:إهلاك|اهلاك|استهلاك)|accumulated\s*(depr|amort)/.test(s)) {
    return 'accumulated_depreciation';
  }
  // 2. Strict section enforcement for Equity (e.g. 3100000003 "مصرف التنمية الصناعية 34%" is a shareholder, NOT cash!)
  if (sectionHint === 'equity') {
    if (/رأس\s*المال|راس\s*المال|رأس\s*مال|مدفوع|%|مساهم|paid.?up|share\s*capital|capital/.test(s) && !/احتياط/.test(s)) {
      return 'capital';
    }
    if (/احتياط|فائض\s*إعادة\s*تقييم|reserve/.test(s)) {
      return 'reserves';
    }
    if (/أرباح\s*وخسائر|ارباح\s*وخسائر|أرباح\s*مرحل|ارباح\s*مرحل|أرباح\s*مبقا|ارباح\s*مبقا|مدور|خسائر\s*متراكم|خسائر\s*مرحل|سنوات\s*سابقة|retained|accumulated\s*(profit|loss)/.test(s)) {
      return 'retained_earnings';
    }
    if (/ربح\s*الفترة|خسارة\s*الفترة|ربح\s*العام|صافي\s*ربح|فائض\s*الفترة|عجز\s*الفترة|period\s*profit|net\s*income|current\s*year/.test(s)) {
      return 'period_profit';
    }
    return 'reserves';
  }
  // 3. Provisions / Allowance for doubtful debts (even when sitting under 14xx as a contra-asset)
  if (/مخصص|تحوط|خسائر\s*ائتمان|مكافأة\s*نهاية|مشكوك\s*فيها|provision|impairment|allowance/.test(s)) {
    return 'provisions_liability';
  }
  // 4. Central Bank & Cash (only for non-liability, non-equity rows)
  if (sectionHint !== 'liability') {
    if (/بنك\s*مركزي|البنك\s*المركزي|المركزي|مطلوبات\s*من\s*البنك\s*المركزي|central\s*bank|cbos/.test(s)) {
      return 'current_asset_cb';
    }
  }
  // 5. Equity keyword checks when no sectionHint is provided
  if (sectionHint === null) {
    if (/رأس\s*المال|راس\s*المال|رأس\s*مال|رأس\s*المال\s*المدفوع|paid.?up|share\s*capital|capital/.test(s)) {
      return 'capital';
    }
    if (/احتياط|فائض\s*إعادة\s*تقييم|legal\s*reserve|general\s*reserve|\breserve/.test(s)) {
      return 'reserves';
    }
    if (/أرباح\s*مرحل|ارباح\s*مرحل|أرباح\s*مبقا|ارباح\s*مبقا|مدور|خسائر\s*متراكم|خسائر\s*مرحل|retained|accumulated\s*(profit|loss)/.test(s)) {
      return 'retained_earnings';
    }
    if (/ربح\s*الفترة|خسارة\s*الفترة|أرباح\s*الفترة|ارباح\s*الفترة|ربح\s*العام|صافي\s*ربح|صافي\s*الربح|فائض\s*الفترة|عجز\s*الفترة|period\s*profit|net\s*income|current\s*year/.test(s)) {
      return 'period_profit';
    }
  }
  // 6. Assets (never hijack a 2xxx liability row)
  if (sectionHint !== 'liability') {
    if (/نقد|خزين|صندوق|بنوك|بنك|مصرف|حسابات\s*لدى\s*البنوك|cash|bank/.test(s)) {
      return 'current_asset_cash';
    }
    if (/مدين|ذمم\s*مدين|مستحق\s*لنا|مصاريف\s*مقدم|مدفوع.*مقدم|إيرادات\s*مستحق|مخزون|بضاع|receivab|inventory|prepaid/.test(s)) {
      return 'current_asset_receivables';
    }
    if (/استثمار|محفظة|تمويل\s*أصغر|مرابح|مشارك|مضارب|سلم|سلف|صكوك|أوراق\s*مالية|invest|portfolio|loan|financing/.test(s)) {
      return 'investment_asset';
    }
    if (/أصل\s*ثابت|أصول\s*ثابت|اصول\s*ثابت|عقار|أراضي|اراضي|مباني|مبانى|سيار|مركب|وسائل\s*نقل|آلات|الات|أجهز|اجهز|أثاث|اثاث|حاسوب|معدات|برمجيات|غير\s*ملموس|fixed\s*asset|property|equipment|vehicle|building|land/.test(s)) {
      return 'fixed_asset_gross';
    }
    if (/أصول\s*أخرى|اصول\s*اخرى|موجودات\s*أخرى|تحت\s*التنفيذ|تأسيس|أصول\s*ضريبية|other\s*asset|work\s*in\s*progress/.test(s)) {
      return 'other_asset';
    }
    if (sectionHint === 'asset') return 'other_asset';
  }
  // 7. Liabilities
  if (/طويل.*الأجل|طويل.*الاجل|قروض\s*طويل|تمويل\s*طويل|غير\s*متداول|long.?term|non.?current\s*liabilit/.test(s)) {
    return 'long_term_liability';
  }
  if (/دائن|ذمم\s*دائن|مورد|التزام.*قصير|قصيرة\s*الأجل|ودائع|حسابات\s*جارية|مستحقات|أمانات|ضريب.*مستحق|زكاة.*مستحق|payable|deposit|current\s*liabilit|accrued/.test(s)) {
    return 'current_liability';
  }
  if (/خصوم\s*أخرى|التزامات\s*أخرى|مطلوبات\s*أخرى|other\s*liabilit/.test(s)) {
    return 'other_liability';
  }

  return 'other_liability';
}

// =====================================================================
// Crystal Reports / ERP Hierarchical Account Parser (e.g. GLRep021TF / GLRep022TF)
// Detects columns: رقم الحساب | وصف الحساب | الرصيد (or رصيد الفترة مدين/دائن)
// Extracts ONLY leaf accounts (skips parent rollups to prevent double-counting).
// =====================================================================
function isErpPageNoise(text: string): boolean {
  const s = text.trim();
  if (!s) return true;
  if (/^page\s*\d+\s*of/i.test(s)) return true;
  if (/^(GL|__|التاريخ\s*الى|المستوى|مركز\s*الكلفة|بيان\s*الدخل|الميزانية\s*العمومية|شركة\s*التنمية\s*الريفية)$/i.test(s)) {
    return true;
  }
  return false;
}

function getNumericCode(raw: unknown): string | null {
  const s = String(raw ?? '').trim().replace(/\s+/g, '');
  if (/^\d{4,12}$/.test(s)) return s;
  return null;
}

function computeAccountPrefix(code: string): string {
  // Strip trailing zeros to determine hierarchy prefix (e.g. 4110100000 -> 41101)
  return code.replace(/0+$/, '');
}

function isParentAccountCode(code: string, allCodes: string[]): boolean {
  const prefix = computeAccountPrefix(code);
  if (!prefix) return false;
  // A code is a parent if another strictly longer-non-zero code starts with its prefix
  return allCodes.some((other) => {
    if (other === code) return false;
    return other.startsWith(prefix) && other.length === code.length && computeAccountPrefix(other).length > prefix.length;
  });
}

function tryParseErpIncomeMatrix(
  rawSheets: RawSheetMatrix[]
): { lines: IncomeStatementLine[]; zeroedBlankNumerics: number; cleanedNumericCells: number; rawRowCount: number } | null {
  const foundEntries: {
    code: string;
    label: string;
    indent: number;
    currCredit: number;
    currDebit: number;
    totalCredit: number;
    totalDebit: number;
    display: string;
    sheetName: string;
    rowIdx: number;
    hasPeriodCols: boolean;
  }[] = [];
  let rawRowCount = 0;
  let cleanedNumericCells = 0;
  let detected = false;

  for (const rs of rawSheets) {
    let headerIdx = -1;
    let codeCol = -1;
    let descCol = -1;
    let balCreditCol = -1;
    let balDebitCol = -1;
    let perCreditCol = -1;
    let perDebitCol = -1;

    for (let r = 0; r < Math.min(rs.rows.length, 40); r++) {
      const row = rs.rows[r];
      const cIdx = row.findIndex((c) => /رقم\s*الحساب/.test(String(c ?? '')));
      const dIdx = row.findIndex((c) => /وصف\s*الحساب/.test(String(c ?? '')));
      if (cIdx >= 0 && dIdx >= 0) {
        headerIdx = r;
        codeCol = cIdx;
        descCol = dIdx;
        // Inspect this row and the next row (merged 2-row ERP header: الرصيد / رصيد الفترة over دائن / مدين)
        const groupRow = r > 0 && rs.rows[r - 1].some((c) => /رصيد\s*الفتر|الرصيد/.test(String(c ?? '')))
          ? rs.rows[r - 1]
          : row;
        const dcRow = r + 1 < rs.rows.length && rs.rows[r + 1].some((c) => /^(دائن|مدين)$/.test(String(c ?? '').trim()))
          ? rs.rows[r + 1]
          : row;

        // Collect header group starts (SheetJS does not repeat merged cell values across spanned columns!)
        const groups: { kind: 'balance' | 'period' | 'opening' | 'other'; start: number; end: number }[] = [];
        for (let c = 0; c < groupRow.length; c++) {
          const g = String(groupRow[c] ?? '').trim();
          if (!g) continue;
          const kind = /رصيد\s*الفتر/.test(g)
            ? 'period'
            : /افتتاح/.test(g)
              ? 'opening'
              : /^الرصيد$/.test(g)
                ? 'balance'
                : 'other';
          if (groups.length > 0 && groups[groups.length - 1].kind === kind && c === groups[groups.length - 1].end + 1) {
            groups[groups.length - 1].end = c;
          } else {
            groups.push({ kind, start: c, end: c });
          }
        }
        // Extend each group's end right up to the next group's start
        for (let gi = 0; gi < groups.length; gi++) {
          const nextStart = gi + 1 < groups.length ? groups[gi + 1].start : dcRow.length;
          if (nextStart - 1 > groups[gi].end) {
            groups[gi].end = nextStart - 1;
          }
        }
        const findDcInRange = (start: number, end: number, target: 'دائن' | 'مدين') => {
          for (let c = start; c <= Math.min(end, dcRow.length - 1); c++) {
            if (String(dcRow[c] ?? '').trim() === target) return c;
          }
          return -1;
        };
        const balG = groups.find((g) => g.kind === 'balance');
        if (balG) {
          balCreditCol = findDcInRange(balG.start, balG.end, 'دائن');
          balDebitCol = findDcInRange(balG.start, balG.end, 'مدين');
        }
        const perG = groups.find((g) => g.kind === 'period');
        if (perG) {
          perCreditCol = findDcInRange(perG.start, perG.end, 'دائن');
          perDebitCol = findDcInRange(perG.start, perG.end, 'مدين');
        }
        break;
      }
    }

    if (headerIdx < 0 || codeCol < 0 || descCol < 0) continue;
    detected = true;

    const readCell = (row: (string | number)[], col: number): number => {
      if (col < 0 || col >= row.length) return 0;
      const p = cleanNumericCell(row[col]);
      if (p.wasCleaned) cleanedNumericCells++;
      return p.num;
    };

    for (let r = headerIdx + 1; r < rs.rows.length; r++) {
      const row = rs.rows[r];
      if (!row || row.length === 0) continue;
      rawRowCount++;
      const code = getNumericCode(row[codeCol]);
      const rawDesc = String(row[descCol] ?? '');
      const label = rawDesc.trim();
      const indent =
        rs.indents?.[r]?.[descCol] ??
        (rawDesc.length - rawDesc.trimStart().length);
      if (!code || !label || isErpPageNoise(label)) continue;
      if (/^(رقم\s*الحساب|وصف\s*الحساب)$/.test(label)) continue;

      const hasPeriodCols = perCreditCol >= 0 || perDebitCol >= 0;
      const currCredit = readCell(row, perCreditCol);
      const currDebit = readCell(row, perDebitCol);
      const totalCredit = readCell(row, balCreditCol);
      const totalDebit = readCell(row, balDebitCol);
      foundEntries.push({
        code,
        label,
        indent,
        currCredit,
        currDebit,
        totalCredit,
        totalDebit,
        display: hasPeriodCols
          ? `${currCredit || currDebit}`
          : `${totalCredit || totalDebit}`,
        sheetName: rs.sheetName,
        rowIdx: r,
        hasPeriodCols,
      });
    }
  }

  if (!detected || foundEntries.length === 0) return null;

  const hasVaryingIndent = new Set(foundEntries.map((e) => e.indent)).size > 1;
  const allCodes = foundEntries.map((e) => e.code);
  const leafEntries = foundEntries.filter((e, idx) => {
    if (!hasVaryingIndent) return !isParentAccountCode(e.code, allCodes);
    const next = foundEntries[idx + 1];
    if (!next || next.sheetName !== e.sheetName || next.indent <= e.indent) return true;
    const prefix = computeAccountPrefix(e.code);
    const isRealParent = prefix.length > 0 && prefix.length < e.code.length && next.code.startsWith(prefix);
    return !isRealParent;
  });
  const finalEntries = leafEntries.length > 0 ? leafEntries : foundEntries;

  const lines: IncomeStatementLine[] = [];
  let zeroedBlankNumerics = 0;

  finalEntries.forEach((e) => {
    const category = classifyIncomeCategory(e.label);
    const isRevenue =
      category === 'operating_revenue' ||
      category === 'investment_revenue' ||
      category === 'other_revenue' ||
      /^4/.test(e.code) && /ايراد|إيراد|مرابح|سلم|مشارك|مضارب|اجار|إجار|عمول|مكسب|مسترد/.test(e.label);

    const currAmt = e.hasPeriodCols
      ? (isRevenue ? e.currCredit - e.currDebit : e.currDebit - e.currCredit)
      : (isRevenue ? e.totalCredit - e.totalDebit : e.totalDebit - e.totalCredit);
    const prevAmt = e.hasPeriodCols
      ? (isRevenue ? e.totalCredit - e.totalDebit : e.totalDebit - e.totalCredit)
      : 0;

    if (currAmt === 0 && prevAmt === 0) {
      zeroedBlankNumerics++;
      return; // Skip completely zero unused ERP accounts to keep statements crisp
    }
    lines.push({
      id: `inc-erp-${e.code}-${e.rowIdx}`,
      label: e.label,
      category,
      currentAmount: Math.round(currAmt * 100) / 100,
      previousAmount: Math.round(Math.max(0, prevAmt - currAmt) * 100) / 100,
      originalDisplay: e.display,
    });
  });

  return { lines, zeroedBlankNumerics, cleanedNumericCells, rawRowCount };
}

function tryParseErpBalanceMatrix(
  rawSheets: RawSheetMatrix[]
): { lines: BalanceSheetLine[]; zeroedBlankNumerics: number; cleanedNumericCells: number; rawRowCount: number } | null {
  const foundEntries: {
    code: string;
    label: string;
    indent: number;
    amount: number;
    display: string;
    sheetName: string;
    rowIdx: number;
  }[] = [];
  let rawRowCount = 0;
  let cleanedNumericCells = 0;
  let zeroedBlankNumerics = 0;
  let detected = false;

  for (const rs of rawSheets) {
    let headerIdx = -1;
    let codeCol = -1;
    let descCol = -1;
    let balCol = -1;

    for (let r = 0; r < Math.min(rs.rows.length, 40); r++) {
      const row = rs.rows[r];
      const cIdx = row.findIndex((c) => /رقم\s*الحساب/.test(String(c ?? '')));
      const dIdx = row.findIndex((c) => /وصف\s*الحساب/.test(String(c ?? '')));
      const bIdx = row.findIndex((c) => /^الرصيد$/.test(String(c ?? '').trim()));
      if (cIdx >= 0 && dIdx >= 0 && bIdx >= 0) {
        headerIdx = r;
        codeCol = cIdx;
        descCol = dIdx;
        balCol = bIdx;
        break;
      }
    }

    if (headerIdx < 0 || codeCol < 0 || descCol < 0 || balCol < 0) continue;
    detected = true;

    for (let r = headerIdx + 1; r < rs.rows.length; r++) {
      const row = rs.rows[r];
      if (!row || row.length === 0) continue;
      rawRowCount++;
      // Code may shift slightly across merged cells between rows (e.g. C18 vs C19)
      let code = getNumericCode(row[codeCol]);
      if (!code) {
        for (let off = -2; off <= 2; off++) {
          const idx = codeCol + off;
          if (idx >= 0 && idx < row.length) {
            const candidate = getNumericCode(row[idx]);
            if (candidate) { code = candidate; break; }
          }
        }
      }
      const rawDesc = String(row[descCol] ?? '');
      const label = rawDesc.trim();
      const indent =
        rs.indents?.[r]?.[descCol] ??
        (rawDesc.length - rawDesc.trimStart().length);
      if (!code || !label || isErpPageNoise(label)) continue;

      const parsed = cleanNumericCell(row[balCol]);
      if (parsed.wasCleaned) cleanedNumericCells++;
      if (parsed.wasBlank) zeroedBlankNumerics++;
      foundEntries.push({
        code,
        label,
        indent,
        amount: Math.round(parsed.num * 100) / 100,
        display: parsed.originalDisplay || String(parsed.num),
        sheetName: rs.sheetName,
        rowIdx: r,
      });
    }
  }

  if (!detected || foundEntries.length === 0) return null;

  // Use Crystal Reports visual indentation when present so leaf accounts ending in 0 (e.g. 1100020010, 1705000140) are NEVER mistaken for parent rollups!
  const hasVaryingIndent = new Set(foundEntries.map((e) => e.indent)).size > 1;
  const allCodes = foundEntries.map((e) => e.code);
  const leafEntries = foundEntries.filter((e, idx) => {
    if (!hasVaryingIndent) return !isParentAccountCode(e.code, allCodes);
    const next = foundEntries[idx + 1];
    if (!next || next.sheetName !== e.sheetName || next.indent <= e.indent) return true;
    const prefix = computeAccountPrefix(e.code);
    const isRealParent = prefix.length > 0 && prefix.length < e.code.length && next.code.startsWith(prefix);
    return !isRealParent;
  });
  const finalEntries = leafEntries.length > 0 ? leafEntries : foundEntries;

  const lines: BalanceSheetLine[] = [];
  finalEntries.forEach((e) => {
    if (e.amount === 0) return; // Skip zero unused leaf accounts
    const sectionHint: BalanceSectionHint = e.code.startsWith('1')
      ? 'asset'
      : e.code.startsWith('2')
        ? 'liability'
        : e.code.startsWith('3')
          ? 'equity'
          : null;
    // Strict ERP code-level equity override (31*=capital, 33*=reserves, 34*=retained earnings)
    let category = classifyBalanceCategory(e.label, sectionHint);
    if (sectionHint === 'equity') {
      if (e.code.startsWith('31')) category = 'capital';
      else if (e.code.startsWith('32') || e.code.startsWith('33')) category = 'reserves';
      else if (e.code.startsWith('34')) category = 'retained_earnings';
      else if (e.code.startsWith('35')) category = 'period_profit';
    }
    // Contra-assets (14xx doubtful debt allowance & 18xx accumulated depreciation) appear POSITIVE on CBOS Liabilities side (2420 / 2440) while Assets are reported GROSS!
    const isContraAsset =
      sectionHint === 'asset' &&
      (category === 'accumulated_depreciation' || category === 'provisions_liability');
    lines.push({
      id: `bs-erp-${e.code}-${e.rowIdx}`,
      label: e.label,
      category,
      amount: isContraAsset ? Math.abs(e.amount) : e.amount,
      originalDisplay: e.display,
    });
  });

  return { lines, zeroedBlankNumerics, cleanedNumericCells, rawRowCount };
}

export async function ingestIncomeStatementFile(file: File): Promise<{
  lines: IncomeStatementLine[];
  rawSheets: RawSheetPreview[];
  stats: IngestionStats;
}> {
  // First check raw matrix for Crystal Reports / ERP hierarchical format (GLRep021TF, etc.)
  const rawMatrix = await loadWorkbookSheetsAsMatrix(file);
  const erpRes = tryParseErpIncomeMatrix(rawMatrix.sheets);
  const { sheets, ignoredBlankRows, ignoredDuplicateHeaders } = await readSpreadsheetAllSheets(file);
  if (sheets.length === 0 && !erpRes) {
    throw new Error('الملف المرفوع فارغ أو لا يحتوي على بيانات قابلة للقراءة.');
  }

  if (erpRes && erpRes.lines.length > 0) {
    return {
      lines: erpRes.lines,
      rawSheets: sheets,
      stats: {
        fileName: file.name,
        sheetCount: rawMatrix.sheets.length,
        rawRowCount: erpRes.rawRowCount,
        ignoredBlankRows: rawMatrix.ignoredBlankRows,
        ignoredDuplicateHeaders,
        zeroedBlankNumerics: erpRes.zeroedBlankNumerics,
        cleanedNumericCells: erpRes.cleanedNumericCells,
      },
    };
  }

  let zeroedBlankNumerics = 0;
  let cleanedNumericCells = 0;
  let rawRowCount = 0;
  const lines: IncomeStatementLine[] = [];

  for (const sh of sheets) {
    rawRowCount += sh.rows.length;
    const hLower = sh.headers.map((h) => h.toLowerCase());
    const labelCol = findLabelCol(sh.headers);
    const currCol = hLower.findIndex(
      (h, idx) => idx !== labelCol && /حالي|مبلغ|قيمة|فعل|current|amount|2026|2027|total/.test(h)
    );
    const prevCol = hLower.findIndex(
      (h, idx) => idx !== labelCol && idx !== currCol && /سابق|مقارن|previous|prior|2025/.test(h)
    );
    const effCurrCol = currCol >= 0 ? currCol : labelCol + 1 < sh.headers.length ? labelCol + 1 : 1;

    sh.rows.forEach((row, rIdx) => {
      const label = String(row[labelCol] ?? '').trim();
      if (!label) return;
      // Ignore pre-calculated grand total summary rows to avoid double counting
      if (/^(إجمالي|اجمالي|مجموع|صافي الربح|صافي الدخل|مجمل الربح|total|net profit|gross profit)/i.test(label)) {
        return;
      }

      const cParsed = cleanNumericCell(row[effCurrCol]);
      if (cParsed.wasBlank) zeroedBlankNumerics++;
      if (cParsed.wasCleaned) cleanedNumericCells++;

      const pParsed = prevCol >= 0 ? cleanNumericCell(row[prevCol]) : { num: 0, wasBlank: false, wasCleaned: false };
      if (prevCol >= 0 && pParsed.wasBlank) zeroedBlankNumerics++;
      if (prevCol >= 0 && pParsed.wasCleaned) cleanedNumericCells++;

      lines.push({
        id: `inc-up-${sh.sheetName}-${rIdx}`,
        label,
        category: classifyIncomeCategory(label),
        currentAmount: cParsed.num,
        previousAmount: pParsed.num,
        originalDisplay: cParsed.originalDisplay,
      });
    });
  }

  return {
    lines,
    rawSheets: sheets,
    stats: {
      fileName: file.name,
      sheetCount: sheets.length,
      rawRowCount,
      ignoredBlankRows,
      ignoredDuplicateHeaders,
      zeroedBlankNumerics,
      cleanedNumericCells,
    },
  };
}

export async function ingestBalanceSheetFile(file: File): Promise<{
  lines: BalanceSheetLine[];
  rawSheets: RawSheetPreview[];
  stats: IngestionStats;
}> {
  // First check raw matrix for Crystal Reports / ERP hierarchical format (GLRep022TF, etc.)
  const rawMatrix = await loadWorkbookSheetsAsMatrix(file);
  const erpRes = tryParseErpBalanceMatrix(rawMatrix.sheets);
  const { sheets, ignoredBlankRows, ignoredDuplicateHeaders } = await readSpreadsheetAllSheets(file);
  if (sheets.length === 0 && !erpRes) {
    throw new Error('الملف المرفوع فارغ أو لا يحتوي على بيانات قابلة للقراءة.');
  }

  if (erpRes && erpRes.lines.length > 0) {
    return {
      lines: erpRes.lines,
      rawSheets: sheets,
      stats: {
        fileName: file.name,
        sheetCount: rawMatrix.sheets.length,
        rawRowCount: erpRes.rawRowCount,
        ignoredBlankRows: rawMatrix.ignoredBlankRows,
        ignoredDuplicateHeaders,
        zeroedBlankNumerics: erpRes.zeroedBlankNumerics,
        cleanedNumericCells: erpRes.cleanedNumericCells,
      },
    };
  }

  let zeroedBlankNumerics = 0;
  let cleanedNumericCells = 0;
  let rawRowCount = 0;
  const lines: BalanceSheetLine[] = [];

  for (const sh of sheets) {
    rawRowCount += sh.rows.length;
    const hLower = sh.headers.map((h) => h.toLowerCase());
    const labelCol = findLabelCol(sh.headers);
    const amtCol = hLower.findIndex(
      (h, idx) =>
        idx !== labelCol &&
        /مبلغ|رصيد|قيمة|amount|balance|2026|2027|حالي|current|total|صافي/.test(h)
    );
    const debitCol = hLower.findIndex((h, idx) => idx !== labelCol && /مدين|debit/.test(h));
    const creditCol = hLower.findIndex((h, idx) => idx !== labelCol && /دائن|credit/.test(h));
    const useDebitCredit = amtCol < 0 && debitCol >= 0 && creditCol >= 0;

    let effAmtCol = amtCol;
    if (effAmtCol < 0 && !useDebitCredit) {
      const detectedNumCol = sh.headers.findIndex((_, idx) => {
        if (idx === labelCol) return false;
        let numHits = 0;
        for (const r of sh.rows.slice(0, 15)) {
          const val = String(r[idx] ?? '').trim();
          if (val !== '' && /[0-9٠-٩]/.test(val)) numHits++;
        }
        return numHits >= 1;
      });
      effAmtCol = detectedNumCol >= 0 ? detectedNumCol : labelCol + 1 < sh.headers.length ? labelCol + 1 : 1;
    }

    let sectionHint: BalanceSectionHint = detectBalanceSection(sh.sheetName);

    sh.rows.forEach((row, rIdx) => {
      const label = String(row[labelCol] ?? '').trim();
      if (!label) return;

      const nextSection = detectBalanceSection(label);
      const rawAmtStr = useDebitCredit
        ? `${String(row[debitCol] ?? '').trim()}${String(row[creditCol] ?? '').trim()}`
        : String(row[effAmtCol] ?? '').trim();

      if (nextSection && rawAmtStr === '') {
        sectionHint = nextSection;
        return;
      }

      if (
        /^(إجمالي|اجمالي|مجموع|جملة|المجموع|صافي الأصول|صافي الأصول الثابتة|total|subtotal|grand total|net fixed assets)/i.test(
          label
        )
      ) {
        return;
      }
      if (
        rawAmtStr === '' &&
        /^(أولاً|ثانياً|ثالثاً|رابعاً|الأصول|الاصول|الخصوم|الالتزامات|حقوق الملكية|assets|liabilities|equity)/i.test(
          label
        )
      ) {
        if (nextSection) sectionHint = nextSection;
        return;
      }

      const category = classifyBalanceCategory(label, sectionHint);

      let amount = 0;
      let originalDisplay: string | undefined;

      if (useDebitCredit) {
        const dParsed = cleanNumericCell(row[debitCol]);
        const cParsed = cleanNumericCell(row[creditCol]);
        if (dParsed.wasBlank && cParsed.wasBlank) zeroedBlankNumerics++;
        if (dParsed.wasCleaned || cParsed.wasCleaned) cleanedNumericCells++;
        const isCreditNormal =
          category === 'accumulated_depreciation' ||
          category === 'current_liability' ||
          category === 'provisions_liability' ||
          category === 'long_term_liability' ||
          category === 'other_liability' ||
          category === 'capital' ||
          category === 'reserves' ||
          category === 'retained_earnings' ||
          category === 'period_profit';
        amount = isCreditNormal ? cParsed.num - dParsed.num : dParsed.num - cParsed.num;
        originalDisplay = `${dParsed.originalDisplay || dParsed.num} / ${cParsed.originalDisplay || cParsed.num}`;
      } else {
        const parsed = cleanNumericCell(row[effAmtCol]);
        if (parsed.wasBlank) zeroedBlankNumerics++;
        if (parsed.wasCleaned) cleanedNumericCells++;
        amount = category === 'accumulated_depreciation' ? Math.abs(parsed.num) : parsed.num;
        originalDisplay = parsed.originalDisplay;
      }

      lines.push({
        id: `bs-up-${sh.sheetName}-${rIdx}`,
        label,
        category,
        amount: Math.round(amount * 100) / 100,
        originalDisplay,
      });
    });
  }

  return {
    lines,
    rawSheets: sheets,
    stats: {
      fileName: file.name,
      sheetCount: sheets.length,
      rawRowCount,
      ignoredBlankRows,
      ignoredDuplicateHeaders,
      zeroedBlankNumerics,
      cleanedNumericCells,
    },
  };
}

function isPlainNumericHeader(label: string): boolean {
  const s = label.trim();
  if (!s) return true;
  if (/^-?\d+(\.\d+)?(e[+-]?\d+)?$/i.test(s)) return true;
  if (/^[\d٠-٩.,\s()\-+]+$/.test(s)) return true;
  return false;
}

function isPayrollHeaderRow(row: (string | number)[]): boolean {
  const joined = row.map((c) => String(c ?? '').trim().toLowerCase()).join(' ');
  const hasName = /اسم|موظف|name/.test(joined);
  const hasBasic = /أساسي|اساسي|basic/.test(joined);
  return hasName && hasBasic;
}

function detectBranchBanner(row: (string | number)[]): string | null {
  const texts = Array.from(
    new Set(
      row
        .map((c) => String(c ?? '').trim())
        .filter((t) => t && !isPlainNumericHeader(t) && !/^\[object/.test(t))
    )
  );
  if (texts.length === 1 && texts[0].length >= 3 && texts[0].length <= 60) {
    const t = texts[0];
    if (/^(م|#|رقم|[اإ]جمال[يى]|[اإ]لاجمال[يى]|المجموع|جملة|total|التاريخ|الموافق)/i.test(t)) return null;
    if (/ولاي|نافذ|فرع|مكتب|المركز|الرئاس|المقر|الإدارة|ادارة|الخرطوم|كردفان|الجزيرة|كسلا|بورتسودان|عطبرة|دنقلا|الشمالية|النيل|القضارف/.test(t)) {
      return t;
    }
  }
  return null;
}

function isPayrollTotalRowText(text: string): boolean {
  const norm = text.trim().replace(/ى/g, 'ي').replace(/[أإآ]/g, 'ا');
  return /^(الاجمالي|اجمالي|المجموع|جملة|الجملة|total|subtotal|الموظف|الاسم|name)/i.test(norm);
}

export async function ingestPayrollFile(file: File): Promise<{
  employees: PayrollEmployeeRaw[];
  discoveredColumns: CustomPayrollColumn[];
  rawSheets: RawSheetPreview[];
  stats: IngestionStats;
}> {
  const rawMatrix = await loadWorkbookSheetsAsMatrix(file);
  const { sheets, ignoredBlankRows, ignoredDuplicateHeaders } = await readSpreadsheetAllSheets(file);
  if (rawMatrix.sheets.length === 0) {
    throw new Error('ملف المرتبات فارغ أو لا يحتوي على صفوف صالحة.');
  }

  let zeroedBlankNumerics = 0;
  let cleanedNumericCells = 0;
  let rawRowCount = 0;
  const employees: PayrollEmployeeRaw[] = [];
  const discoveredMap = new Map<string, CustomPayrollColumn>();

  const findCol = (headers: string[], regex: RegExp) =>
    headers.findIndex((h) => regex.test(h.toLowerCase()));

  // Detect whether this workbook contains multiple historical payroll sheets (e.g. 2026 / 2025 / 2024 / 2023).
  // If so, ingest ONLY the first active payroll sheet so historical years are never double-counted as duplicates!
  const payrollSheets = rawMatrix.sheets.filter((rs) =>
    rs.rows.some((r) => isPayrollHeaderRow(r))
  );
  const hasMultipleHistoricalSheets =
    payrollSheets.length > 1 &&
    payrollSheets.some((s) => /202\d/.test(s.sheetName));
  const sheetsToRead = hasMultipleHistoricalSheets
    ? [payrollSheets[0]]
    : payrollSheets.length > 0
      ? payrollSheets
      : rawMatrix.sheets;

  for (const rs of sheetsToRead) {
    let activeHeaders: string[] = [];
    let currentBranch = rs.sheetName || 'المركز الرئيسي';
    let branchCol = -1;
    let nameCol = -1;
    let gradeCol = -1;
    let basicCol = -1;
    let hospCol = -1;
    let housCol = -1;
    let profCol = -1;
    let mileCol = -1;
    let colCol = -1;
    let expCol = -1;
    let childCol = -1;
    let famCol = -1;
    let extraCol = -1;
    let bonusCol = -1;
    let extraNumericCols: { idx: number; label: string }[] = [];
    let extraTextCols: { idx: number; label: string }[] = [];
    let headerIdxSeen = -1;

    const configureHeaders = (hdrRow: (string | number)[], rowIdx: number) => {
      activeHeaders = hdrRow.map((x) => String(x ?? '').trim());
      headerIdxSeen = rowIdx;
      branchCol = findCol(activeHeaders, /ولاي|فرع|موقع|branch|state/);
      nameCol = findCol(activeHeaders, /اسم|موظف|name/);
      gradeCol = findCol(activeHeaders, /درج|grade/);
      // Prefer raw "الاساسي" (NOT "الاساسي بعد العلاوة" or "بعد 10%")
      basicCol = activeHeaders.findIndex((h) => {
        const l = h.toLowerCase();
        return /أساسي|اساسي|basic/.test(l) && !/بعد|جديد|after/.test(l);
      });
      if (basicCol < 0) basicCol = findCol(activeHeaders, /أساسي|اساسي|basic/);
      hospCol = activeHeaders.findIndex((h) => /ضياف|hosp/.test(h.toLowerCase()) && !/جديد|بعد/.test(h.toLowerCase()));
      if (hospCol < 0) hospCol = findCol(activeHeaders, /ضياف|hosp/);
      housCol = activeHeaders.findIndex((h) => /سكن|hous/.test(h.toLowerCase()) && !/جديد|بعد/.test(h.toLowerCase()));
      if (housCol < 0) housCol = findCol(activeHeaders, /سكن|hous/);
      profCol = activeHeaders.findIndex((h) => /مهني|prof/.test(h.toLowerCase()) && !/جديد|بعد/.test(h.toLowerCase()));
      if (profCol < 0) profCol = findCol(activeHeaders, /مهني|prof/);
      mileCol = findCol(activeHeaders, /ميل|مواصل|ترحيل|mile/);
      colCol = findCol(activeHeaders, /غلاء|معيش|cost/);
      expCol = findCol(activeHeaders, /مصاريف|نفق|exp/);
      childCol = findCol(activeHeaders, /أطفال|اطفال|child/);
      famCol = findCol(activeHeaders, /عائل|family/);
      extraCol = findCol(activeHeaders, /إضاف|اضاف|extra/);
      bonusCol = findCol(activeHeaders, /مكاف|منح|bonus/);

      const matchedCols = new Set(
        [
          branchCol, nameCol, gradeCol, basicCol, hospCol, housCol,
          profCol, mileCol, colCol, expCol, childCol, famCol, extraCol, bonusCol,
        ].filter((idx) => idx >= 0)
      );

      extraNumericCols = [];
      extraTextCols = [];
      activeHeaders.forEach((rawLabel, idx) => {
        if (matchedCols.has(idx)) return;
        const lbl = rawLabel.trim();
        if (!lbl || /^عمود\s*\d+$/.test(lbl) || isPlainNumericHeader(lbl) || /^\[object/.test(lbl)) return;
        if (/^(م|#|رقم|تسلسل|no\.?|id)$/i.test(lbl)) {
          extraTextCols.push({ idx, label: lbl });
          return;
        }
        // Skip calculated subtotal/derived columns from becoming duplicate "uploaded" allowances
        if (/^(جملة|إجمالي|اجمالي|المجموع|الإجمالي|العلاو|الزياد|الاساسى\s*بعد|الأساسي\s*بعد|بدل\s*اللبس|لبس|علاج|اجاز|اعياد|أعياد|م\s*الحكوم|التكلفة\s*الشاملة|المرتب\s*(الشهر|سنو)|امرتب|اجتماعي|ض\.?\s*المرتب|السابق|ال\s*\d+%|total|annual|monthly)/i.test(lbl)) {
          extraTextCols.push({ idx, label: lbl });
          return;
        }
        if (/جديد|بعد\s*(ال\s*)?\d+%/.test(lbl)) {
          extraTextCols.push({ idx, label: lbl });
          return;
        }
        // Peek upcoming rows to see whether this unrecognized column is numeric
        const sampleRows = rs.rows.slice(rowIdx + 1, rowIdx + 20);
        let numHits = 0;
        let nonEmpty = 0;
        for (const sr of sampleRows) {
          if (isPayrollHeaderRow(sr)) break;
          const raw = String(sr[idx] ?? '').trim();
          if (!raw) continue;
          nonEmpty++;
          if (/[0-9٠-٩]/.test(raw) && !/[^\d٠-٩.,\s()\-+ج.س$SDG]/i.test(raw)) numHits++;
        }
        if (nonEmpty > 0 && numHits / nonEmpty >= 0.6) {
          extraNumericCols.push({ idx, label: lbl });
          if (!discoveredMap.has(lbl)) {
            discoveredMap.set(lbl, {
              id: `auto-col-${discoveredMap.size + 1}-${lbl.replace(/\s+/g, '_').slice(0, 20)}`,
              label: lbl,
              formula: 'uploaded',
              includeInMonthly: true,
            });
          }
        } else {
          extraTextCols.push({ idx, label: lbl });
        }
      });
    };

    const readNum = (row: (string | number)[], col: number): number => {
      if (col < 0 || col >= row.length) return 0;
      const p = cleanNumericCell(row[col]);
      if (p.wasBlank) zeroedBlankNumerics++;
      if (p.wasCleaned) cleanedNumericCells++;
      return p.num;
    };

    let blockStartEmpIdx = employees.length;

    for (let rIdx = 0; rIdx < rs.rows.length; rIdx++) {
      const row = rs.rows[rIdx];
      if (!row || row.length === 0) continue;
      rawRowCount++;

      // Check for a new (or repeated per-branch) payroll header row
      if (isPayrollHeaderRow(row)) {
        configureHeaders(row, rIdx);
        blockStartEmpIdx = employees.length;
        continue;
      }

      // Check for branch banner row (e.g. "الولاية الشمالية" / "نافذة نهر النيل" / "الرئاسة")
      const banner = detectBranchBanner(row);
      if (banner) {
        currentBranch = banner;
        continue;
      }

      if (headerIdxSeen < 0) continue; // Ignore company title block above first header

      const firstCellText = String(row[0] ?? '').trim();
      const name = String(nameCol >= 0 ? row[nameCol] ?? '' : row[1] ?? '').trim();

      // Detect footer total rows that ALSO carry the branch name (e.g. col0: "نافذة شمال كردفان" | col1: "اجمالي")
      if (isPayrollTotalRowText(name)) {
        if (
          firstCellText &&
          !isPlainNumericHeader(firstCellText) &&
          /ولاي|نافذ|فرع|مكتب|الرئاس|المركز|الإدارة|ادارة|كردفان|الجزيرة|الشمالية|النيل|القضارف/.test(firstCellText)
        ) {
          for (let ei = blockStartEmpIdx; ei < employees.length; ei++) {
            employees[ei].branch = firstCellText;
          }
          currentBranch = firstCellText;
        }
        continue;
      }
      if (!name) continue;
      if (isPlainNumericHeader(name)) continue;

      const effBasicCol = basicCol >= 0 ? basicCol : 3;
      let basicVal = readNum(row, effBasicCol);
      const grade = gradeCol >= 0 ? String(row[gradeCol] ?? '').trim() : '';
      // Safeguard for shifted payroll rows (e.g. HQ block where basic sits one column right in "العلاوه")
      let colShift = 0;
      if (basicVal === 0 && grade && effBasicCol + 1 < row.length) {
        const nextVal = cleanNumericCell(row[effBasicCol + 1]).num;
        if (nextVal > 0) {
          basicVal = nextVal;
          colShift = 1;
        }
      }
      // Skip stray non-employee footer rows with no basic salary and no grade
      if (basicVal === 0 && !grade) continue;

      const branch =
        branchCol >= 0 && String(row[branchCol] ?? '').trim()
          ? String(row[branchCol]).trim()
          : currentBranch;

      const extraMeta: Record<string, string> = {};
      for (const tc of extraTextCols) {
        const val = String(row[tc.idx] ?? '').trim();
        if (val && val !== '[object Object]') extraMeta[tc.label] = val;
      }
      for (const nc of extraNumericCols) {
        const parsed = cleanNumericCell(row[nc.idx]);
        if (parsed.wasCleaned) cleanedNumericCells++;
        extraMeta[nc.label] = String(parsed.num);
      }

      const effCol = (c: number) => (c >= 0 ? c + colShift : -1);
      employees.push({
        id: `emp-up-${rs.sheetName}-${rIdx}-${Date.now()}`,
        branch,
        name,
        grade,
        basic: basicVal,
        hospitality: readNum(row, effCol(hospCol)),
        housing: readNum(row, effCol(housCol)),
        professional: readNum(row, effCol(profCol)),
        mileage: readNum(row, effCol(mileCol)),
        costOfLiving: readNum(row, effCol(colCol)),
        expenses: readNum(row, effCol(expCol)),
        childrenAllowance: readNum(row, effCol(childCol)),
        familyAllowance: readNum(row, effCol(famCol)),
        extraAllowances: readNum(row, effCol(extraCol)),
        annualBonus: readNum(row, effCol(bonusCol)),
        ...(Object.keys(extraMeta).length > 0 ? { extraMeta } : {}),
      });
    }
  }

  return {
    employees,
    discoveredColumns: Array.from(discoveredMap.values()),
    rawSheets: sheets,
    stats: {
      fileName: file.name,
      sheetCount: sheetsToRead.length,
      rawRowCount,
      ignoredBlankRows,
      ignoredDuplicateHeaders,
      zeroedBlankNumerics,
      cleanedNumericCells,
    },
  };
}

// =====================================================================
// Pipeline 5: Upload ANY Budget / Financial Workbook -> Full Analytical Report for Every Table
// =====================================================================
const round2 = (n: number) => Math.round(n * 100) / 100;
const fmtNum = (n: number) =>
  n.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 2 });

async function readWorkbookTableBlocks(file: File): Promise<{
  blocks: RawSheetPreview[];
  ignoredBlankRows: number;
  ignoredDuplicateHeaders: number;
}> {
  const blocks: RawSheetPreview[] = [];
  let ignoredDuplicateHeaders = 0;

  const finalizeBlock = (title: string, rawLines: (string | number)[][]) => {
    if (rawLines.length < 2) return;
    const maxCols = rawLines.reduce((m, r) => Math.max(m, r.length), 1);
    let headerIdx = rawLines.findIndex((r) => r.filter((c) => String(c).trim() !== '').length >= 2);
    if (headerIdx < 0) headerIdx = 0;

    // Optional single-cell title right above header
    let blockTitle = title;
    if (headerIdx > 0) {
      const titleCells = rawLines[headerIdx - 1].map((c) => String(c).trim()).filter(Boolean);
      if (titleCells.length === 1 && titleCells[0].length <= 80) {
        blockTitle = `${title} — ${titleCells[0]}`;
      }
    }

    const headers = rawLines[headerIdx].map((h, i) =>
      String(h ?? '').trim() !== '' ? String(h).trim() : `عمود ${i + 1}`
    );
    while (headers.length < maxCols) headers.push(`عمود ${headers.length + 1}`);
    const headerSig = headers.map((h) => h.trim()).join('|');

    const bodyRows: (string | number)[][] = [];
    for (let r = headerIdx + 1; r < rawLines.length; r++) {
      const padded = [...rawLines[r]];
      while (padded.length < maxCols) padded.push('');
      const sig = padded.map((c) => String(c).trim()).join('|');
      if (sig === headerSig) {
        ignoredDuplicateHeaders++;
        continue;
      }
      bodyRows.push(padded.slice(0, maxCols));
    }
    if (bodyRows.length === 0) return;

    blocks.push({
      sheetName: blockTitle,
      headers,
      rows: bodyRows,
    });
  };

  const { sheets: rawSheets, ignoredBlankRows } = await loadWorkbookSheetsAsMatrix(file);
  const isDelimitedText = /\.(csv|tsv|txt)$/i.test(file.name.trim());

  for (const rs of rawSheets) {
    const sheetTitle = rs.sheetName || 'ورقة عمل';
    const subBlocks: (string | number)[][][] = [];
    let current: (string | number)[][] = [];
    let blankStreak = 0;

    for (const vals of rs.rows) {
      if (vals.length === 0) {
        blankStreak++;
        // Treat >=1 empty row in CSV/TXT or >=2 consecutive empty rows in Excel as table boundary
        const threshold = isDelimitedText ? 1 : 2;
        if (blankStreak >= threshold && current.length >= 2) {
          subBlocks.push(current);
          current = [];
        }
        continue;
      }
      blankStreak = 0;
      current.push(vals);
    }
    if (current.length >= 2) subBlocks.push(current);

    if (subBlocks.length === 1) {
      finalizeBlock(isDelimitedText ? 'الجدول الرئيسي' : sheetTitle, subBlocks[0]);
    } else {
      subBlocks.forEach((blk, idx) =>
        finalizeBlock(
          isDelimitedText ? `جدول ${idx + 1}` : `${sheetTitle} (جدول ${idx + 1})`,
          blk
        )
      );
    }
  }

  return { blocks, ignoredBlankRows, ignoredDuplicateHeaders };
}

export async function ingestBudgetAndAnalyzeFile(file: File): Promise<{
  reports: AnalyticalTableReport[];
  rawSheets: RawSheetPreview[];
  stats: IngestionStats;
}> {
  const { blocks, ignoredBlankRows, ignoredDuplicateHeaders } = await readWorkbookTableBlocks(file);
  if (blocks.length === 0) {
    throw new Error('الملف المرفوع فارغ أو لا يحتوي على جداول قابلة للتحليل.');
  }

  let zeroedBlankNumerics = 0;
  let cleanedNumericCells = 0;
  let rawRowCount = 0;

  const reports: AnalyticalTableReport[] = blocks.map((blk, blkIdx) => {
    rawRowCount += blk.rows.length;
    const labelCol = findLabelCol(blk.headers);

    // Exclude pre-calculated grand total rows from statistical aggregation while keeping them in tableData
    const dataRows = blk.rows.filter((r) => {
      const lbl = String(r[labelCol] ?? '').trim();
      return !/^(إجمالي|اجمالي|مجموع|المجموع|جملة|total|grand total)/i.test(lbl);
    });
    const effectiveRows = dataRows.length > 0 ? dataRows : blk.rows;

    // Detect numeric columns
    const numericCols: { idx: number; header: string; values: number[]; blanks: number; negatives: number }[] = [];
    blk.headers.forEach((h, colIdx) => {
      if (colIdx === labelCol) return;
      const values: number[] = [];
      let nonEmpty = 0;
      let numericLike = 0;
      let blanks = 0;
      let negatives = 0;

      for (const row of effectiveRows) {
        const raw = row[colIdx];
        const parsed = cleanNumericCell(raw);
        if (parsed.wasCleaned) cleanedNumericCells++;
        if (parsed.wasBlank) {
          blanks++;
          zeroedBlankNumerics++;
          values.push(0);
          continue;
        }
        nonEmpty++;
        const rawStr = String(raw ?? '').trim();
        if (/^[\s()\-+0-9٠-٩.,%ج.سSDGUSD]+$/i.test(rawStr) || typeof raw === 'number') {
          numericLike++;
        }
        if (parsed.num < 0) negatives++;
        values.push(parsed.num);
      }

      if (nonEmpty > 0 && numericLike / nonEmpty >= 0.6) {
        numericCols.push({ idx: colIdx, header: h, values, blanks, negatives });
      }
    });

    // Check duplicate labels
    const seenLabels = new Map<string, number>();
    let duplicateCount = 0;
    for (const row of effectiveRows) {
      const lbl = String(row[labelCol] ?? '').trim();
      if (!lbl) continue;
      const count = (seenLabels.get(lbl) ?? 0) + 1;
      seenLabels.set(lbl, count);
      if (count === 2) duplicateCount++;
    }

    const primary = numericCols[numericCols.length - 1] ?? numericCols[0];
    const secondary = numericCols.length >= 2 ? numericCols[numericCols.length - 2] : undefined;

    const kpis: { label: string; value: string }[] = [
      { label: 'عدد الصفوف المحللة', value: `${effectiveRows.length}` },
      { label: 'عدد الأعمدة الرقمية', value: `${numericCols.length}` },
    ];

    const topDrivers: string[] = [];
    const auditNotes: string[] = [];
    let narrative = `يتضمن جدول «${blk.sheetName}» عدد ${effectiveRows.length} سجل و${blk.headers.length} أعمدة (${numericCols.length} منها أعمدة رقمية تحليلية).`;

    if (primary) {
      const sum = round2(primary.values.reduce((a, b) => a + b, 0));
      const avg = primary.values.length > 0 ? round2(sum / primary.values.length) : 0;
      const maxVal = Math.max(...primary.values);
      const minVal = Math.min(...primary.values);

      kpis.push({ label: `إجمالي (${primary.header})`, value: fmtNum(sum) });
      kpis.push({ label: `متوسط (${primary.header})`, value: fmtNum(avg) });

      narrative += ` يبلغ إجمالي عمود «${primary.header}» نحو ${fmtNum(sum)} بمتوسط ${fmtNum(avg)} لكل بند، وتتراوح القيم بين حد أدنى ${fmtNum(minVal)} وحد أعلى ${fmtNum(maxVal)}.`;

      if (secondary) {
        const secSum = round2(secondary.values.reduce((a, b) => a + b, 0));
        const diff = round2(sum - secSum);
        const pct = secSum !== 0 ? round2((diff / Math.abs(secSum)) * 100) : null;
        narrative += ` وبالمقارنة مع عمود «${secondary.header}» (${fmtNum(secSum)})، يُسجَّل تغير قدره ${fmtNum(diff)}${
          pct !== null ? ` (${pct > 0 ? '+' : ''}${pct}%)` : ''
        }.`;
      }

      // Top 5 drivers
      const ranked = effectiveRows
        .map((r, i) => ({
          label: String(r[labelCol] ?? `صف ${i + 1}`).trim() || `صف ${i + 1}`,
          value: primary.values[i] ?? 0,
        }))
        .filter((x) => x.value !== 0)
        .sort((a, b) => Math.abs(b.value) - Math.abs(a.value));

      const absTotal = ranked.reduce((a, b) => a + Math.abs(b.value), 0);
      ranked.slice(0, 5).forEach((item) => {
        const share = absTotal > 0 ? round2((Math.abs(item.value) / absTotal) * 100) : 0;
        topDrivers.push(`${item.label}: ${fmtNum(item.value)} (${share}% من الوزن النسبي)`);
      });

      if (ranked.length > 0 && absTotal > 0) {
        const topShare = round2((Math.abs(ranked[0].value) / absTotal) * 100);
        if (topShare >= 40) {
          auditNotes.push(
            `تركّز مرتفع: يستحوذ البند «${ranked[0].label}» وحده على ${topShare}% من إجمالي «${primary.header}»، يُنصح بمراجعة توزيع المخاطر والتحقق من مستنداته.`
          );
        }
      }

      const totalNegatives = numericCols.reduce((a, c) => a + c.negatives, 0);
      const totalBlanks = numericCols.reduce((a, c) => a + c.blanks, 0);
      if (totalNegatives > 0) {
        auditNotes.push(
          `رُصدت ${totalNegatives} قيمة سالبة في الأعمدة الرقمية؛ تأكد من كونها عجزاً/خسارة أو استبعاداً محاسبياً مقصوداً.`
        );
      }
      if (totalBlanks > 0) {
        auditNotes.push(
          `تم تصفير ${totalBlanks} خلية رقمية فارغة أثناء المعالجة لضمان دقة الجمع والمعادلات.`
        );
      }
    } else {
      kpis.push({ label: 'إجمالي الأعمدة', value: `${blk.headers.length}` });
      kpis.push({ label: 'نوع الجدول', value: 'وصفي / نصي' });
      narrative += ' يحتوي الجدول على بيانات وصفية أو تصنيفية بدون أعمدة رقمية رئيسية للجمع.';
    }

    if (duplicateCount > 0) {
      auditNotes.push(`تم رصد ${duplicateCount} تسمية مكررة في عمود البيان؛ يُوصى بالتحقق لمنع الازدواجية.`);
    }
    if (auditNotes.length === 0) {
      auditNotes.push('البيانات متسقة ولا توجد خلايا شاذة أو قيم سالبة غير مفسرة أو تكرار في البنود.');
    }
    auditNotes.push(
      `تم تجهيز هذا التقرير وجدوله للتصدير الفوري إلى ملف Excel مستقل بالمعادلات أو للطباعة بصيغة PDF.`
    );

    return {
      id: `up-rep-${Date.now()}-${blkIdx}`,
      tableTitle: blk.sheetName,
      scope: 'uploaded_table',
      sourceFileName: file.name,
      kpis,
      narrative,
      topDrivers,
      auditNotesAndRecommendations: auditNotes,
      tableData: {
        headers: blk.headers,
        rows: blk.rows,
      },
    };
  });

  return {
    reports,
    rawSheets: blocks,
    stats: {
      fileName: file.name,
      sheetCount: blocks.length,
      rawRowCount,
      ignoredBlankRows,
      ignoredDuplicateHeaders,
      zeroedBlankNumerics,
      cleanedNumericCells,
    },
  };
}

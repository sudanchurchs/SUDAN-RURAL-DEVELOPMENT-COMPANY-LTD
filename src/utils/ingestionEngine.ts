import ExcelJS from 'exceljs';
import type {
  BalanceCategory,
  BalanceSheetLine,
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

function splitCsvLine(line: string): string[] {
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
    } else if (ch === ',' && !inQuotes) {
      out.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

export async function readSpreadsheetAllSheets(file: File): Promise<{
  sheets: RawSheetPreview[];
  ignoredBlankRows: number;
  ignoredDuplicateHeaders: number;
}> {
  const lower = file.name.toLowerCase();
  let ignoredBlankRows = 0;
  let ignoredDuplicateHeaders = 0;

  if (lower.endsWith('.csv')) {
    const text = (await file.text()).replace(/^\uFEFF/, '');
    const allLines = text.split(/\r?\n/);
    const nonEmpty: string[][] = [];
    for (const line of allLines) {
      if (!line.trim()) {
        ignoredBlankRows++;
        continue;
      }
      const cols = splitCsvLine(line);
      if (cols.every((c) => !c)) {
        ignoredBlankRows++;
        continue;
      }
      nonEmpty.push(cols);
    }
    if (nonEmpty.length === 0) return { sheets: [], ignoredBlankRows, ignoredDuplicateHeaders };

    const headers = nonEmpty[0].map((h, i) => h || `عمود ${i + 1}`);
    const headerSig = headers.join('|');
    const bodyRows: (string | number)[][] = [];
    for (let i = 1; i < nonEmpty.length; i++) {
      const row = nonEmpty[i];
      if (row.join('|') === headerSig) {
        ignoredDuplicateHeaders++;
        continue;
      }
      const padded: (string | number)[] = [...row];
      while (padded.length < headers.length) padded.push('');
      bodyRows.push(padded.slice(0, headers.length));
    }
    return {
      sheets: [{ sheetName: 'البيانات', headers, rows: bodyRows }],
      ignoredBlankRows,
      ignoredDuplicateHeaders,
    };
  }

  const buf = await file.arrayBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);

  const sheets: RawSheetPreview[] = [];
  for (const ws of wb.worksheets) {
    if (ws.rowCount === 0) continue;
    const rawRows: (string | number)[][] = [];
    let maxCols = 0;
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
        continue;
      }
      maxCols = Math.max(maxCols, vals.length);
      rawRows.push(vals);
    }
    if (rawRows.length === 0) continue;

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
      sheetName: ws.name || `ورقة ${sheets.length + 1}`,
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

export function classifyBalanceCategory(label: string): BalanceCategory {
  const s = label.toLowerCase();
  if (/مجمع.*إهلاك|مجمع.*اهلاك|accumulated/.test(s)) return 'accumulated_depreciation';
  if (/نقد|خزين|صندوق|بنوك محلية|cash|bank/.test(s)) return 'current_asset_cash';
  if (/بنك مركزي|مركزي|central bank|reserve/.test(s)) return 'current_asset_cb';
  if (/مدين|ذمم مدين|مستحق لنا|مقدم|receivab/.test(s)) return 'current_asset_receivables';
  if (/استثمار|محفظة|تمويل|سلف|invest|portfolio|loan/.test(s)) return 'investment_asset';
  if (/أصل ثابت|أصول ثابت|اصول ثابت|عقار|سيار|مركب|أجهز|أثاث|fixed asset|property|equipment/.test(s)) return 'fixed_asset_gross';
  if (/أصول أخرى|اصول اخرى|تحت التنفيذ|other asset/.test(s)) return 'other_asset';
  if (/مخصص|provision/.test(s)) return 'provisions_liability';
  if (/طويل.*الأجل|طويل.*الاجل|قروض طويلة|long.?term/.test(s)) return 'long_term_liability';
  if (/دائن|ذمم دائن|التزام.*قصير|قصيرة الأجل|ودائع عملاء|payable|current liabilit/.test(s)) return 'current_liability';
  if (/رأس المال|راس المال|capital/.test(s)) return 'capital';
  if (/احتياط|reserve/.test(s)) return 'reserves';
  if (/أرباح مرحلة|ارباح مرحلة|مدور|retained/.test(s)) return 'retained_earnings';
  if (/ربح الفترة|خسارة الفترة|أرباح الفترة|صافي ربح|period profit|net income/.test(s)) return 'period_profit';
  return 'other_liability';
}

export async function ingestIncomeStatementFile(file: File): Promise<{
  lines: IncomeStatementLine[];
  rawSheets: RawSheetPreview[];
  stats: IngestionStats;
}> {
  const { sheets, ignoredBlankRows, ignoredDuplicateHeaders } = await readSpreadsheetAllSheets(file);
  if (sheets.length === 0) {
    throw new Error('الملف المرفوع فارغ أو لا يحتوي على بيانات قابلة للقراءة.');
  }

  let zeroedBlankNumerics = 0;
  let cleanedNumericCells = 0;
  let rawRowCount = 0;
  const lines: IncomeStatementLine[] = [];

  for (const sh of sheets) {
    rawRowCount += sh.rows.length;
    const hLower = sh.headers.map((h) => h.toLowerCase());
    const labelCol = Math.max(
      0,
      hLower.findIndex((h) => /بند|بيان|اسم|وصف|حساب|item|account|description/.test(h))
    );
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
  const { sheets, ignoredBlankRows, ignoredDuplicateHeaders } = await readSpreadsheetAllSheets(file);
  if (sheets.length === 0) {
    throw new Error('الملف المرفوع فارغ أو لا يحتوي على بيانات قابلة للقراءة.');
  }

  let zeroedBlankNumerics = 0;
  let cleanedNumericCells = 0;
  let rawRowCount = 0;
  const lines: BalanceSheetLine[] = [];

  for (const sh of sheets) {
    rawRowCount += sh.rows.length;
    const hLower = sh.headers.map((h) => h.toLowerCase());
    const labelCol = Math.max(
      0,
      hLower.findIndex((h) => /بند|بيان|اسم|وصف|حساب|item|account|description/.test(h))
    );
    const amtCol = hLower.findIndex(
      (h, idx) => idx !== labelCol && /مبلغ|رصيد|قيمة|amount|balance|total/.test(h)
    );
    const effAmtCol = amtCol >= 0 ? amtCol : labelCol + 1 < sh.headers.length ? labelCol + 1 : 1;

    sh.rows.forEach((row, rIdx) => {
      const label = String(row[labelCol] ?? '').trim();
      if (!label) return;
      if (/^(إجمالي|اجمالي|مجموع|total)/i.test(label)) return;

      const parsed = cleanNumericCell(row[effAmtCol]);
      if (parsed.wasBlank) zeroedBlankNumerics++;
      if (parsed.wasCleaned) cleanedNumericCells++;

      lines.push({
        id: `bs-up-${sh.sheetName}-${rIdx}`,
        label,
        category: classifyBalanceCategory(label),
        amount: parsed.num,
        originalDisplay: parsed.originalDisplay,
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

export async function ingestPayrollFile(file: File): Promise<{
  employees: PayrollEmployeeRaw[];
  rawSheets: RawSheetPreview[];
  stats: IngestionStats;
}> {
  const { sheets, ignoredBlankRows, ignoredDuplicateHeaders } = await readSpreadsheetAllSheets(file);
  if (sheets.length === 0) {
    throw new Error('ملف المرتبات فارغ أو لا يحتوي على صفوف صالحة.');
  }

  let zeroedBlankNumerics = 0;
  let cleanedNumericCells = 0;
  let rawRowCount = 0;
  const employees: PayrollEmployeeRaw[] = [];

  const findCol = (headers: string[], regex: RegExp) =>
    headers.findIndex((h) => regex.test(h.toLowerCase()));

  for (const sh of sheets) {
    rawRowCount += sh.rows.length;
    const h = sh.headers;
    const branchCol = findCol(h, /ولاي|فرع|موقع|branch|state/);
    const nameCol = findCol(h, /اسم|موظف|name/);
    const gradeCol = findCol(h, /درج|grade/);
    const basicCol = findCol(h, /أساسي|اساسي|basic/);
    const hospCol = findCol(h, /ضياف|hosp/);
    const housCol = findCol(h, /سكن|hous/);
    const profCol = findCol(h, /مهني|prof/);
    const mileCol = findCol(h, /ميل|مواصل|ترحيل|mile/);
    const colCol = findCol(h, /غلاء|معيش|cost/);
    const expCol = findCol(h, /مصاريف|نفق|exp/);
    const childCol = findCol(h, /أطفال|اطفال|child/);
    const famCol = findCol(h, /عائل|family/);
    const extraCol = findCol(h, /إضاف|اضاف|أخرى|extra/);
    const bonusCol = findCol(h, /مكاف|منح|bonus/);

    const readNum = (row: (string | number)[], col: number): number => {
      if (col < 0) return 0;
      const p = cleanNumericCell(row[col]);
      if (p.wasBlank) zeroedBlankNumerics++;
      if (p.wasCleaned) cleanedNumericCells++;
      return p.num;
    };

    sh.rows.forEach((row, rIdx) => {
      const name = String(nameCol >= 0 ? row[nameCol] ?? '' : row[1] ?? '').trim();
      if (!name || /^(إجمالي|اجمالي|المجموع|total)/i.test(name)) return;

      const branch =
        branchCol >= 0 && String(row[branchCol] ?? '').trim()
          ? String(row[branchCol]).trim()
          : sh.sheetName || 'المركز الرئيسي';
      const grade = gradeCol >= 0 ? String(row[gradeCol] ?? '').trim() : '';

      employees.push({
        id: `emp-up-${sh.sheetName}-${rIdx}-${Date.now()}`,
        branch,
        name,
        grade,
        basic: readNum(row, basicCol >= 0 ? basicCol : 3),
        hospitality: readNum(row, hospCol),
        housing: readNum(row, housCol),
        professional: readNum(row, profCol),
        mileage: readNum(row, mileCol),
        costOfLiving: readNum(row, colCol),
        expenses: readNum(row, expCol),
        childrenAllowance: readNum(row, childCol),
        familyAllowance: readNum(row, famCol),
        extraAllowances: readNum(row, extraCol),
        annualBonus: readNum(row, bonusCol),
      });
    });
  }

  return {
    employees,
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

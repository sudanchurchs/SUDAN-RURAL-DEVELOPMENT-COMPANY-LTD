import type {
  AnalyticalTableReport,
  AssistantMessage,
  BalanceSheetLine,
  BudgetGrowthSettings,
  GasConfig,
  IncomeStatementLine,
  IngestionStats,
  PayrollEmployeeRaw,
  PayrollSettings,
  RawSheetPreview,
} from '../types/finance';

export type UploadPipelineId = 'pipeline1' | 'pipeline2' | 'pipeline4' | 'pipeline5';

export interface SavedUploadedFile {
  id: string;
  pipeline: UploadPipelineId;
  fileName: string;
  fileSize: number;
  mimeType: string;
  uploadedAt: string;
  summary: string;
  stats: IngestionStats;
  data: ArrayBuffer;
}

export type SavedUploadedFileMeta = Omit<SavedUploadedFile, 'data'>;

export interface WorkspaceSnapshot {
  periodLabel: string;
  targetYear: string;
  incomeLines: IncomeStatementLine[];
  p1OriginalNetProfit: number | null;
  balanceLines: BalanceSheetLine[];
  employees: PayrollEmployeeRaw[];
  payrollSettings: PayrollSettings;
  budgetSettings: BudgetGrowthSettings;
  openingAccumDepr: number | null;
  gasConfig: GasConfig;
  p1Raw: { sheets: RawSheetPreview[]; stats: IngestionStats } | null;
  p2Raw: { sheets: RawSheetPreview[]; stats: IngestionStats } | null;
  p4Raw: { sheets: RawSheetPreview[]; stats: IngestionStats } | null;
  p5Stats: IngestionStats | null;
  uploadedReports: AnalyticalTableReport[];
  customReports: AnalyticalTableReport[];
  messages: AssistantMessage[];
  updatedAt: string;
}

const DB_NAME = 'srdc_workspace_db_v1';
const DB_VERSION = 1;
const STORE_WORKSPACE = 'workspace';
const STORE_FILES = 'files';
const WORKSPACE_KEY = 'current';
const LS_FALLBACK_KEY = 'srdc_v4_workspace_backup';

const LEGACY_LOCALSTORAGE_PREFIXES = ['srdc_v1_', 'srdc_v2_', 'srdc_v3_'];

/** Permanently removes any legacy cached demo/sample data from localStorage */
export function purgeLegacySampleStorage(): void {
  try {
    const keysToRemove: string[] = [];
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && LEGACY_LOCALSTORAGE_PREFIXES.some((p) => k.startsWith(p))) {
        keysToRemove.push(k);
      }
    }
    for (const k of keysToRemove) {
      localStorage.removeItem(k);
    }
  } catch {
    // ignore storage errors in restricted environments
  }
}

function isIndexedDBAvailable(): boolean {
  return typeof indexedDB !== 'undefined' && indexedDB !== null;
}

let dbPromise: Promise<IDBDatabase> | null = null;

function openDB(): Promise<IDBDatabase> {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise<IDBDatabase>((resolve, reject) => {
    if (!isIndexedDBAvailable()) {
      reject(new Error('IndexedDB is unavailable'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_WORKSPACE)) {
        db.createObjectStore(STORE_WORKSPACE);
      }
      if (!db.objectStoreNames.contains(STORE_FILES)) {
        db.createObjectStore(STORE_FILES, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => {
      dbPromise = null;
      reject(req.error ?? new Error('Failed to open IndexedDB'));
    };
  });
  return dbPromise;
}

function safeArray<T>(val: unknown): T[] {
  return Array.isArray(val) ? (val as T[]) : [];
}

function normalizeSnapshot(raw: unknown): WorkspaceSnapshot | null {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const obj = raw as Record<string, unknown>;
  return {
    periodLabel: typeof obj.periodLabel === 'string' ? obj.periodLabel : '',
    targetYear: typeof obj.targetYear === 'string' ? obj.targetYear : '',
    incomeLines: safeArray<IncomeStatementLine>(obj.incomeLines),
    p1OriginalNetProfit:
      typeof obj.p1OriginalNetProfit === 'number' && Number.isFinite(obj.p1OriginalNetProfit)
        ? obj.p1OriginalNetProfit
        : null,
    balanceLines: safeArray<BalanceSheetLine>(obj.balanceLines),
    employees: safeArray<PayrollEmployeeRaw>(obj.employees),
    payrollSettings:
      obj.payrollSettings && typeof obj.payrollSettings === 'object'
        ? (obj.payrollSettings as PayrollSettings)
        : ({
            ratePercent: 0,
            applyScope: 'basic_and_linked',
            clothingMonths: 0,
            scaleLinkedAllowances: true,
            customColumns: [],
          } as PayrollSettings),
    budgetSettings:
      obj.budgetSettings && typeof obj.budgetSettings === 'object'
        ? (obj.budgetSettings as BudgetGrowthSettings)
        : ({
            revenueGrowthPercent: 0,
            directCostGrowthPercent: 0,
            adminExpenseGrowthPercent: 0,
            depreciationGrowthPercent: 0,
            provisionsGrowthPercent: 0,
            otherExpenseGrowthPercent: 0,
            taxZakatRatePercent: 0,
            capexBudget2027: 0,
            linkPayrollToPipeline4: true,
          } as BudgetGrowthSettings),
    openingAccumDepr:
      typeof obj.openingAccumDepr === 'number' && Number.isFinite(obj.openingAccumDepr)
        ? obj.openingAccumDepr
        : null,
    gasConfig:
      obj.gasConfig && typeof obj.gasConfig === 'object'
        ? (obj.gasConfig as GasConfig)
        : { webAppUrl: '' },
    p1Raw:
      obj.p1Raw && typeof obj.p1Raw === 'object'
        ? (obj.p1Raw as { sheets: RawSheetPreview[]; stats: IngestionStats })
        : null,
    p2Raw:
      obj.p2Raw && typeof obj.p2Raw === 'object'
        ? (obj.p2Raw as { sheets: RawSheetPreview[]; stats: IngestionStats })
        : null,
    p4Raw:
      obj.p4Raw && typeof obj.p4Raw === 'object'
        ? (obj.p4Raw as { sheets: RawSheetPreview[]; stats: IngestionStats })
        : null,
    p5Stats:
      obj.p5Stats && typeof obj.p5Stats === 'object' ? (obj.p5Stats as IngestionStats) : null,
    uploadedReports: safeArray<AnalyticalTableReport>(obj.uploadedReports),
    customReports: safeArray<AnalyticalTableReport>(obj.customReports),
    messages: safeArray<AssistantMessage>(obj.messages),
    updatedAt: typeof obj.updatedAt === 'string' ? obj.updatedAt : '',
  };
}

export async function loadWorkspace(): Promise<WorkspaceSnapshot | null> {
  if (isIndexedDBAvailable()) {
    try {
      const db = await openDB();
      const result = await new Promise<unknown>((resolve, reject) => {
        const tx = db.transaction(STORE_WORKSPACE, 'readonly');
        const store = tx.objectStore(STORE_WORKSPACE);
        const req = store.get(WORKSPACE_KEY);
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
      const normalized = normalizeSnapshot(result);
      if (normalized) return normalized;
    } catch {
      // fall through to localStorage backup
    }
  }
  try {
    const lsRaw = localStorage.getItem(LS_FALLBACK_KEY);
    if (!lsRaw) return null;
    return normalizeSnapshot(JSON.parse(lsRaw));
  } catch {
    return null;
  }
}

export async function saveWorkspace(snapshot: WorkspaceSnapshot): Promise<boolean> {
  let savedToIdb = false;
  if (isIndexedDBAvailable()) {
    try {
      const db = await openDB();
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction(STORE_WORKSPACE, 'readwrite');
        const store = tx.objectStore(STORE_WORKSPACE);
        store.put(snapshot, WORKSPACE_KEY);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB transaction aborted'));
      });
      savedToIdb = true;
    } catch {
      savedToIdb = false;
    }
  }

  // Keep a fallback JSON backup in localStorage only when IndexedDB failed or payload is small
  if (!savedToIdb) {
    try {
      localStorage.setItem(LS_FALLBACK_KEY, JSON.stringify(snapshot));
      return true;
    } catch {
      return false;
    }
  }

  // Clear stale fallback copy once IndexedDB succeeds so it doesn't waste localStorage quota
  try {
    localStorage.removeItem(LS_FALLBACK_KEY);
  } catch {
    // ignore
  }
  return true;
}

export async function saveUploadedFile(record: SavedUploadedFile): Promise<boolean> {
  if (!isIndexedDBAvailable()) return false;
  try {
    const db = await openDB();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_FILES, 'readwrite');
      const store = tx.objectStore(STORE_FILES);
      store.put(record);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error ?? new Error('IndexedDB file save aborted'));
    });
    return true;
  } catch {
    return false;
  }
}

export async function listUploadedFiles(): Promise<SavedUploadedFileMeta[]> {
  if (!isIndexedDBAvailable()) return [];
  try {
    const db = await openDB();
    const all = await new Promise<SavedUploadedFile[]>((resolve, reject) => {
      const tx = db.transaction(STORE_FILES, 'readonly');
      const store = tx.objectStore(STORE_FILES);
      const req = store.getAll();
      req.onsuccess = () => resolve(Array.isArray(req.result) ? req.result : []);
      req.onerror = () => reject(req.error);
    });
    return all
      .map(({ data: _data, ...meta }) => meta)
      .sort((a, b) => (b.uploadedAt || '').localeCompare(a.uploadedAt || ''));
  } catch {
    return [];
  }
}

export async function getUploadedFile(id: string): Promise<SavedUploadedFile | null> {
  if (!isIndexedDBAvailable()) return null;
  try {
    const db = await openDB();
    const item = await new Promise<SavedUploadedFile | undefined>((resolve, reject) => {
      const tx = db.transaction(STORE_FILES, 'readonly');
      const store = tx.objectStore(STORE_FILES);
      const req = store.get(id);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    return item ?? null;
  } catch {
    return null;
  }
}

export async function downloadUploadedFile(id: string): Promise<boolean> {
  const rec = await getUploadedFile(id);
  if (!rec) return false;
  const blob = new Blob([rec.data], {
    type: rec.mimeType || 'application/octet-stream',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = rec.fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return true;
}

export async function deleteUploadedFile(id: string): Promise<boolean> {
  if (!isIndexedDBAvailable()) return false;
  try {
    const db = await openDB();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_FILES, 'readwrite');
      tx.objectStore(STORE_FILES).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    return true;
  } catch {
    return false;
  }
}

export async function clearAllStoredData(): Promise<void> {
  purgeLegacySampleStorage();
  try {
    localStorage.removeItem(LS_FALLBACK_KEY);
    const keysToRemove: string[] = [];
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith('srdc_')) {
        keysToRemove.push(k);
      }
    }
    for (const k of keysToRemove) {
      localStorage.removeItem(k);
    }
  } catch {
    // ignore
  }
  if (isIndexedDBAvailable()) {
    try {
      const db = await openDB();
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction([STORE_WORKSPACE, STORE_FILES], 'readwrite');
        tx.objectStore(STORE_WORKSPACE).clear();
        tx.objectStore(STORE_FILES).clear();
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
    } catch {
      // ignore
    }
  }
}

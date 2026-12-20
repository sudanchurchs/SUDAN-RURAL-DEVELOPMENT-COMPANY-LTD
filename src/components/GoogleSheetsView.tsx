import { useState } from 'react';
import {
  Check,
  CheckCircle2,
  CloudUpload,
  Copy,
  Database,
  Download,
  ExternalLink,
  Loader2,
  RefreshCw,
} from 'lucide-react';
import type { GasConfig } from '../types/finance';
import {
  GOOGLE_APPS_SCRIPT_CODE,
  GOOGLE_APPS_SCRIPT_VERSION,
} from '../utils/googleAppsScriptTemplate';

interface GoogleSheetsViewProps {
  gasConfig: GasConfig;
  onSaveGasConfig: (cfg: GasConfig) => void;
  onTestConnection: (url: string) => Promise<void>;
  onSyncSummaryToSheet: () => Promise<void>;
  isTesting: boolean;
  isSyncing: boolean;
  onNotify: (msg: string, isError?: boolean) => void;
}

export function GoogleSheetsView({
  gasConfig,
  onSaveGasConfig,
  onTestConnection,
  onSyncSummaryToSheet,
  isTesting,
  isSyncing,
  onNotify,
}: GoogleSheetsViewProps) {
  const [urlInput, setUrlInput] = useState(gasConfig.webAppUrl);
  const [copiedCode, setCopiedCode] = useState(false);

  const handleSave = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = urlInput.trim();
    if (trimmed && !/^https:\/\/script\.google\.com\//.test(trimmed)) {
      onNotify('يرجى إدخال رابط يبدأ بـ https://script.google.com/', true);
      return;
    }
    onSaveGasConfig({ ...gasConfig, webAppUrl: trimmed });
    onNotify(trimmed ? 'تم حفظ رابط Google Apps Script.' : 'تم مسح الرابط.');
  };

  const handleCopyCode = async () => {
    try {
      await navigator.clipboard.writeText(GOOGLE_APPS_SCRIPT_CODE);
      setCopiedCode(true);
      onNotify('تم نسخ كود Google Apps Script بنجاح.');
      window.setTimeout(() => setCopiedCode(false), 2000);
    } catch {
      onNotify('تعذر نسخ الكود.', true);
    }
  };

  const handleDownloadCode = () => {
    const blob = new Blob([GOOGLE_APPS_SCRIPT_CODE], {
      type: 'text/plain;charset=utf-8',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Code_v${GOOGLE_APPS_SCRIPT_VERSION}.gs`;
    a.rel = 'noopener';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.setTimeout(() => URL.revokeObjectURL(url), 5000);
    onNotify('تم تنزيل كود Google Apps Script المحدّث بنجاح.');
  };

  const safeSheetUrl =
    gasConfig.connectedSheetUrl &&
    /^https:\/\/docs\.google\.com\/spreadsheets\//.test(gasConfig.connectedSheetUrl)
      ? gasConfig.connectedSheetUrl
      : '';

  return (
    <div className="space-y-6">
      <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-6 space-y-4 shadow-sm">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-lg bg-[#ECFDF5] flex items-center justify-center shrink-0">
              <Database className="w-5 h-5 text-[#047857]" />
            </div>
            <div>
              <h2 className="text-base font-extrabold text-[#0B1F3A]">
                مزامنة مع Google Sheet و Google Apps Script (اختياري)
              </h2>
              <p className="text-xs text-slate-600">
                يمكنك حفظ نتائج الرواجع الشهرية وجداول المرتبات والموازنة مباشرة في ملف Google Sheet الخاص بك.
              </p>
            </div>
          </div>

          {safeSheetUrl && (
            <a
              href={safeSheetUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#ECFDF5] text-[#047857] text-xs font-bold hover:bg-[#d1fae5] shrink-0"
            >
              <CheckCircle2 className="w-4 h-4" />
              <span>{gasConfig.connectedSheetName || 'فتح الملف المتصل'}</span>
              <ExternalLink className="w-3.5 h-3.5" />
            </a>
          )}
        </div>

        <form onSubmit={handleSave} className="space-y-2.5">
          <label htmlFor="gas-url" className="block text-xs font-bold text-[#0B1F3A]">
            رابط Web App من Google Apps Script
          </label>
          <div className="flex flex-col sm:flex-row gap-2">
            <input
              id="gas-url"
              type="url"
              dir="ltr"
              value={urlInput}
              onChange={(e) => setUrlInput(e.target.value)}
              placeholder="https://script.google.com/macros/s/.../exec"
              className="flex-1 px-3.5 py-2 text-xs sm:text-sm font-mono bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#C89B3C]"
            />
            <button
              type="submit"
              className="px-4 py-2 rounded-lg bg-[#0B1F3A] text-white text-xs font-bold hover:bg-[#122E53] cursor-pointer shrink-0"
            >
              حفظ الرابط
            </button>
          </div>
        </form>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            disabled={isTesting || !urlInput.trim()}
            onClick={() => void onTestConnection(urlInput.trim())}
            className="px-3.5 py-2 rounded-lg border border-[#059669] text-[#047857] text-xs font-bold hover:bg-[#ECFDF5] disabled:opacity-50 flex items-center gap-1.5 cursor-pointer"
          >
            {isTesting ? <Loader2 className="w-4 h-4 animate-spin" /> : <RefreshCw className="w-4 h-4" />}
            <span>اختبار الاتصال</span>
          </button>

          <button
            type="button"
            disabled={isSyncing || !gasConfig.webAppUrl}
            onClick={() => void onSyncSummaryToSheet()}
            className="px-3.5 py-2 rounded-lg bg-[#059669] text-white text-xs font-bold hover:bg-[#047857] disabled:opacity-50 flex items-center gap-1.5 cursor-pointer"
          >
            {isSyncing ? <Loader2 className="w-4 h-4 animate-spin" /> : <CloudUpload className="w-4 h-4" />}
            <span>ترحيل ملخص المسارات إلى Google Sheet</span>
          </button>

          {gasConfig.lastSyncedAt && (
            <span className="text-[11px] text-slate-500 mr-auto">
              آخر مزامنة: {gasConfig.lastSyncedAt}
            </span>
          )}
        </div>
      </div>

      <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-6 space-y-4 shadow-sm">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="space-y-1">
            <div className="flex flex-wrap items-center gap-2">
              <h3 className="text-sm font-extrabold text-[#0B1F3A]">
                كود Google Apps Script المحدّث (Code.gs)
              </h3>
              <span className="text-[11px] font-bold text-[#047857]">
                الإصدار v{GOOGLE_APPS_SCRIPT_VERSION}
              </span>
            </div>
            <p className="text-[11px] text-slate-600">
              إذا سبق ولصقت نسخة أقدم في Google Sheet، استبدلها بهذا الكود ثم اضغط Deploy ← Manage deployments ← Edit ← New version لتفعيل مزامنة النماذج المرجعية والبنود الإضافية وجميع المسارات الخمسة.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleDownloadCode}
              className="px-3.5 py-2 rounded-lg border border-slate-200 bg-white text-[#0B1F3A] text-xs font-bold hover:bg-slate-50 flex items-center gap-1.5 cursor-pointer"
            >
              <Download className="w-4 h-4 text-[#0B1F3A]" />
              <span>تنزيل Code.gs</span>
            </button>
            <button
              type="button"
              onClick={() => void handleCopyCode()}
              className="px-3.5 py-2 rounded-lg bg-[#F8F0DC] text-[#0B1F3A] border border-[#C89B3C]/40 text-xs font-bold hover:bg-[#f0e2be] flex items-center gap-1.5 cursor-pointer"
            >
              {copiedCode ? <Check className="w-4 h-4 text-[#059669]" /> : <Copy className="w-4 h-4 text-[#8C6A1D]" />}
              <span>{copiedCode ? 'تم النسخ' : 'نسخ كود Code.gs'}</span>
            </button>
          </div>
        </div>

        <pre
          dir="ltr"
          className="bg-[#0B1F3A] text-slate-100 rounded-lg p-4 text-[11px] leading-relaxed overflow-x-auto max-h-72 font-mono text-left"
        >
          <code>{GOOGLE_APPS_SCRIPT_CODE}</code>
        </pre>
      </div>
    </div>
  );
}

import { useRef, useState } from 'react';
import {
  CheckCircle2,
  Download,
  Eye,
  FileSpreadsheet,
  FolderCog,
  Loader2,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import {
  ALL_SPREADSHEET_ACCEPT,
  TEMPLATE_SLOT_INFO,
  type TemplateMeta,
  type TemplateSlotId,
} from '../types/finance';

interface TemplateLibraryPanelProps {
  templates: TemplateMeta[];
  onUploadTemplate: (slot: TemplateSlotId, file: File) => Promise<void>;
  onDownloadTemplate: (slot: TemplateSlotId) => Promise<void>;
  onDeleteTemplate: (slot: TemplateSlotId) => Promise<void>;
}

const SLOT_ORDER: TemplateSlotId[] = [
  'income_source',
  'balance_source',
  'income_return_template',
  'balance_return_template',
  'payroll_template',
];

const fmtBytes = (bytes: number) => {
  if (!Number.isFinite(bytes) || bytes <= 0) return '—';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
};

export function TemplateLibraryPanel({
  templates,
  onUploadTemplate,
  onDownloadTemplate,
  onDeleteTemplate,
}: TemplateLibraryPanelProps) {
  const [busySlot, setBusySlot] = useState<TemplateSlotId | null>(null);
  const [previewMeta, setPreviewMeta] = useState<TemplateMeta | null>(null);
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const inputRefs = useRef<Partial<Record<TemplateSlotId, HTMLInputElement | null>>>({});

  const bySlot = new Map<TemplateSlotId, TemplateMeta>();
  for (const t of templates) bySlot.set(t.slot, t);

  const handleFileChange = async (
    slot: TemplateSlotId,
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setBusySlot(slot);
    try {
      await onUploadTemplate(slot, file);
    } finally {
      setBusySlot(null);
    }
  };

  return (
    <div className="bg-white border border-slate-200 rounded-xl shadow-sm overflow-hidden">
      <div className="px-4 sm:px-5 py-3.5 border-b border-slate-200 bg-[#0B1F3A] text-white flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2.5">
          <FolderCog className="w-5 h-5 text-[#C89B3C] shrink-0" />
          <div>
            <h3 className="text-sm font-extrabold">
              مركز النماذج والهياكل المرجعية (بنك السودان والمرتبات)
            </h3>
            <p className="text-[11px] text-slate-300 mt-0.5">
              ارفع ملفات Excel بجميع صيغها (.xlsx, .xls, .xlsm, .xlsb, .ods, .csv, .txt, .xml) ليحفظ النظام هيكلها ويُصدّر النتائج بنفس النموذج مع إضافة أي بنود جديدة تلقائياً.
            </p>
          </div>
        </div>
        <span className="text-[11px] font-bold text-[#C89B3C] whitespace-nowrap">
          {templates.length} من 5 نماذج محفوظة
        </span>
      </div>

      <div className="p-4 sm:p-5 grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3.5">
        {SLOT_ORDER.map((slot) => {
          const info = TEMPLATE_SLOT_INFO[slot];
          const meta = bySlot.get(slot);
          const isBusy = busySlot === slot;
          const isOutputModel =
            slot === 'income_return_template' ||
            slot === 'balance_return_template' ||
            slot === 'payroll_template';

          return (
            <div
              key={slot}
              className={`rounded-xl border p-4 flex flex-col justify-between gap-3 transition-colors ${
                meta
                  ? 'border-emerald-300 bg-[#ECFDF5]/35'
                  : 'border-dashed border-slate-300 bg-slate-50/60'
              }`}
            >
              <div className="space-y-2">
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <span
                      className={`inline-block text-[10px] font-bold px-2 py-0.5 rounded mb-1 ${
                        isOutputModel
                          ? 'bg-[#F8F0DC] text-[#8C6A1D]'
                          : 'bg-slate-200/80 text-[#0B1F3A]'
                      }`}
                    >
                      {info.roleLabel}
                    </span>
                    <h4 className="text-xs sm:text-sm font-extrabold text-[#0B1F3A] leading-snug">
                      {info.title}
                    </h4>
                  </div>
                  {meta ? (
                    <CheckCircle2 className="w-4 h-4 text-[#047857] shrink-0 mt-0.5" />
                  ) : null}
                </div>

                <p className="text-[11px] text-slate-600 leading-relaxed">
                  {info.description}
                </p>

                {meta && (
                  <div className="bg-white border border-emerald-200 rounded-lg p-2.5 text-[11px] space-y-1">
                    <div className="flex items-center gap-1.5 font-bold text-[#0B1F3A] truncate">
                      <FileSpreadsheet className="w-3.5 h-3.5 text-[#059669] shrink-0" />
                      <span className="truncate" title={meta.fileName}>
                        {meta.fileName}
                      </span>
                    </div>
                    <div className="flex flex-wrap items-center gap-x-3 gap-y-0.5 text-slate-600">
                      <span>{meta.sheetNames.length} أوراق</span>
                      <span>{meta.rowCount} صف</span>
                      <span>{meta.colCount} عمود</span>
                      <span dir="ltr" className="font-mono">
                        {fmtBytes(meta.fileSize)}
                      </span>
                    </div>
                    {meta.extraItems.length > 0 && (
                      <div className="text-[10.5px] font-bold text-[#8C6A1D] pt-0.5">
                        تم اكتشاف وحفظ {meta.extraItems.length} بند/عمود إضافي سيُدرج تلقائياً
                      </div>
                    )}
                    <div className="text-[10px] text-slate-400">
                      {meta.isNativeXlsx
                        ? 'محفوظ بالتنسيق والألوان والمعادلات الأصلية 100%'
                        : 'تم تحويله وحفظه كنموذج Excel متوافق تلقائياً'}
                    </div>
                  </div>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-1.5 pt-2 border-t border-slate-200/70">
                <input
                  ref={(el) => {
                    inputRefs.current[slot] = el;
                  }}
                  type="file"
                  accept={ALL_SPREADSHEET_ACCEPT}
                  onChange={(e) => void handleFileChange(slot, e)}
                  className="hidden"
                />
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() => inputRefs.current[slot]?.click()}
                  className={`flex-1 min-w-[110px] px-2.5 py-1.5 rounded-lg text-[11px] font-bold inline-flex items-center justify-center gap-1.5 cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed ${
                    meta
                      ? 'bg-[#0B1F3A] text-white hover:bg-[#122E53]'
                      : 'bg-[#059669] text-white hover:bg-[#047857]'
                  }`}
                >
                  {isBusy ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Upload className="w-3.5 h-3.5" />
                  )}
                  {isBusy ? 'جارٍ القراءة...' : meta ? 'تحديث النموذج' : 'رفع النموذج'}
                </button>

                {meta && (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        setPreviewMeta(meta);
                        setActiveSheetIdx(0);
                      }}
                      className="px-2 py-1.5 rounded-lg border border-slate-200 bg-white text-[#0B1F3A] text-[11px] font-bold hover:bg-slate-50 inline-flex items-center gap-1 cursor-pointer"
                      title="معاينة الهيكل والبنود المكتشفة"
                    >
                      <Eye className="w-3 h-3" />
                      معاينة
                    </button>
                    <button
                      type="button"
                      onClick={() => void onDownloadTemplate(slot)}
                      className="px-2 py-1.5 rounded-lg border border-emerald-200 bg-[#ECFDF5] text-[#047857] text-[11px] font-bold hover:bg-[#d1fae5] inline-flex items-center gap-1 cursor-pointer"
                      title="تنزيل ملف النموذج الأصلي"
                    >
                      <Download className="w-3 h-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() => void onDeleteTemplate(slot)}
                      className="px-2 py-1.5 rounded-lg border border-red-200 bg-[#FEF2F2] text-[#DC2626] text-[11px] font-bold hover:bg-red-100 inline-flex items-center gap-1 cursor-pointer"
                      title="حذف النموذج"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </>
                )}
              </div>
            </div>
          );
        })}
      </div>

      {/* Preview Modal */}
      {previewMeta && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-3 sm:p-6"
          onClick={() => setPreviewMeta(null)}
        >
          <div
            className="bg-white rounded-xl border border-slate-200 shadow-2xl w-full max-w-4xl max-h-[85vh] flex flex-col overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-[#0B1F3A] text-white flex items-center justify-between gap-2">
              <div className="min-w-0">
                <h4 className="text-sm font-extrabold truncate">
                  {TEMPLATE_SLOT_INFO[previewMeta.slot].title}
                </h4>
                <div className="text-[11px] text-[#C89B3C] truncate">
                  {previewMeta.fileName} · {previewMeta.sheetNames.length} أوراق · {previewMeta.rowCount} صف
                </div>
              </div>
              <button
                type="button"
                onClick={() => setPreviewMeta(null)}
                className="p-1.5 rounded-lg hover:bg-white/10 text-white cursor-pointer"
                aria-label="إغلاق المعاينة"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 overflow-y-auto space-y-4 text-xs">
              {previewMeta.extraItems.length > 0 && (
                <div className="bg-[#F8F0DC]/60 border border-[#C89B3C]/40 rounded-lg p-3 space-y-1.5">
                  <div className="font-extrabold text-[#0B1F3A]">
                    البنود / الأعمدة الإضافية المكتشفة ({previewMeta.extraItems.length}):
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {previewMeta.extraItems.map((item, i) => (
                      <span
                        key={i}
                        className="px-2 py-0.5 rounded bg-white border border-[#C89B3C]/40 text-[11px] font-semibold text-[#0B1F3A]"
                      >
                        {item}
                      </span>
                    ))}
                  </div>
                </div>
              )}

              {previewMeta.previewSheets.length > 1 && (
                <div className="flex flex-wrap gap-1.5">
                  {previewMeta.previewSheets.map((sh, idx) => (
                    <button
                      key={sh.sheetName}
                      type="button"
                      onClick={() => setActiveSheetIdx(idx)}
                      className={`px-3 py-1 rounded-lg text-[11px] font-bold cursor-pointer ${
                        activeSheetIdx === idx
                          ? 'bg-[#0B1F3A] text-white'
                          : 'bg-slate-100 text-[#0B1F3A] hover:bg-slate-200'
                      }`}
                    >
                      {sh.sheetName}
                    </button>
                  ))}
                </div>
              )}

              {previewMeta.previewSheets[activeSheetIdx] && (
                <div className="table-scroll overflow-x-auto border border-slate-200 rounded-lg">
                  <table className="w-full text-[11px]">
                    <thead className="bg-[#0B1F3A] text-white">
                      <tr>
                        {previewMeta.previewSheets[activeSheetIdx].headers.map((h, i) => (
                          <th key={i} className="px-2.5 py-2 text-right font-bold whitespace-nowrap">
                            {h}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {previewMeta.previewSheets[activeSheetIdx].rows.map((r, rIdx) => (
                        <tr key={rIdx} className={rIdx % 2 === 1 ? 'bg-slate-50' : 'bg-white'}>
                          {r.map((cell, cIdx) => (
                            <td key={cIdx} className="px-2.5 py-1.5 whitespace-nowrap text-slate-700">
                              {typeof cell === 'number'
                                ? cell.toLocaleString('en-US')
                                : String(cell ?? '')}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

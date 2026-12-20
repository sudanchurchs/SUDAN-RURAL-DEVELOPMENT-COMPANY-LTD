import type { ReactNode } from 'react';
import { ArrowLeftRight, Sparkles } from 'lucide-react';
import type { IngestionStats, RawSheetPreview } from '../types/finance';

interface SideBySideComparisonProps {
  originalTitle: string;
  outputTitle: string;
  rawSheets?: RawSheetPreview[];
  stats?: IngestionStats;
  originalFallback?: ReactNode;
  outputContent: ReactNode;
}

export function SideBySideComparison({
  originalTitle,
  outputTitle,
  rawSheets,
  stats,
  originalFallback,
  outputContent,
}: SideBySideComparisonProps) {
  return (
    <div className="space-y-3">
      {stats && (
        <div className="no-print bg-[#ECFDF5] border border-[#059669]/25 rounded-lg px-4 py-2.5 flex flex-wrap items-center gap-x-5 gap-y-1 text-xs text-[#047857]">
          <span className="font-extrabold flex items-center gap-1.5">
            <Sparkles className="w-3.5 h-3.5" />
            تنظيف البيانات الآلي ({stats.fileName}):
          </span>
          <span>الأوراق: <strong className="tabular-nums">{stats.sheetCount}</strong></span>
          <span>الصفوف الخام: <strong className="tabular-nums">{stats.rawRowCount}</strong></span>
          <span>صفوف فارغة متجاهلة: <strong className="tabular-nums">{stats.ignoredBlankRows}</strong></span>
          <span>ترويسات مكررة متجاهلة: <strong className="tabular-nums">{stats.ignoredDuplicateHeaders}</strong></span>
          <span>خلايا رقمية مُنظفة: <strong className="tabular-nums">{stats.cleanedNumericCells}</strong></span>
          <span>فراغات رقمية حُوّلت إلى 0: <strong className="tabular-nums">{stats.zeroedBlankNumerics}</strong></span>
        </div>
      )}

      <div className="grid grid-cols-1 xl:grid-cols-2 gap-4 items-start">
        {/* RIGHT (first in RTL): Original Uploaded / Source Data */}
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm">
          <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
            <h3 className="text-xs sm:text-sm font-extrabold text-[#0B1F3A]">{originalTitle}</h3>
            <span className="text-[11px] font-bold text-slate-500 whitespace-nowrap">الأصل قبل التحويل</span>
          </div>
          <div className="p-3 sm:p-4">
            {rawSheets && rawSheets.length > 0 ? (
              <div className="table-scroll overflow-x-auto border border-slate-200 rounded-lg max-h-[460px]">
                <table className="w-full text-xs">
                  <thead className="bg-slate-700 text-white sticky top-0">
                    <tr>
                      {rawSheets[0].headers.map((h, i) => (
                        <th key={i} className="px-2.5 py-2 text-right font-bold whitespace-nowrap">
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {rawSheets[0].rows.slice(0, 100).map((row, rIdx) => (
                      <tr key={rIdx} className="hover:bg-slate-50">
                        {row.map((cell, cIdx) => (
                          <td key={cIdx} className="px-2.5 py-1.5 whitespace-nowrap text-slate-700">
                            {String(cell ?? '')}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : (
              originalFallback
            )}
          </div>
        </section>

        {/* LEFT (second in RTL): Converted Output */}
        <section className="bg-white border border-[#C89B3C]/50 rounded-xl overflow-hidden shadow-sm">
          <div className="px-4 py-3 bg-[#F8F0DC]/60 border-b border-[#C89B3C]/40 flex items-center justify-between gap-2">
            <h3 className="text-xs sm:text-sm font-extrabold text-[#0B1F3A] flex items-center gap-1.5">
              <ArrowLeftRight className="w-3.5 h-3.5 text-[#8C6A1D]" />
              {outputTitle}
            </h3>
            <span className="text-[11px] font-bold text-[#047857] whitespace-nowrap">الناتج بالمعادلات الحية</span>
          </div>
          <div className="p-3 sm:p-4">{outputContent}</div>
        </section>
      </div>
    </div>
  );
}

import { COMPANY_INFO } from '../types/finance';
import { CompanyLogo } from './CompanyLogo';

interface PrintHeaderProps {
  title: string;
  subtitle?: string;
  periodLabel?: string;
}

export function PrintHeader({ title, subtitle, periodLabel }: PrintHeaderProps) {
  const today = new Date().toLocaleDateString('ar-SD', {
    year: 'numeric',
    month: 'long',
    day: 'numeric',
  });

  return (
    <div className="print-only mb-5 pb-3 border-b-2 border-[#C89B3C]">
      <div className="flex items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <CompanyLogo size={64} className="border-[#0B1F3A]/20" />
          <div>
            <h1 className="text-lg font-extrabold text-[#0B1F3A] leading-tight">
              {COMPANY_INFO.nameAr}
            </h1>
            <p dir="ltr" className="text-xs font-medium text-slate-600 tracking-wide text-right">
              {COMPANY_INFO.nameEn}
            </p>
            <p className="text-sm font-bold text-[#047857] mt-1">{title}</p>
          </div>
        </div>
        <div className="text-left text-xs text-slate-600 space-y-1 shrink-0">
          {subtitle && <div className="font-semibold text-[#0B1F3A]">{subtitle}</div>}
          {periodLabel && (
            <div>
              الفترة: <span className="font-semibold text-[#0B1F3A] tabular-nums">{periodLabel}</span>
            </div>
          )}
          <div>تاريخ الطباعة: {today}</div>
        </div>
      </div>
    </div>
  );
}

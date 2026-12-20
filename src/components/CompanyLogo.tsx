import { useState } from 'react';
import { COMPANY_INFO } from '../types/finance';

interface CompanyLogoProps {
  size?: number;
  className?: string;
}

export function CompanyLogo({ size = 44, className = '' }: CompanyLogoProps) {
  const [failed, setFailed] = useState(false);

  if (failed) {
    return (
      <div
        style={{ width: size, height: size }}
        className={`rounded-full bg-white border-2 border-[#C89B3C] flex items-center justify-center shrink-0 select-none ${className}`}
        aria-label={COMPANY_INFO.nameAr}
      >
        <span className="text-[#0B1F3A] font-extrabold text-xs leading-none">ت.ر</span>
      </div>
    );
  }

  return (
    <div
      style={{ width: size, height: size }}
      className={`rounded-full bg-white p-[2px] border border-[#E2E8F0] flex items-center justify-center overflow-hidden shrink-0 ${className}`}
    >
      <img
        src={COMPANY_INFO.logoPath}
        alt={COMPANY_INFO.nameAr}
        referrerPolicy="no-referrer"
        onError={() => setFailed(true)}
        className="w-full h-full object-contain rounded-full"
      />
    </div>
  );
}

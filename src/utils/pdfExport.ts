import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';
import {
  BALANCE_CATEGORY_LABELS,
  COMPANY_INFO,
  INCOME_CATEGORY_LABELS,
  type AnalyticalTableReport,
  type BudgetGrowthSettings,
  type PayrollSettings,
  type Pipeline1Output,
  type Pipeline2Output,
  type Pipeline3Output,
  type Pipeline4Output,
  type Pipeline5Output,
} from '../types/finance';

const NAVY = '#0B1F3A';
const GOLD = '#C89B3C';
const GOLD_LIGHT = '#F8F0DC';
const EMERALD_BG = '#ECFDF5';
const EMERALD_TXT = '#047857';
const RED_BG = '#FEF2F2';
const RED_TXT = '#DC2626';
const SLATE_BG = '#F1F5F9';
const ZEBRA_BG = '#F8FAFC';
const BORDER = '#CBD5E1';

function escapeHtml(value: unknown): string {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function safeFilePart(raw: string, fallback: string): string {
  const cleaned = String(raw ?? '')
    .replace(/[\\/?*[\]:<>|"'\u0000-\u001f]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_|_$/g, '')
    .slice(0, 60);
  return cleaned || fallback;
}

const fmt2 = (n: number) =>
  (Number.isFinite(n) ? n : 0).toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

const fmt0 = (n: number) =>
  Math.round(Number.isFinite(n) ? n : 0).toLocaleString('en-US');

async function fetchLogoDataUrl(): Promise<string | null> {
  try {
    const res = await fetch(COMPANY_INFO.logoPath);
    if (!res.ok) return null;
    const ct = (res.headers.get('content-type') || '').toLowerCase();
    if (ct && !ct.startsWith('image/')) return null;
    const blob = await res.blob();
    return await new Promise<string | null>((resolve) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(typeof reader.result === 'string' ? reader.result : null);
      reader.onerror = () => resolve(null);
      reader.readAsDataURL(blob);
    });
  } catch {
    return null;
  }
}

function triggerPdfDownload(doc: jsPDF, filename: string) {
  const blob = doc.output('blob');
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.rel = 'noopener';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  // Delay revoke so Android Chrome / iOS Safari finish downloading cleanly
  window.setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function buildHeaderHtml(title: string, subtitle: string, logoDataUrl: string | null): string {
  const today = new Date().toLocaleDateString('ar-SD');
  return `
    <div style="border-bottom: 3px solid ${GOLD}; padding-bottom: 10px; margin-bottom: 14px; display: flex; align-items: center; justify-content: space-between; gap: 14px;">
      <div style="display: flex; align-items: center; gap: 12px;">
        ${
          logoDataUrl
            ? `<img src="${logoDataUrl}" alt="Logo" style="width: 54px; height: 54px; border-radius: 8px; border: 1px solid ${GOLD}; object-fit: cover;" />`
            : `<div style="width: 48px; height: 48px; border-radius: 8px; background: ${NAVY}; color: ${GOLD}; display: flex; align-items: center; justify-content: center; font-weight: 800; font-size: 16px;">SR</div>`
        }
        <div>
          <div style="font-size: 17px; font-weight: 800; color: ${NAVY}; line-height: 1.25;">${escapeHtml(COMPANY_INFO.nameAr)}</div>
          <div dir="ltr" style="font-size: 10px; font-weight: 700; color: #8C6A1D; letter-spacing: 0.4px; margin-top: 2px; text-align: right;">${escapeHtml(COMPANY_INFO.nameEn)}</div>
        </div>
      </div>
      <div style="text-align: left; font-size: 10px; color: #475569; line-height: 1.55;">
        <div style="font-weight: 800; color: ${NAVY};">تاريخ الإصدار: ${escapeHtml(today)}</div>
        <div>العملة: ${escapeHtml(COMPANY_INFO.currency)}</div>
      </div>
    </div>
    <div style="background: ${NAVY}; color: #FFFFFF; padding: 9px 14px; border-radius: 6px; margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center; gap: 12px;">
      <div style="font-size: 13.5px; font-weight: 800;">${escapeHtml(title)}</div>
      <div style="font-size: 10.5px; color: ${GOLD}; font-weight: 700; white-space: nowrap;">${escapeHtml(subtitle)}</div>
    </div>
  `;
}

function buildFooterHtml(pageNum: number, totalPages: number): string {
  return `
    <div style="margin-top: 14px; padding-top: 6px; border-top: 1px solid ${BORDER}; display: flex; justify-content: space-between; font-size: 9.5px; color: #64748B;">
      <span>${escapeHtml(COMPANY_INFO.nameAr)} — مستند مالي صادر آلياً</span>
      <span>صفحة ${pageNum} من ${totalPages}</span>
    </div>
  `;
}

/**
 * Renders one or more discrete HTML page sections inside an isolated off-screen iframe
 * (zero Tailwind v4 oklch CSS!) so html2canvas renders crisp Arabic RTL ligatures reliably
 * across desktop, Android Chrome, iOS Safari, and sandboxed iframes.
 */
async function renderPagesToPdf(
  pageBodies: string[],
  filename: string,
  orientation: 'portrait' | 'landscape',
  pageWidthPx: number
): Promise<void> {
  const iframe = document.createElement('iframe');
  iframe.setAttribute('aria-hidden', 'true');
  iframe.style.position = 'fixed';
  iframe.style.left = '-10000px';
  iframe.style.top = '0';
  iframe.style.width = `${pageWidthPx + 40}px`;
  iframe.style.height = '1200px';
  iframe.style.border = '0';
  iframe.style.pointerEvents = 'none';
  document.body.appendChild(iframe);

  try {
    const doc = iframe.contentDocument ?? iframe.contentWindow?.document;
    if (!doc) throw new Error('تعذر إنشاء سياق تصدير PDF.');

    const fontLinks = Array.from(document.querySelectorAll('link[href*="fonts.googleapis.com"]'))
      .map((l) => `<link rel="stylesheet" href="${escapeHtml((l as HTMLLinkElement).href)}" />`)
      .join('');

    doc.open();
    doc.write(`<!doctype html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8" />
${fontLinks}
<style>
  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    background: #FFFFFF;
    color: ${NAVY};
    font-family: "Cairo", "Segoe UI", Tahoma, Arial, sans-serif;
    direction: rtl;
  }
  table {
    width: 100%;
    border-collapse: collapse;
    font-size: 10.5px;
  }
  th, td {
    border: 1px solid ${BORDER};
    padding: 5px 7px;
    vertical-align: middle;
  }
  .num {
    font-family: "IBM Plex Mono", "Courier New", monospace;
    direction: ltr;
    unicode-bidi: isolate;
    text-align: left;
    white-space: nowrap;
  }
</style>
</head>
<body></body>
</html>`);
    doc.close();

    // Wait briefly for webfonts inside the iframe
    await new Promise<void>((resolve) => {
      const done = () => window.setTimeout(resolve, 180);
      if (doc.fonts && doc.fonts.ready) {
        Promise.race([doc.fonts.ready, new Promise((r) => window.setTimeout(r, 1500))])
          .then(done)
          .catch(done);
      } else {
        done();
      }
    });

    const pdf = new jsPDF({
      orientation,
      unit: 'mm',
      format: 'a4',
      compress: true,
    });
    const pdfW = pdf.internal.pageSize.getWidth();
    const pdfH = pdf.internal.pageSize.getHeight();
    const marginMm = 8;
    const usableW = pdfW - marginMm * 2;
    const usableH = pdfH - marginMm * 2;

    let addedFirstPdfPage = false;

    for (let i = 0; i < pageBodies.length; i++) {
      const wrapper = doc.createElement('div');
      wrapper.style.width = `${pageWidthPx}px`;
      wrapper.style.padding = '22px 24px';
      wrapper.style.background = '#FFFFFF';
      wrapper.innerHTML = `${pageBodies[i]}${buildFooterHtml(i + 1, pageBodies.length)}`;
      doc.body.innerHTML = '';
      doc.body.appendChild(wrapper);

      const estHeight = Math.max(wrapper.scrollHeight, wrapper.offsetHeight, 100);
      const dynamicScale = estHeight > 10000 ? 1 : estHeight > 6000 ? 1.5 : 2;
      const canvas = await html2canvas(wrapper, {
        scale: dynamicScale,
        useCORS: true,
        allowTaint: false,
        backgroundColor: '#FFFFFF',
        logging: false,
        width: pageWidthPx,
        windowWidth: pageWidthPx + 40,
      });

      const imgHInMm = (canvas.height * usableW) / canvas.width;

      if (imgHInMm <= usableH + 1) {
        if (addedFirstPdfPage) pdf.addPage();
        addedFirstPdfPage = true;
        const imgData = canvas.toDataURL('image/jpeg', 0.94);
        pdf.addImage(imgData, 'JPEG', marginMm, marginMm, usableW, imgHInMm, undefined, 'FAST');
      } else {
        // Slice very tall section cleanly across multiple A4 pages without distorting aspect ratio
        const pxPerMm = canvas.width / usableW;
        const sliceHeightPx = Math.floor(usableH * pxPerMm);
        let offsetY = 0;
        while (offsetY < canvas.height) {
          const currentSliceH = Math.min(sliceHeightPx, canvas.height - offsetY);
          const sliceCanvas = doc.createElement('canvas');
          sliceCanvas.width = canvas.width;
          sliceCanvas.height = currentSliceH;
          const ctx = sliceCanvas.getContext('2d');
          if (!ctx) break;
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
          ctx.drawImage(
            canvas,
            0,
            offsetY,
            canvas.width,
            currentSliceH,
            0,
            0,
            canvas.width,
            currentSliceH
          );
          if (addedFirstPdfPage) pdf.addPage();
          addedFirstPdfPage = true;
          const sliceHInMm = currentSliceH / pxPerMm;
          pdf.addImage(
            sliceCanvas.toDataURL('image/jpeg', 0.94),
            'JPEG',
            marginMm,
            marginMm,
            usableW,
            sliceHInMm,
            undefined,
            'FAST'
          );
          offsetY += currentSliceH;
        }
      }
    }

    triggerPdfDownload(pdf, filename);
  } finally {
    if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
  }
}

function buildIncomeReturnSectionHtml(p1: Pipeline1Output): string {
  const rowsHtml = p1.grouped
    .map(
      (g, idx) => `
      <tr style="background: ${idx % 2 === 1 ? ZEBRA_BG : '#FFFFFF'};">
        <td style="font-weight: 700; color: ${NAVY};">${escapeHtml(g.labelAr)} <span style="color:#64748B; font-size:9.5px;">(${g.items.length})</span></td>
        <td class="num">${fmt2(g.currentAmount)}</td>
        <td class="num">${fmt2(g.previousAmount)}</td>
        <td class="num">${g.verticalPercent.toFixed(2)}%</td>
        <td class="num" style="color: ${g.momChangePercent === null ? '#64748B' : g.momChangePercent >= 0 ? EMERALD_TXT : RED_TXT}; font-weight:700;">
          ${g.momChangePercent === null ? '—' : `${g.momChangePercent > 0 ? '+' : ''}${g.momChangePercent.toFixed(2)}%`}
        </td>
      </tr>`
    )
    .join('');

  return `
    <table>
      <thead>
        <tr style="background: ${NAVY}; color: #FFFFFF;">
          <th style="text-align: right; width: 38%;">بند الراجعة الشهرية</th>
          <th style="text-align: left; width: 17%;">الشهر الحالي</th>
          <th style="text-align: left; width: 17%;">الشهر السابق</th>
          <th style="text-align: left; width: 14%;">التحليل الرأسي %</th>
          <th style="text-align: left; width: 14%;">التغير الشهري %</th>
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
        <tr style="background: ${GOLD_LIGHT}; font-weight: 800; color: ${NAVY};">
          <td>إجمالي الإيرادات</td>
          <td class="num">${fmt2(p1.totalRevenues)}</td>
          <td class="num">${fmt2(p1.previousTotalRevenues)}</td>
          <td class="num">100.00%</td>
          <td class="num">${p1.revenueMomPercent !== null ? `${p1.revenueMomPercent.toFixed(2)}%` : '—'}</td>
        </tr>
        <tr style="background: ${SLATE_BG}; font-weight: 700; color: ${NAVY};">
          <td>مجمل الربح / الدخل التشغيلي</td>
          <td class="num">${fmt2(p1.grossProfit)}</td>
          <td class="num">—</td>
          <td class="num">—</td>
          <td class="num">—</td>
        </tr>
        <tr style="background: ${SLATE_BG}; font-weight: 700; color: ${NAVY};">
          <td>إجمالي المصروفات التشغيلية والإدارية</td>
          <td class="num">${fmt2(p1.totalOpexAndAdmin)}</td>
          <td class="num">—</td>
          <td class="num">—</td>
          <td class="num">—</td>
        </tr>
        <tr style="background: ${SLATE_BG}; font-weight: 700; color: ${NAVY};">
          <td>صافي الربح قبل الضرائب والزكاة</td>
          <td class="num">${fmt2(p1.profitBeforeTax)}</td>
          <td class="num">—</td>
          <td class="num">—</td>
          <td class="num">—</td>
        </tr>
        <tr style="background: ${EMERALD_BG}; font-weight: 800; color: ${EMERALD_TXT}; border-top: 2px solid ${NAVY};">
          <td>صافي الربح النهائي</td>
          <td class="num">${fmt2(p1.netProfit)}</td>
          <td class="num">${fmt2(p1.previousNetProfit)}</td>
          <td class="num">${p1.totalRevenues > 0 ? `${((p1.netProfit / p1.totalRevenues) * 100).toFixed(2)}%` : '—'}</td>
          <td class="num">${p1.netProfitMomPercent !== null ? `${p1.netProfitMomPercent.toFixed(2)}%` : '—'}</td>
        </tr>
      </tbody>
    </table>
    <div style="margin-top: 10px; padding: 8px 12px; border-radius: 6px; border: 1px solid ${p1.isReconciled ? '#A7F3D0' : '#FECACA'}; background: ${p1.isReconciled ? EMERALD_BG : RED_BG}; color: ${p1.isReconciled ? EMERALD_TXT : RED_TXT}; font-size: 11px; font-weight: 800; display: flex; justify-content: space-between;">
      <span>فحص مطابقة التحويل (الناتج - قائمة الدخل الأصلية)</span>
      <span class="num">${fmt2(p1.reconciliationDiff)} ${escapeHtml(COMPANY_INFO.currency)}</span>
    </div>
  `;
}

function buildBalanceReturnSectionHtml(p2: Pipeline2Output): string {
  const pct = (v: number) => (p2.totalAssets > 0 ? `${((v / p2.totalAssets) * 100).toFixed(2)}%` : '—');
  const row = (label: string, val: number, isContra = false, bg = '#FFFFFF', bold = false) => `
    <tr style="background: ${bg}; font-weight: ${bold ? 800 : 600}; color: ${isContra ? RED_TXT : NAVY};">
      <td>${escapeHtml(label)}</td>
      <td class="num">${isContra ? `(${fmt2(Math.abs(val))})` : fmt2(val)}</td>
      <td class="num">${pct(isContra ? -Math.abs(val) : val)}</td>
    </tr>`;

  return `
    <div style="display: flex; gap: 10px; margin-bottom: 10px;">
      <div style="flex: 1; background: ${ZEBRA_BG}; border: 1px solid ${BORDER}; border-radius: 6px; padding: 7px 10px; text-align: center;">
        <div style="font-size: 9.5px; color: #64748B; font-weight: 700;">نسبة التداول</div>
        <div class="num" style="text-align:center; font-size: 13px; font-weight: 800; color: ${NAVY}; margin-top: 2px;">${p2.currentRatio !== null ? `${p2.currentRatio.toFixed(2)}x` : '—'}</div>
      </div>
      <div style="flex: 1; background: ${ZEBRA_BG}; border: 1px solid ${BORDER}; border-radius: 6px; padding: 7px 10px; text-align: center;">
        <div style="font-size: 9.5px; color: #64748B; font-weight: 700;">نسبة المديونية</div>
        <div class="num" style="text-align:center; font-size: 13px; font-weight: 800; color: ${NAVY}; margin-top: 2px;">${p2.debtRatioPercent.toFixed(2)}%</div>
      </div>
      <div style="flex: 1; background: ${EMERALD_BG}; border: 1px solid #A7F3D0; border-radius: 6px; padding: 7px 10px; text-align: center;">
        <div style="font-size: 9.5px; color: #64748B; font-weight: 700;">حقوق الملكية للأصول</div>
        <div class="num" style="text-align:center; font-size: 13px; font-weight: 800; color: ${EMERALD_TXT}; margin-top: 2px;">${p2.equityToAssetsPercent.toFixed(2)}%</div>
      </div>
    </div>
    <table>
      <thead>
        <tr style="background: ${NAVY}; color: #FFFFFF;">
          <th style="text-align: right; width: 58%;">بند الراجعة الشهرية — المركز المالي</th>
          <th style="text-align: left; width: 24%;">القيمة</th>
          <th style="text-align: left; width: 18%;">رأسي %</th>
        </tr>
      </thead>
      <tbody>
        <tr style="background: ${GOLD_LIGHT}; font-weight: 800; color: ${NAVY};"><td colspan="3">أولاً: الأصول</td></tr>
        ${row('النقدية بالخزينة والبنوك', p2.cashAndBanks)}
        ${row('الأرصدة لدى البنك المركزي', p2.centralBankBalances, false, ZEBRA_BG)}
        ${row('المدينون والذمم', p2.receivables)}
        ${row('الاستثمارات والتمويل', p2.investments, false, ZEBRA_BG)}
        ${row('إجمالي الأصول المتداولة', p2.totalCurrentAssets, false, SLATE_BG, true)}
        ${row('الأصول الثابتة بالتكلفة', p2.grossFixedAssets)}
        ${row('يُطرح: مجمع الإهلاك', p2.accumulatedDepreciation, true, ZEBRA_BG)}
        ${row('صافي الأصول الثابتة', p2.netFixedAssets, false, SLATE_BG, true)}
        ${row('أصول أخرى', p2.otherAssets)}
        ${row('إجمالي الأصول', p2.totalAssets, false, EMERALD_BG, true)}
        <tr style="background: ${GOLD_LIGHT}; font-weight: 800; color: ${NAVY};"><td colspan="3">ثانياً: الخصوم / الالتزامات</td></tr>
        ${row('الدائنون والالتزامات قصيرة الأجل', p2.currentLiabilities)}
        ${row('المخصصات', p2.provisionsLiabilities, false, ZEBRA_BG)}
        ${row('التزامات طويلة الأجل', p2.longTermLiabilities)}
        ${row('خصوم أخرى', p2.otherLiabilities, false, ZEBRA_BG)}
        ${row('إجمالي الخصوم', p2.totalLiabilities, false, SLATE_BG, true)}
        <tr style="background: ${GOLD_LIGHT}; font-weight: 800; color: ${NAVY};"><td colspan="3">ثالثاً: حقوق الملكية</td></tr>
        ${row('رأس المال المدفوع', p2.paidUpCapital)}
        ${row('الاحتياطيات القانونية والعامة', p2.reserves, false, ZEBRA_BG)}
        ${row('الأرباح المرحلة', p2.retainedEarnings)}
        ${row('أرباح / خسائر الفترة الحالية', p2.periodProfit, false, ZEBRA_BG)}
        ${row('إجمالي حقوق الملكية', p2.totalEquity, false, SLATE_BG, true)}
        ${row('إجمالي الخصوم وحقوق الملكية', p2.totalLiabilitiesAndEquity, false, GOLD_LIGHT, true)}
      </tbody>
    </table>
    <div style="margin-top: 10px; padding: 8px 12px; border-radius: 6px; border: 1px solid ${p2.isBalanced ? '#A7F3D0' : '#FECACA'}; background: ${p2.isBalanced ? EMERALD_BG : RED_BG}; color: ${p2.isBalanced ? EMERALD_TXT : RED_TXT}; font-size: 11px; font-weight: 800; display: flex; justify-content: space-between;">
      <span>${p2.isBalanced ? 'فحص مطابقة التوازن المحاسبي (متوازن)' : 'تنبيه حرج: الميزانية غير متوازنة!'}</span>
      <span class="num">${fmt2(p2.balanceDiff)} ${escapeHtml(COMPANY_INFO.currency)}</span>
    </div>
  `;
}

// =====================================================================
// Public PDF Exporters for All 5 Pipelines + Single Analytical Report
// =====================================================================
export async function exportPipeline1Pdf(p1: Pipeline1Output, periodLabel: string): Promise<void> {
  const period = periodLabel.trim() || 'الفترة الحالية';
  const logo = await fetchLogoDataUrl();
  const pages: string[] = [
    `${buildHeaderHtml('المسار (1): الرواجع الشهرية للبنك المركزي — قائمة الدخل', `الفترة: ${period}`, logo)}${buildIncomeReturnSectionHtml(p1)}`,
  ];

  if (p1.lines.length > 0) {
    const detailRows = p1.lines
      .map(
        (l, idx) => `
        <tr style="background: ${idx % 2 === 1 ? ZEBRA_BG : '#FFFFFF'};">
          <td>${idx + 1}</td>
          <td style="font-weight: 600;">${escapeHtml(l.label)}</td>
          <td>${escapeHtml(INCOME_CATEGORY_LABELS[l.category])}</td>
          <td class="num">${fmt2(l.currentAmount)}</td>
          <td class="num">${fmt2(l.previousAmount)}</td>
        </tr>`
      )
      .join('');
    pages.push(
      `${buildHeaderHtml('تفاصيل بنود قائمة الدخل المستوردة', `الفترة: ${period}`, logo)}
      <table>
        <thead>
          <tr style="background: ${NAVY}; color: #FFFFFF;">
            <th style="width: 6%;">م</th>
            <th style="text-align: right; width: 34%;">البند الأصلي</th>
            <th style="text-align: right; width: 28%;">التصنيف</th>
            <th style="text-align: left; width: 16%;">الحالي</th>
            <th style="text-align: left; width: 16%;">السابق</th>
          </tr>
        </thead>
        <tbody>${detailRows}</tbody>
      </table>`
    );
  }

  await renderPagesToPdf(pages, `الرواجع_الشهرية_قائمة_الدخل_${safeFilePart(period, 'الحالية')}.pdf`, 'portrait', 780);
}

export async function exportPipeline2Pdf(p2: Pipeline2Output, periodLabel: string): Promise<void> {
  const period = periodLabel.trim() || 'الفترة الحالية';
  const logo = await fetchLogoDataUrl();
  const pages: string[] = [
    `${buildHeaderHtml('المسار (2): الرواجع الشهرية للبنك المركزي — المركز المالي', `الفترة: ${period}`, logo)}${buildBalanceReturnSectionHtml(p2)}`,
  ];

  if (p2.lines.length > 0) {
    const detailRows = p2.lines
      .map(
        (l, idx) => `
        <tr style="background: ${idx % 2 === 1 ? ZEBRA_BG : '#FFFFFF'};">
          <td>${idx + 1}</td>
          <td style="font-weight: 600;">${escapeHtml(l.label)}</td>
          <td>${escapeHtml(BALANCE_CATEGORY_LABELS[l.category])}</td>
          <td class="num">${fmt2(l.amount)}</td>
        </tr>`
      )
      .join('');
    pages.push(
      `${buildHeaderHtml('تفاصيل بنود الميزانية / المركز المالي المستوردة', `الفترة: ${period}`, logo)}
      <table>
        <thead>
          <tr style="background: ${NAVY}; color: #FFFFFF;">
            <th style="width: 7%;">م</th>
            <th style="text-align: right; width: 41%;">البند الأصلي</th>
            <th style="text-align: right; width: 30%;">الكتلة</th>
            <th style="text-align: left; width: 22%;">الرصيد</th>
          </tr>
        </thead>
        <tbody>${detailRows}</tbody>
      </table>`
    );
  }

  await renderPagesToPdf(pages, `الرواجع_الشهرية_الميزانية_${safeFilePart(period, 'الحالية')}.pdf`, 'portrait', 780);
}

export async function exportPipeline3Pdf(
  p1: Pipeline1Output,
  p2: Pipeline2Output,
  p3: Pipeline3Output,
  periodLabel: string
): Promise<void> {
  const period = periodLabel.trim() || 'الفترة الحالية';
  const logo = await fetchLogoDataUrl();
  const checkRows = p3.checks
    .map(
      (chk, idx) => `
      <tr style="background: ${idx % 2 === 1 ? ZEBRA_BG : '#FFFFFF'};">
        <td>
          <div style="font-weight: 700; color: ${NAVY};">${escapeHtml(chk.name)}</div>
          <div style="font-size: 9px; color: #64748B;">${escapeHtml(chk.note)}</div>
        </td>
        <td class="num">${fmt2(chk.sourceValue)}</td>
        <td class="num">${fmt2(chk.targetValue)}</td>
        <td class="num" style="font-weight: 800; color: ${chk.isMatched ? EMERALD_TXT : RED_TXT};">${fmt2(chk.diff)}</td>
        <td style="text-align: center; font-weight: 800; background: ${chk.isMatched ? EMERALD_BG : RED_BG}; color: ${chk.isMatched ? EMERALD_TXT : RED_TXT};">${chk.isMatched ? 'مطابق' : 'غير مطابق'}</td>
      </tr>`
    )
    .join('');

  const pages: string[] = [
    `${buildHeaderHtml('المسار (3): ملف الرواجع الشامل وتقرير المطابقة الإلزامي', `الفترة: ${period}`, logo)}
    <table>
      <thead>
        <tr style="background: ${NAVY}; color: #FFFFFF;">
          <th style="text-align: right; width: 38%;">اسم الفحص</th>
          <th style="text-align: left; width: 17%;">القيمة الأولى</th>
          <th style="text-align: left; width: 17%;">القيمة المقابلة</th>
          <th style="text-align: left; width: 14%;">الفرق</th>
          <th style="text-align: center; width: 14%;">الحالة</th>
        </tr>
      </thead>
      <tbody>${checkRows}</tbody>
    </table>
    <div style="display: flex; gap: 12px; margin-top: 12px;">
      <div style="flex:1; border:1px solid ${BORDER}; border-radius:6px; padding:10px; font-size:10.5px;">
        <div style="font-weight:800; color:${NAVY}; border-bottom:1px solid ${BORDER}; padding-bottom:4px; margin-bottom:6px;">ملخص قائمة الدخل</div>
        <div style="display:flex; justify-content:space-between; margin-bottom:3px;"><span>إجمالي الإيرادات</span><span class="num">${fmt2(p1.totalRevenues)}</span></div>
        <div style="display:flex; justify-content:space-between; margin-bottom:3px;"><span>مجمل الربح</span><span class="num">${fmt2(p1.grossProfit)}</span></div>
        <div style="display:flex; justify-content:space-between; font-weight:800; color:${EMERALD_TXT};"><span>صافي الربح</span><span class="num">${fmt2(p1.netProfit)}</span></div>
      </div>
      <div style="flex:1; border:1px solid ${BORDER}; border-radius:6px; padding:10px; font-size:10.5px;">
        <div style="font-weight:800; color:${NAVY}; border-bottom:1px solid ${BORDER}; padding-bottom:4px; margin-bottom:6px;">ملخص المركز المالي</div>
        <div style="display:flex; justify-content:space-between; margin-bottom:3px;"><span>الأصول المتداولة</span><span class="num">${fmt2(p2.totalCurrentAssets)}</span></div>
        <div style="display:flex; justify-content:space-between; margin-bottom:3px;"><span>إجمالي الخصوم</span><span class="num">${fmt2(p2.totalLiabilities)}</span></div>
        <div style="display:flex; justify-content:space-between; font-weight:800; color:${NAVY};"><span>إجمالي الأصول</span><span class="num">${fmt2(p2.totalAssets)}</span></div>
      </div>
    </div>`,
    `${buildHeaderHtml('ملحق (1): راجعة قائمة الدخل الشهرية', `الفترة: ${period}`, logo)}${buildIncomeReturnSectionHtml(p1)}`,
    `${buildHeaderHtml('ملحق (2): راجعة المركز المالي', `الفترة: ${period}`, logo)}${buildBalanceReturnSectionHtml(p2)}`,
  ];

  await renderPagesToPdf(pages, `ملف_الرواجع_الشامل_للبنك_المركزي_${safeFilePart(period, 'الحالية')}.pdf`, 'portrait', 780);
}

export async function exportPipeline4Pdf(
  p4: Pipeline4Output,
  settings: PayrollSettings,
  yearLabel = ''
): Promise<void> {
  const yr = yearLabel.trim() || 'المعدلة';
  const logo = await fetchLogoDataUrl();
  const customCols = settings.customColumns;
  const scopeText =
    settings.applyScope === 'basic_and_linked'
      ? 'الأساسي والبدلات النسبية'
      : 'إجمالي المرتب بالكامل';
  const subtitle = `نسبة الزيادة: ${settings.ratePercent}% · النطاق: ${scopeText} · بدل اللبس: ${settings.clothingMonths} شهور`;

  const thead = `
    <tr style="background: ${NAVY}; color: #FFFFFF; font-size: 8.8px;">
      <th>م</th>
      <th style="text-align: right; min-width: 115px;">الاسم</th>
      <th style="text-align: right;">الدرجة</th>
      <th>الأساسي</th>
      <th>العلاوة</th>
      <th>الأساسي بعد العلاوة</th>
      <th>الضيافة</th>
      <th>السكن</th>
      <th>المهنية</th>
      <th>الميل</th>
      <th>غلاء المعيشة</th>
      <th>المصاريف</th>
      <th>الأطفال</th>
      <th>العائلية</th>
      <th>إضافية</th>
      ${customCols.map((c) => `<th style="background:#16345C;">${escapeHtml(c.label)}</th>`).join('')}
      <th style="background:${EMERALD_TXT};">جملة الشهري</th>
      <th>الإجمالي السنوي</th>
      <th>بدل اللبس</th>
      <th>مكافأة سنوية</th>
      <th style="background:#8C6A1D;">التكلفة الشاملة</th>
    </tr>`;

  const colSpan = 20 + customCols.length;
  const branchTablesHtml = p4.branchGroups
    .map(
      (bg) => `
      <tr style="background: ${GOLD}; color: ${NAVY}; font-weight: 800; font-size: 9.5px;">
        <td colspan="${colSpan}" style="text-align: right;">الفرع / الولاية: ${escapeHtml(bg.branch)} (${bg.rows.length} موظف)</td>
      </tr>
      ${bg.rows
        .map(
          (r, i) => `
        <tr style="background: ${i % 2 === 1 ? ZEBRA_BG : '#FFFFFF'}; font-size: 8.6px;">
          <td style="text-align:center;">${i + 1}</td>
          <td style="font-weight:700; text-align:right;">${escapeHtml(r.raw.name)}</td>
          <td style="text-align:right;">${escapeHtml(r.raw.grade)}</td>
          <td class="num">${fmt0(r.raw.basic)}</td>
          <td class="num" style="color:${EMERALD_TXT}; font-weight:700;">${fmt0(r.increment)}</td>
          <td class="num" style="font-weight:700;">${fmt0(r.basicAfterIncrement)}</td>
          <td class="num">${fmt0(r.hospitality)}</td>
          <td class="num">${fmt0(r.housing)}</td>
          <td class="num">${fmt0(r.professional)}</td>
          <td class="num">${fmt0(r.mileage)}</td>
          <td class="num">${fmt0(r.costOfLiving)}</td>
          <td class="num">${fmt0(r.expenses)}</td>
          <td class="num">${fmt0(r.childrenAllowance)}</td>
          <td class="num">${fmt0(r.familyAllowance)}</td>
          <td class="num">${fmt0(r.extraAllowances)}</td>
          ${customCols.map((cc) => `<td class="num">${fmt0(r.customValues[cc.id] ?? 0)}</td>`).join('')}
          <td class="num" style="background:${EMERALD_BG}; color:${EMERALD_TXT}; font-weight:800;">${fmt0(r.monthlyTotal)}</td>
          <td class="num">${fmt0(r.annualTotal)}</td>
          <td class="num">${fmt0(r.clothingAllowance)}</td>
          <td class="num">${fmt0(r.annualBonus)}</td>
          <td class="num" style="background:${GOLD_LIGHT}; color:${NAVY}; font-weight:800;">${fmt0(r.comprehensiveAnnualCost)}</td>
        </tr>`
        )
        .join('')}
      <tr style="background: ${GOLD_LIGHT}; font-weight: 800; color: ${NAVY}; font-size: 8.8px;">
        <td>—</td>
        <td style="text-align:right;">إجمالي ${escapeHtml(bg.branch)}</td>
        <td>—</td>
        <td class="num">${fmt0(bg.totals.basic)}</td>
        <td class="num">${fmt0(bg.totals.increment)}</td>
        <td class="num">${fmt0(bg.totals.basicAfterIncrement)}</td>
        <td class="num">${fmt0(bg.totals.hospitality)}</td>
        <td class="num">${fmt0(bg.totals.housing)}</td>
        <td class="num">${fmt0(bg.totals.professional)}</td>
        <td class="num">${fmt0(bg.totals.mileage)}</td>
        <td class="num">${fmt0(bg.totals.costOfLiving)}</td>
        <td class="num">${fmt0(bg.totals.expenses)}</td>
        <td class="num">${fmt0(bg.totals.childrenAllowance)}</td>
        <td class="num">${fmt0(bg.totals.familyAllowance)}</td>
        <td class="num">${fmt0(bg.totals.extraAllowances)}</td>
        ${customCols.map((cc) => `<td class="num">${fmt0(bg.totals.customTotals[cc.id] ?? 0)}</td>`).join('')}
        <td class="num" style="color:${EMERALD_TXT};">${fmt0(bg.totals.monthlyTotal)}</td>
        <td class="num">${fmt0(bg.totals.annualTotal)}</td>
        <td class="num">${fmt0(bg.totals.clothingAllowance)}</td>
        <td class="num">${fmt0(bg.totals.annualBonus)}</td>
        <td class="num">${fmt0(bg.totals.comprehensiveAnnualCost)}</td>
      </tr>`
    )
    .join('');

  const grandRow = `
    <tr style="background: ${NAVY}; color: #FFFFFF; font-weight: 800; font-size: 9px;">
      <td>—</td>
      <td style="text-align:right;">الإجمالي العام (${p4.grandTotals.employeeCount} موظف)</td>
      <td>—</td>
      <td class="num">${fmt0(p4.grandTotals.basic)}</td>
      <td class="num">${fmt0(p4.grandTotals.increment)}</td>
      <td class="num">${fmt0(p4.grandTotals.basicAfterIncrement)}</td>
      <td class="num">${fmt0(p4.grandTotals.hospitality)}</td>
      <td class="num">${fmt0(p4.grandTotals.housing)}</td>
      <td class="num">${fmt0(p4.grandTotals.professional)}</td>
      <td class="num">${fmt0(p4.grandTotals.mileage)}</td>
      <td class="num">${fmt0(p4.grandTotals.costOfLiving)}</td>
      <td class="num">${fmt0(p4.grandTotals.expenses)}</td>
      <td class="num">${fmt0(p4.grandTotals.childrenAllowance)}</td>
      <td class="num">${fmt0(p4.grandTotals.familyAllowance)}</td>
      <td class="num">${fmt0(p4.grandTotals.extraAllowances)}</td>
      ${customCols.map((cc) => `<td class="num">${fmt0(p4.grandTotals.customTotals[cc.id] ?? 0)}</td>`).join('')}
      <td class="num" style="background:${EMERALD_TXT};">${fmt0(p4.grandTotals.monthlyTotal)}</td>
      <td class="num">${fmt0(p4.grandTotals.annualTotal)}</td>
      <td class="num">${fmt0(p4.grandTotals.clothingAllowance)}</td>
      <td class="num">${fmt0(p4.grandTotals.annualBonus)}</td>
      <td class="num" style="background:#8C6A1D;">${fmt0(p4.grandTotals.comprehensiveAnnualCost)}</td>
    </tr>`;

  const hcRows = p4.humanCapitalTable
    .map(
      (hc, idx) => `
      <tr style="background: ${idx % 2 === 1 ? ZEBRA_BG : '#FFFFFF'};">
        <td style="font-weight:700;">${escapeHtml(hc.branch)}</td>
        <td style="text-align:center;">${hc.employeeCount}</td>
        <td class="num">${fmt0(hc.monthlyPayroll)}</td>
        <td class="num">${fmt0(hc.annualPayroll)}</td>
        <td class="num">${fmt0(hc.clothingAllowance)}</td>
        <td class="num">${fmt0(hc.annualBonus)}</td>
        <td class="num" style="font-weight:800; color:${EMERALD_TXT};">${fmt0(hc.comprehensiveAnnualCost)}</td>
        <td class="num">${hc.sharePercent.toFixed(1)}%</td>
      </tr>`
    )
    .join('');

  const pages: string[] = [
    `${buildHeaderHtml(`المسار (4): جدول المرتبات والمزايا المعدل — ${yr}`, subtitle, logo)}
    <div style="display:flex; gap:10px; margin-bottom:10px;">
      <div style="flex:1; background:${EMERALD_BG}; border:1px solid #A7F3D0; border-radius:6px; padding:6px 10px;">
        <div style="font-size:9px; color:#64748B;">نسبة الزيادة المطبقة</div>
        <div class="num" style="font-size:13px; font-weight:800; color:${EMERALD_TXT};">${settings.ratePercent}%</div>
      </div>
      <div style="flex:1; background:${ZEBRA_BG}; border:1px solid ${BORDER}; border-radius:6px; padding:6px 10px;">
        <div style="font-size:9px; color:#64748B;">عدد الموظفين</div>
        <div style="font-size:13px; font-weight:800; color:${NAVY};">${p4.grandTotals.employeeCount} موظف</div>
      </div>
      <div style="flex:1; background:${ZEBRA_BG}; border:1px solid ${BORDER}; border-radius:6px; padding:6px 10px;">
        <div style="font-size:9px; color:#64748B;">جملة المرتب الشهري</div>
        <div class="num" style="font-size:13px; font-weight:800; color:${NAVY};">${fmt0(p4.grandTotals.monthlyTotal)}</div>
      </div>
      <div style="flex:1; background:${GOLD_LIGHT}; border:1px solid ${GOLD}; border-radius:6px; padding:6px 10px;">
        <div style="font-size:9px; color:#64748B;">التكلفة السنوية الشاملة</div>
        <div class="num" style="font-size:13px; font-weight:800; color:${NAVY};">${fmt0(p4.grandTotals.comprehensiveAnnualCost)}</div>
      </div>
    </div>
    <table>
      <thead>${thead}</thead>
      <tbody>${branchTablesHtml}${grandRow}</tbody>
    </table>`,
    `${buildHeaderHtml(`ملخص العنصر البشري — ${yr}`, subtitle, logo)}
    <table>
      <thead>
        <tr style="background:${NAVY}; color:#FFFFFF;">
          <th style="text-align:right;">الولاية / الفرع</th>
          <th>العدد</th>
          <th style="text-align:left;">المرتب الشهري</th>
          <th style="text-align:left;">الإجمالي السنوي</th>
          <th style="text-align:left;">بدل اللبس</th>
          <th style="text-align:left;">المكافآت السنوية</th>
          <th style="text-align:left;">التكلفة السنوية الشاملة</th>
          <th style="text-align:left;">النسبة %</th>
        </tr>
      </thead>
      <tbody>${hcRows}</tbody>
    </table>`,
  ];

  await renderPagesToPdf(pages, `ملف_جدول_المرتبات_والمزايا_المحدث_${safeFilePart(yr, 'المعدلة')}.pdf`, 'landscape', 1320);
}

function buildReportCardHtml(rep: AnalyticalTableReport): string {
  const kpisHtml = rep.kpis
    .map(
      (k) => `
      <div style="flex:1; min-width:120px; background:${ZEBRA_BG}; border:1px solid ${BORDER}; border-radius:6px; padding:6px 8px;">
        <div style="font-size:9px; color:#64748B; font-weight:700;">${escapeHtml(k.label)}</div>
        <div style="font-size:11px; color:${NAVY}; font-weight:800; margin-top:2px;">${escapeHtml(k.value)}</div>
      </div>`
    )
    .join('');

  const driversHtml =
    rep.topDrivers.length > 0
      ? `<div style="margin-top:8px; font-size:10px;"><div style="font-weight:800; color:${NAVY}; margin-bottom:3px;">أبرز المحركات والمؤشرات:</div><ul style="margin:0; padding-right:16px; color:#334155;">${rep.topDrivers.map((d) => `<li>${escapeHtml(d)}</li>`).join('')}</ul></div>`
      : '';

  const notesHtml =
    rep.auditNotesAndRecommendations.length > 0
      ? `<div style="margin-top:8px; background:${GOLD_LIGHT}; border-radius:6px; padding:7px 10px; font-size:10px;"><div style="font-weight:800; color:#8C6A1D; margin-bottom:3px;">ملاحظات التدقيق والتوصيات:</div><ul style="margin:0; padding-right:16px; color:${NAVY};">${rep.auditNotesAndRecommendations.map((n) => `<li>${escapeHtml(n)}</li>`).join('')}</ul></div>`
      : '';

  const tableHtml =
    rep.tableData && rep.tableData.rows.length > 0
      ? `<div style="margin-top:10px;">
          <table>
            <thead>
              <tr style="background:${NAVY}; color:#FFFFFF; font-size:9px;">
                ${rep.tableData.headers.map((h) => `<th style="text-align:right;">${escapeHtml(h)}</th>`).join('')}
              </tr>
            </thead>
            <tbody>
              ${rep.tableData.rows
                .slice(0, 80)
                .map(
                  (row, rIdx) => `
                <tr style="background:${rIdx % 2 === 1 ? ZEBRA_BG : '#FFFFFF'}; font-size:8.8px;">
                  ${row.map((cell) => `<td>${escapeHtml(typeof cell === 'number' ? cell.toLocaleString('en-US') : cell)}</td>`).join('')}
                </tr>`
                )
                .join('')}
            </tbody>
          </table>
          ${
            rep.tableData.rows.length > 80
              ? `<div style="font-size:8.8px; color:#64748B; margin-top:4px; text-align:left;">يُعرض أول 80 صفاً من أصل ${rep.tableData.rows.length} صفاً — لتصدير الجدول الكامل استخدم زر Excel.</div>`
              : ''
          }
        </div>`
      : '';

  return `
    <div style="border:1px solid ${GOLD}; border-radius:8px; padding:12px 14px; background:#FFFFFF;">
      <div style="border-bottom:1.5px solid ${GOLD}; padding-bottom:6px; margin-bottom:8px;">
        <div style="font-size:13px; font-weight:800; color:${NAVY};">${escapeHtml(rep.tableTitle)}</div>
        ${rep.sourceFileName ? `<div style="font-size:9.5px; color:${EMERALD_TXT}; font-weight:700; margin-top:2px;">المصدر: ${escapeHtml(rep.sourceFileName)}</div>` : ''}
      </div>
      <div style="display:flex; flex-wrap:wrap; gap:8px; margin-bottom:8px;">${kpisHtml}</div>
      <div style="font-size:10.5px; line-height:1.6; color:#1E293B;">${escapeHtml(rep.narrative)}</div>
      ${driversHtml}
      ${notesHtml}
      ${tableHtml}
    </div>
  `;
}

export async function exportSingleAnalyticalReportPdf(
  report: AnalyticalTableReport,
  yearLabel = ''
): Promise<void> {
  const yr = yearLabel.trim() || 'الحالية';
  const logo = await fetchLogoDataUrl();
  const isWide = (report.tableData?.headers.length ?? 0) > 6;
  const body = `${buildHeaderHtml(`تقرير تحليلي: ${report.tableTitle}`, `الفترة: ${yr}`, logo)}${buildReportCardHtml(report)}`;
  await renderPagesToPdf(
    [body],
    `تقرير_تحليلي_${safeFilePart(report.tableTitle, 'تقرير')}_${safeFilePart(yr, 'الحالية')}.pdf`,
    isWide ? 'landscape' : 'portrait',
    isWide ? 1120 : 780
  );
}

export async function exportAllAnalyticalReportsPdf(
  reports: AnalyticalTableReport[],
  p5: Pipeline5Output,
  budgetSettings: BudgetGrowthSettings,
  yearLabel = '',
  hasBudgetData = false
): Promise<void> {
  const yr = yearLabel.trim() || 'المستهدفة';
  const logo = await fetchLogoDataUrl();
  const pages: string[] = [];

  if (hasBudgetData) {
    const revRows = p5.revenueLines
      .map(
        (l) => `<tr><td>${escapeHtml(l.label)}</td><td class="num">${fmt0(l.actual2026)}</td><td class="num" style="font-weight:700;">${fmt0(l.budget2027)}</td><td class="num" style="color:${EMERALD_TXT};">${fmt0(l.variance)}</td><td class="num">${l.changePercent !== null ? `${l.changePercent}%` : '—'}</td></tr>`
      )
      .join('');
    const expRows = p5.expenseLines
      .map(
        (l) => `<tr><td>${escapeHtml(l.label)}</td><td class="num">${fmt0(l.actual2026)}</td><td class="num" style="font-weight:700;">${fmt0(l.budget2027)}</td><td class="num">${fmt0(l.variance)}</td><td class="num">${l.changePercent !== null ? `${l.changePercent}%` : '—'}</td></tr>`
      )
      .join('');
    pages.push(
      `${buildHeaderHtml(`المسار (5): خطة الموازنة التقديرية الشاملة — ${yr}`, `نمو الإيرادات: ${budgetSettings.revenueGrowthPercent}%`, logo)}
      <table>
        <thead>
          <tr style="background:${NAVY}; color:#FFFFFF;">
            <th style="text-align:right;">البند</th>
            <th style="text-align:left;">الأساس السنوي</th>
            <th style="text-align:left;">المقدر ${escapeHtml(yr)}</th>
            <th style="text-align:left;">التغير</th>
            <th style="text-align:left;">%</th>
          </tr>
        </thead>
        <tbody>
          <tr style="background:${GOLD_LIGHT}; font-weight:800;"><td colspan="5">الإيرادات التقديرية</td></tr>
          ${revRows}
          <tr style="background:${SLATE_BG}; font-weight:800;"><td>إجمالي الإيرادات</td><td class="num">${fmt0(p5.totalRevenue2026)}</td><td class="num">${fmt0(p5.totalRevenue2027)}</td><td class="num">${fmt0(p5.totalRevenue2027 - p5.totalRevenue2026)}</td><td class="num">${budgetSettings.revenueGrowthPercent}%</td></tr>
          <tr style="background:${GOLD_LIGHT}; font-weight:800;"><td colspan="5">المصروفات التقديرية</td></tr>
          ${expRows}
          <tr style="background:${SLATE_BG}; font-weight:800;"><td>إجمالي المصروفات</td><td class="num">${fmt0(p5.totalExpense2026)}</td><td class="num">${fmt0(p5.totalExpense2027)}</td><td class="num">${fmt0(p5.totalExpense2027 - p5.totalExpense2026)}</td><td class="num">—</td></tr>
          <tr style="background:${EMERALD_BG}; color:${EMERALD_TXT}; font-weight:800;"><td>صافي الربح التقديري</td><td class="num">${fmt0(p5.netProfit2026)}</td><td class="num">${fmt0(p5.netProfit2027)}</td><td class="num">${fmt0(p5.netProfit2027 - p5.netProfit2026)}</td><td class="num">—</td></tr>
        </tbody>
      </table>`
    );
  }

  for (const rep of reports) {
    pages.push(
      `${buildHeaderHtml(`تقرير تحليلي: ${rep.tableTitle}`, `الفترة: ${yr}`, logo)}${buildReportCardHtml(rep)}`
    );
  }

  await renderPagesToPdf(
    pages,
    `الموازنة_والتقارير_التحليلية_${safeFilePart(yr, 'المستهدفة')}.pdf`,
    'landscape',
    1120
  );
}

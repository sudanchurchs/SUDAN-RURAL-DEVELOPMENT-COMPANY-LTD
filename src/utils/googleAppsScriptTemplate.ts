/**
 * Ready-to-deploy Google Apps Script (Code.gs) that binds directly to the user's own Google Sheet.
 * Supports:
 *  - GET  ?action=ping   -> returns sheet info & health
 *  - GET  ?action=list   -> reads uploaded document index
 *  - POST { action: "saveDocument", document: {...} } -> saves parsed sheet(s), links, or audit findings
 */
export const GOOGLE_APPS_SCRIPT_CODE = `/**
 * شركة التنمية الريفية السودانية المحدودة
 * Google Apps Script لربط التطبيق مباشرة بملف Google Sheet كقاعدة بيانات
 *
 * خطوات التركيب (مرة واحدة فقط):
 * 1) افتح ملف Google Sheet جديد من حسابك.
 * 2) من القائمة العلوية اختر: Extensions (الإضافات) -> Apps Script.
 * 3) امسح أي كود موجود، الصق هذا الكود، واضغط Save (حفظ).
 * 4) اضغط Deploy (نشر) -> New deployment -> اختر Web app.
 * 5) اجعل Execute as: Me ، و Who has access: Anyone ثم اضغط Deploy وانسخ الرابط.
 */

var INDEX_SHEET = 'سجل_الملفات';
var LINKS_SHEET = 'روابط_قائمة_الدخل';
var AUDIT_SHEET = 'مراجعة_المركز_المالي';

function getOrCreateSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.setRightToLeft(true);
  }
  return sheet;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'ping';

    if (action === 'ping') {
      return jsonOut({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        timestamp: new Date().toISOString()
      });
    }

    if (action === 'list') {
      var idx = getOrCreateSheet(ss, INDEX_SHEET);
      var values = idx.getDataRange().getValues();
      return jsonOut({
        ok: true,
        sheetUrl: ss.getUrl(),
        rows: values
      });
    }

    return jsonOut({ ok: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var body = JSON.parse(e.postData.contents || '{}');
    var action = body.action || '';

    if (action === 'ping') {
      return jsonOut({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        timestamp: new Date().toISOString()
      });
    }

    if (action === 'saveDocument') {
      var doc = body.document;
      if (!doc) return jsonOut({ ok: false, error: 'Missing document payload' });

      var idx = getOrCreateSheet(ss, INDEX_SHEET);
      if (idx.getLastRow() === 0) {
        idx.appendRow(['المعرف', 'النوع', 'اسم الملف', 'الفترة', 'عدد الصفوف', 'تاريخ الرفع', 'اسم الورقة']);
      }

      var categoryLabel = {
        income_statement: 'قائمة الدخل',
        balance_sheet: 'المركز المالي',
        budget: 'الموازنات',
        payroll: 'المرتبات'
      }[doc.category] || doc.category;

      var createdTab = '';

      // 1) Save original sheets data
      if (doc.sheets && doc.sheets.length > 0) {
        var first = doc.sheets[0];
        var safeTitle = (categoryLabel + '_' + (doc.periodLabel || 'بيانات') + '_' + new Date().getTime().toString().slice(-4))
          .replace(/[\\\\/?*[\\]:]/g, '_')
          .slice(0, 95);
        createdTab = safeTitle;
        var ws = getOrCreateSheet(ss, safeTitle);
        ws.clear();
        if (first.headers && first.headers.length > 0) {
          ws.getRange(1, 1, 1, first.headers.length).setValues([first.headers]);
          ws.getRange(1, 1, 1, first.headers.length).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
        }
        if (first.rows && first.rows.length > 0) {
          ws.getRange(2, 1, first.rows.length, first.headers.length).setValues(first.rows);
        }
      }

      // 2) If Income Statement -> write structured Links tab
      if (doc.links && doc.links.length > 0) {
        var ls = getOrCreateSheet(ss, LINKS_SHEET);
        if (ls.getLastRow() === 0) {
          ls.appendRow(['الملف', 'الفترة', 'القسم', 'البند', 'القيمة', 'المرجع', 'صيغة الربط', 'تاريخ التحويل']);
          ls.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
        }
        var linkRows = doc.links.map(function (l) {
          return [doc.fileName, doc.periodLabel || '', l.section, l.label, l.valueDisplay, l.cellRef, l.formulaRef, new Date().toISOString()];
        });
        ls.getRange(ls.getLastRow() + 1, 1, linkRows.length, 8).setValues(linkRows);
      }

      // 3) If Balance Sheet -> write Audit Findings tab
      if (doc.auditFindings && doc.auditFindings.length > 0) {
        var au = getOrCreateSheet(ss, AUDIT_SHEET);
        if (au.getLastRow() === 0) {
          au.appendRow(['الملف', 'الفترة', 'الحالة', 'الورقة', 'البند', 'التفصيل', 'التوصية', 'الفارق', 'تاريخ المراجعة']);
          au.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
        }
        var auditRows = doc.auditFindings.map(function (f) {
          return [
            doc.fileName,
            doc.periodLabel || '',
            f.severity === 'error' ? 'خطأ' : (f.severity === 'warning' ? 'تنبيه' : 'سليم'),
            f.sheetName || '',
            f.item || '',
            f.detail || '',
            f.suggestion || '',
            typeof f.variance === 'number' ? f.variance : '',
            new Date().toISOString()
          ];
        });
        au.getRange(au.getLastRow() + 1, 1, auditRows.length, 9).setValues(auditRows);
      }

      idx.appendRow([
        doc.id,
        categoryLabel,
        doc.fileName,
        doc.periodLabel || '',
        doc.rowCount || 0,
        doc.uploadedAt || new Date().toISOString(),
        createdTab
      ]);

      return jsonOut({
        ok: true,
        sheetUrl: ss.getUrl(),
        sheetName: ss.getName(),
        createdTab: createdTab
      });
    }

    return jsonOut({ ok: false, error: 'Unsupported POST action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}
`;

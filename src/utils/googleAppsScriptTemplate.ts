/**
 * Ready-to-deploy Google Apps Script (Code.gs) v2.0 that binds directly to the user's own Google Sheet.
 * Supports:
 *  - GET  ?action=ping          -> returns sheet info, version & health
 *  - GET  ?action=list          -> reads uploaded document index
 *  - GET  ?action=listTemplates -> reads registered reference templates
 *  - POST { action: "saveDocument", document: {...} }  -> saves parsed sheet(s), links, audit findings & extra items
 *  - POST { action: "saveTemplate", template: {...} }  -> saves/updates reference template slot metadata & extra items
 *  - POST { action: "syncWorkspace", workspace: {...} } -> syncs full 5-pipeline summary, checks, human capital, extra columns & templates
 */
export const GOOGLE_APPS_SCRIPT_VERSION = '2.0';

export const GOOGLE_APPS_SCRIPT_CODE = `/**
 * شركة التنمية الريفية السودانية المحدودة
 * Google Apps Script — الإصدار 2.0 (محدّث ومتكامل مع المسارات الخمسة ومكتبة النماذج)
 *
 * الميزات المدعومة في هذا الإصدار:
 *  - حفظ ملفات الدخل والمركز المالي والرواجع والمرتبات والموازنة (مع إصلاح تساوي عدد الأعمدة)
 *  - تسجيل مكتبة النماذج المرجعية الخمسة (قائمة الدخل، المركز المالي، راجعة الدخل، راجعة المركز المالي، المرتبات)
 *  - حفظ جميع البنود والأعمدة الإضافية المكتشفة تلقائياً حتى لا يُفقد أي بند
 *  - مزامنة ملخص المسارات الخمسة والمطابقات والعنصر البشري 2027 دفعة واحدة
 *
 * خطوات التحديث أو التركيب:
 * 1) افتح ملف Google Sheet الخاص بك -> Extensions (الإضافات) -> Apps Script.
 * 2) امسح الكود القديم كاملاً، الصق هذا الكود الجديد (v2.0)، واضغط Save (حفظ).
 * 3) اضغط Deploy (نشر) -> Manage deployments -> Edit (أيقونة القلم) -> اختر New version -> Deploy.
 *    (أو New deployment -> Web app -> Execute as: Me -> Who has access: Anyone).
 */

var SCRIPT_VERSION = '2.0';
var INDEX_SHEET = 'سجل_الملفات';
var LINKS_SHEET = 'روابط_قائمة_الدخل';
var AUDIT_SHEET = 'مراجعة_المركز_المالي';
var TEMPLATES_SHEET = 'مكتبة_النماذج_المرجعية';
var EXTRAS_SHEET = 'بنود_وأعمدة_إضافية';
var SUMMARY_SHEET = 'ملخص_المسارات_الشامل';
var HC_SHEET = 'العنصر_البشري_2027';
var RECON_SHEET = 'المطابقة_الشاملة';

function getOrCreateSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.setRightToLeft(true);
  }
  return sheet;
}

function styleHeader(sheet, colCount) {
  if (colCount < 1) return;
  sheet.getRange(1, 1, 1, colCount)
    .setFontWeight('bold')
    .setBackground('#0B1F3A')
    .setFontColor('#FFFFFF');
}

function padRow(row, width) {
  var out = [];
  for (var i = 0; i < width; i++) {
    var val = (row && i < row.length) ? row[i] : '';
    out.push(val === null || val === undefined ? '' : val);
  }
  return out;
}

function safeTabName(raw) {
  return String(raw || 'ورقة')
    .replace(/[\\\\/?*[\\]:]/g, '_')
    .slice(0, 95);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function upsertTemplateRow(ss, tpl) {
  var ts = getOrCreateSheet(ss, TEMPLATES_SHEET);
  var headers = [
    'المعرّف',
    'اسم الملف',
    'عدد الأوراق',
    'أسماء الأوراق',
    'الصفوف',
    'الأعمدة',
    'البنود والأعمدة الإضافية',
    'تاريخ الحفظ'
  ];
  if (ts.getLastRow() === 0) {
    ts.appendRow(headers);
    styleHeader(ts, headers.length);
  }
  var extrasText = Array.isArray(tpl.extraItems) ? tpl.extraItems.join(' | ') : '';
  var sheetsText = Array.isArray(tpl.sheetNames) ? tpl.sheetNames.join(' | ') : '';
  var rowValues = [
    tpl.slot || '',
    tpl.fileName || '',
    tpl.sheetNames ? tpl.sheetNames.length : 0,
    sheetsText,
    tpl.rowCount || 0,
    tpl.colCount || 0,
    extrasText,
    tpl.uploadedAt || new Date().toISOString()
  ];

  var data = ts.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]) === String(tpl.slot)) {
      ts.getRange(r + 1, 1, 1, rowValues.length).setValues([rowValues]);
      return;
    }
  }
  ts.appendRow(rowValues);
}

function appendExtraItems(ss, sourceName, category, items) {
  if (!Array.isArray(items) || items.length === 0) return;
  var ex = getOrCreateSheet(ss, EXTRAS_SHEET);
  var headers = ['المصدر', 'النوع', 'اسم البند / العمود الإضافي', 'التاريخ'];
  if (ex.getLastRow() === 0) {
    ex.appendRow(headers);
    styleHeader(ex, headers.length);
  }
  var nowIso = new Date().toISOString();
  var rows = items.map(function (it) {
    var label = (typeof it === 'string') ? it : (it.label || it.name || JSON.stringify(it));
    return [sourceName || '', category || '', label, nowIso];
  });
  ex.getRange(ex.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'ping';

    if (action === 'ping') {
      return jsonOut({
        ok: true,
        version: SCRIPT_VERSION,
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
        version: SCRIPT_VERSION,
        sheetUrl: ss.getUrl(),
        rows: values
      });
    }

    if (action === 'listTemplates') {
      var ts = getOrCreateSheet(ss, TEMPLATES_SHEET);
      var tValues = ts.getDataRange().getValues();
      return jsonOut({
        ok: true,
        version: SCRIPT_VERSION,
        sheetUrl: ss.getUrl(),
        rows: tValues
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
    var body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    var action = body.action || '';

    if (action === 'ping') {
      return jsonOut({
        ok: true,
        version: SCRIPT_VERSION,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        timestamp: new Date().toISOString()
      });
    }

    if (action === 'saveTemplate') {
      var tpl = body.template;
      if (!tpl || !tpl.slot) {
        return jsonOut({ ok: false, error: 'Missing template payload' });
      }
      upsertTemplateRow(ss, tpl);
      if (Array.isArray(tpl.extraItems) && tpl.extraItems.length > 0) {
        appendExtraItems(ss, tpl.fileName || tpl.slot, 'نموذج مرجعي: ' + tpl.slot, tpl.extraItems);
      }
      return jsonOut({
        ok: true,
        version: SCRIPT_VERSION,
        sheetUrl: ss.getUrl(),
        sheetName: ss.getName(),
        slot: tpl.slot
      });
    }

    if (action === 'saveDocument') {
      var doc = body.document;
      if (!doc) return jsonOut({ ok: false, error: 'Missing document payload' });

      var idx = getOrCreateSheet(ss, INDEX_SHEET);
      if (idx.getLastRow() === 0) {
        idx.appendRow(['المعرف', 'النوع', 'اسم الملف', 'الفترة', 'عدد الصفوف', 'تاريخ الرفع', 'اسم الورقة']);
        styleHeader(idx, 7);
      }

      var categoryLabel = {
        income_statement: 'قائمة الدخل',
        income_return: 'راجعة قائمة الدخل',
        balance_sheet: 'المركز المالي',
        balance_return: 'راجعة المركز المالي',
        merged_reconciliation: 'الدمج والمطابقة',
        budget: 'الموازنات',
        budget_2027: 'موازنة 2027',
        payroll: 'المرتبات',
        payroll_2027: 'مرتبات 2027'
      }[doc.category] || doc.category || 'بيانات';

      var createdTab = '';

      if (doc.sheets && doc.sheets.length > 0) {
        var first = doc.sheets[0];
        var safeTitle = safeTabName(
          categoryLabel + '_' + (doc.periodLabel || 'بيانات') + '_' + new Date().getTime().toString().slice(-4)
        );
        createdTab = safeTitle;
        var ws = getOrCreateSheet(ss, safeTitle);
        ws.clear();

        var width = (first.headers && first.headers.length > 0) ? first.headers.length : 0;
        if (first.rows && first.rows.length > 0) {
          first.rows.forEach(function (r) {
            if (Array.isArray(r) && r.length > width) width = r.length;
          });
        }
        if (width > 0) {
          if (first.headers && first.headers.length > 0) {
            ws.getRange(1, 1, 1, width).setValues([padRow(first.headers, width)]);
            styleHeader(ws, width);
          }
          if (first.rows && first.rows.length > 0) {
            var padded = first.rows.map(function (r) { return padRow(r, width); });
            ws.getRange(first.headers && first.headers.length > 0 ? 2 : 1, 1, padded.length, width).setValues(padded);
          }
        }
      }

      if (doc.links && doc.links.length > 0) {
        var ls = getOrCreateSheet(ss, LINKS_SHEET);
        if (ls.getLastRow() === 0) {
          ls.appendRow(['الملف', 'الفترة', 'القسم', 'البند', 'القيمة', 'المرجع', 'صيغة الربط', 'تاريخ التحويل']);
          styleHeader(ls, 8);
        }
        var linkRows = doc.links.map(function (l) {
          return [doc.fileName, doc.periodLabel || '', l.section, l.label, l.valueDisplay, l.cellRef, l.formulaRef, new Date().toISOString()];
        });
        ls.getRange(ls.getLastRow() + 1, 1, linkRows.length, 8).setValues(linkRows);
      }

      if (doc.auditFindings && doc.auditFindings.length > 0) {
        var au = getOrCreateSheet(ss, AUDIT_SHEET);
        if (au.getLastRow() === 0) {
          au.appendRow(['الملف', 'الفترة', 'الحالة', 'الورقة', 'البند', 'التفصيل', 'التوصية', 'الفارق', 'تاريخ المراجعة']);
          styleHeader(au, 9);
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

      if (doc.extraItems && doc.extraItems.length > 0) {
        appendExtraItems(ss, doc.fileName || categoryLabel, categoryLabel, doc.extraItems);
      }

      idx.appendRow([
        doc.id || ('doc-' + new Date().getTime()),
        categoryLabel,
        doc.fileName || '',
        doc.periodLabel || '',
        doc.rowCount || 0,
        doc.uploadedAt || new Date().toISOString(),
        createdTab
      ]);

      return jsonOut({
        ok: true,
        version: SCRIPT_VERSION,
        sheetUrl: ss.getUrl(),
        sheetName: ss.getName(),
        createdTab: createdTab
      });
    }

    if (action === 'syncWorkspace') {
      var w = body.workspace;
      if (!w) return jsonOut({ ok: false, error: 'Missing workspace payload' });

      // 1) Summary sheet
      var sumSheet = getOrCreateSheet(ss, SUMMARY_SHEET);
      sumSheet.clear();
      var sumHeaders = ['المسار / المؤشر', 'القيمة', 'الحالة / الملاحظة', 'آخر تحديث'];
      sumSheet.getRange(1, 1, 1, 4).setValues([sumHeaders]);
      styleHeader(sumSheet, 4);
      var syncedAt = new Date().toISOString();
      var sumRows = (Array.isArray(w.summaryRows) ? w.summaryRows : []).map(function (r) {
        return [r.label || '', r.value !== undefined ? r.value : '', r.note || '', syncedAt];
      });
      if (sumRows.length > 0) {
        sumSheet.getRange(2, 1, sumRows.length, 4).setValues(sumRows);
      }

      // 2) Cross-statement reconciliation checks
      if (Array.isArray(w.reconciliationChecks) && w.reconciliationChecks.length > 0) {
        var rc = getOrCreateSheet(ss, RECON_SHEET);
        rc.clear();
        rc.getRange(1, 1, 1, 5).setValues([['المطابقة', 'القيمة أ', 'القيمة ب', 'الفارق', 'الحالة']]);
        styleHeader(rc, 5);
        var rcRows = w.reconciliationChecks.map(function (c) {
          return [c.title || '', c.lhs || 0, c.rhs || 0, c.diff || 0, c.passed ? 'مطابق' : 'غير مطابق'];
        });
        rc.getRange(2, 1, rcRows.length, 5).setValues(rcRows);
      }

      // 3) Human capital summary table
      if (Array.isArray(w.humanCapital) && w.humanCapital.length > 0) {
        var hc = getOrCreateSheet(ss, HC_SHEET);
        hc.clear();
        hc.getRange(1, 1, 1, 5).setValues([['الفرع / الولاية', 'العدد', 'الإجمالي الشهري', 'الإجمالي السنوي', 'التكلفة الشاملة']]);
        styleHeader(hc, 5);
        var hcRows = w.humanCapital.map(function (h) {
          return [h.branch || '', h.count || 0, h.monthlyTotal || 0, h.annualTotal || 0, h.comprehensiveAnnualCost || 0];
        });
        hc.getRange(2, 1, hcRows.length, 5).setValues(hcRows);
      }

      // 4) Templates registry
      if (Array.isArray(w.templates) && w.templates.length > 0) {
        w.templates.forEach(function (tpl) {
          upsertTemplateRow(ss, tpl);
        });
      }

      // 5) Extra discovered payroll columns / items
      if (Array.isArray(w.extraItems) && w.extraItems.length > 0) {
        appendExtraItems(ss, 'مزامنة شاملة ' + (w.periodLabel || ''), 'بنود/أعمدة إضافية', w.extraItems);
      }

      return jsonOut({
        ok: true,
        version: SCRIPT_VERSION,
        sheetUrl: ss.getUrl(),
        sheetName: ss.getName(),
        syncedAt: syncedAt
      });
    }

    return jsonOut({ ok: false, error: 'Unsupported POST action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}
`;

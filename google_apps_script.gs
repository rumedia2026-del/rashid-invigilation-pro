/**
 * الموزّع الذكي لجداول المراقبين — جامعة رشيد (PRO 15.0 Cloud)
 * Google Apps Script — Web App للمزامنة السحابية وتحديث تقرير العدالة الشهري تلقائيًا
 *
 * خطوات التفعيل السريعة (مرة واحدة فقط):
 * 1. افتح Google Sheets جديدًا على حسابك (drive.google.com -> New -> Google Sheets).
 * 2. من القائمة العلوية اختر: Extensions (الإضافات) -> Apps Script.
 * 3. امسح الكود الموجود والصق هذا الملف بالكامل ثم احفظ (Ctrl+S).
 * 4. (اختياري لزيادة الأمان) غيّر قيمة SYNC_SECRET بالأسفل لكلمة سر خاصة بك، أو اتركها فارغة.
 * 5. اضغط Deploy (نشر) -> New deployment (نشر جديد) -> Type: Web app:
 *    - Execute as: Me (أنا)
 *    - Who has access: Anyone (أي شخص لديه الرابط)
 * 6. انسخ رابط Web App URL والصقه داخل تطبيق جامعة رشيد في نافذة:
 *    «☁ المزامنة السحابية بين الأجهزة -> الربط عبر Google Sheets».
 */

var SYNC_SECRET = ''; // اختياري: ضع كلمة سر هنا وطابقها في إعدادات التطبيق
var STATE_SHEET_NAME = '_RashidCloudState';
var REPORT_SHEET_NAME = 'تقرير العدالة الشهري';
var CHUNK_SIZE = 45000; // أقل من حد الخلية في Google Sheets (50,000 حرف)

function verifySecret_(secret) {
  if (!SYNC_SECRET) return true;
  return String(secret || '') === String(SYNC_SECRET);
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet_(ss, name, hidden) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (hidden) sheet.hideSheet();
  }
  return sheet;
}

function readStoredState_(ss) {
  var sheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (!sheet) return null;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var vals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var joined = vals.map(function (r) { return String(r[0] || ''); }).join('');
  if (!joined) return null;
  try {
    return JSON.parse(joined);
  } catch (err) {
    return null;
  }
}

function writeStoredState_(ss, stateObj) {
  var sheet = getOrCreateSheet_(ss, STATE_SHEET_NAME, true);
  var json = JSON.stringify(stateObj);
  var chunks = [];
  for (var i = 0; i < json.length; i += CHUNK_SIZE) {
    chunks.push([json.slice(i, i + CHUNK_SIZE)]);
  }
  sheet.clearContents();
  sheet.getRange(1, 1, 1, 2).setValues([['chunk_data', 'updated_at_' + new Date().toISOString()]]);
  if (chunks.length) {
    sheet.getRange(2, 1, chunks.length, 1).setValues(chunks);
  }
}

function updateMonthlyReportSheet_(ss, reportRows, monthLabel) {
  if (!Array.isArray(reportRows) || !reportRows.length) return;
  var sheet = getOrCreateSheet_(ss, REPORT_SHEET_NAME, false);
  sheet.clear();
  sheet.setRightToLeft(true);

  var title = 'تقرير العدالة والأحمال الشهري — جامعة رشيد (' + (monthLabel || '') + ') • آخر تحديث: ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  sheet.getRange(1, 1, 1, 7).merge().setValue(title)
    .setFontWeight('bold').setFontSize(13).setBackground('#164967').setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  var headers = [['الاسم', 'الفئة', 'الجهة / الكلية', 'عدد المرات', 'عدد الأيام', 'آخر تاريخ دخول', 'تفاصيل الأيام والفترات']];
  sheet.getRange(2, 1, 1, 7).setValues(headers)
    .setFontWeight('bold').setBackground('#e6f2f8').setFontColor('#143a52')
    .setHorizontalAlignment('center');

  var rows = reportRows.map(function (r) {
    return [
      String(r.name || ''),
      String(r.role || ''),
      String(r.dept || ''),
      Number(r.shifts || 0),
      Number(r.days || 0),
      String(r.lastDate || 'لم يدخل بعد'),
      String(r.details || '')
    ];
  });

  sheet.getRange(3, 1, rows.length, 7).setValues(rows);
  sheet.getRange(2, 1, rows.length + 1, 7).setBorder(true, true, true, true, true, true, '#cbdbe5', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(2);
  sheet.autoResizeColumns(1, 6);
  sheet.setColumnWidth(7, 380);
}

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    if (!verifySecret_(params.secret)) {
      return jsonOut_({ ok: false, error: 'Unauthorized: رمز الحماية غير صحيح' });
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var state = readStoredState_(ss);
    return jsonOut_({
      ok: true,
      action: 'pull',
      hasState: !!state,
      state: state,
      serverTime: new Date().toISOString()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    if (!verifySecret_(body.secret)) {
      return jsonOut_({ ok: false, error: 'Unauthorized: رمز الحماية غير صحيح' });
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (body.action === 'pull') {
      var existing = readStoredState_(ss);
      return jsonOut_({ ok: true, action: 'pull', hasState: !!existing, state: existing, serverTime: new Date().toISOString() });
    }
    if (!body.state || typeof body.state !== 'object') {
      return jsonOut_({ ok: false, error: 'بيانات المزامنة غير صالحة' });
    }
    writeStoredState_(ss, body.state);
    if (Array.isArray(body.monthlyReportRows) && body.monthlyReportRows.length) {
      updateMonthlyReportSheet_(ss, body.monthlyReportRows, body.activeMonth || '');
    }
    return jsonOut_({
      ok: true,
      action: 'push',
      savedAt: new Date().toISOString(),
      reportRowsUpdated: Array.isArray(body.monthlyReportRows) ? body.monthlyReportRows.length : 0
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

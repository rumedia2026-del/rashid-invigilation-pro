/**
 * الموزّع الذكي لجداول المراقبين — جامعة رشيد (PRO 15.0 Cloud)
 * Google Apps Script — Web App للمزامنة السحابية مع التحقق من الرقم السري (PIN Hash) وتحديث تقرير العدالة الشهري تلقائيًا
 *
 * خطوات التفعيل (3 خطوات فقط):
 * 1. افتح Google Sheets جديدًا ← Extensions (الإضافات) ← Apps Script ← الصق هذا الكود واحفظ.
 * 2. اضغط Deploy (نشر) ← New deployment ← Web app ← Execute as: Me ← Who has access: Anyone.
 * 3. انسخ رابط Web App URL (ينتهي بـ /exec) وضعه في متغير DEFAULT_SHEET_SYNC_URL داخل index.html (أو أرسله لدمجه تلقائيًا).
 */

var SYNC_SECRET = ''; // اختياري إضافي فوق حماية الـ PIN Hash
var STATE_SHEET_NAME = '_RashidCloudState';
var REPORT_SHEET_NAME = 'تقرير العدالة الشهري';
var CHUNK_SIZE = 45000;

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

function getStoredPinHash_(state) {
  if (!state || !state.security || !state.security.pinHash) return '';
  return String(state.security.pinHash).trim().toLowerCase();
}

function isValidSha256Hex_(h) {
  return /^[a-f0-9]{64}$/i.test(String(h || '').trim());
}

function verifyPinHashAccess_(storedState, incomingPinHash, prevPinHash) {
  var storedHash = getStoredPinHash_(storedState);
  // أول استخدام قبل تعيين أي PIN في السحابة: يُسمح بالتهيئة الأولى
  if (!storedHash) return { ok: true, isFirstInit: true };
  var reqHash = String(incomingPinHash || '').trim().toLowerCase();
  var prevHash = String(prevPinHash || '').trim().toLowerCase();
  if (!reqHash && !prevHash) {
    return { ok: false, code: 'PIN_REQUIRED', error: 'يلزم إدخال الرقم السري (PIN) للوصول إلى البيانات السحابية.' };
  }
  if (reqHash === storedHash || (prevHash && prevHash === storedHash)) {
    return { ok: true, isFirstInit: false };
  }
  return { ok: false, code: 'PIN_INVALID', error: 'الرقم السري (PIN) غير صحيح.' };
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
      return jsonOut_({ ok: false, code: 'UNAUTHORIZED', error: 'رمز الحماية غير صحيح' });
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var state = readStoredState_(ss);
    var storedHash = getStoredPinHash_(state);

    // فحص الحالة بدون كشف أي بيانات خاصة (لمعرفة هل يوجد PIN سحابي مسبقًا أم لا)
    if (params.action === 'status') {
      return jsonOut_({
        ok: true,
        action: 'status',
        hasState: !!state,
        hasPin: !!storedHash,
        serverTime: new Date().toISOString()
      });
    }

    // التحقق الصارم من PIN Hash قبل إرجاع أي بيانات
    var auth = verifyPinHashAccess_(state, params.pinHash, '');
    if (!auth.ok) {
      return jsonOut_({ ok: false, code: auth.code, error: auth.error, hasPin: !!storedHash });
    }

    return jsonOut_({
      ok: true,
      action: 'pull',
      hasState: !!state,
      hasPin: !!storedHash,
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
      return jsonOut_({ ok: false, code: 'UNAUTHORIZED', error: 'رمز الحماية غير صحيح' });
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var existing = readStoredState_(ss);
    var storedHash = getStoredPinHash_(existing);

    if (body.action === 'status') {
      return jsonOut_({ ok: true, action: 'status', hasState: !!existing, hasPin: !!storedHash, serverTime: new Date().toISOString() });
    }

    // التحقق من PIN Hash قبل القراءة أو الكتابة
    var incomingPinHash = body.pinHash || getStoredPinHash_(body.state);
    var auth = verifyPinHashAccess_(existing, incomingPinHash, body.prevPinHash || '');
    if (!auth.ok) {
      return jsonOut_({ ok: false, code: auth.code, error: auth.error, hasPin: !!storedHash });
    }

    if (body.action === 'pull') {
      return jsonOut_({
        ok: true,
        action: 'pull',
        hasState: !!existing,
        hasPin: !!storedHash,
        state: existing,
        serverTime: new Date().toISOString()
      });
    }

    if (!body.state || typeof body.state !== 'object') {
      return jsonOut_({ ok: false, error: 'بيانات المزامنة غير صالحة' });
    }
    if (storedHash && !isValidSha256Hex_(getStoredPinHash_(body.state))) {
      return jsonOut_({ ok: false, code: 'PIN_REQUIRED', error: 'لا يجوز مسح بصمة الرقم السري (PIN Hash) من السحابة.' });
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

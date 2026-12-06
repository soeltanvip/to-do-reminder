const SPREADSHEET_ID = '1GlIlXolZKI1UG8j0QpjRCXWA1Lf8YylaWmEpku0dTFs';
const TZ = 'Asia/Jakarta';
const SHEET_TUGAS = 'Tugas';
const SHEET_LOG = 'Log';

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'tasks') {
    return ContentService
      .createTextOutput(JSON.stringify(getDashboardData()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('To Do & Pengingat')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ponytail: lightweight JSON endpoint for okegas extension without OAuth; add shared secret check when exposing URL publicly
function doPost(e) {
  try {
    var body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    var result;
    if (body.action === 'complete') {
      result = markTaskDone(body.id);
    } else {
      result = addTask(body);
    }
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function setupDatabase() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  var tugasHeaders = ['ID', 'Judul', 'Tanggal', 'Jam', 'Status', 'Sudah Diingatkan', 'Dibuat Pada'];
  var tugasSheet = ss.getSheetByName(SHEET_TUGAS) || ss.insertSheet(SHEET_TUGAS);
  tugasSheet.getRange(1, 1, 1, tugasHeaders.length).setValues([tugasHeaders]);
  tugasSheet.getRange('C:D').setNumberFormat('@');

  var logHeaders = ['Timestamp', 'ID Tugas', 'Judul', 'Error', 'Status Retry'];
  var logSheet = ss.getSheetByName(SHEET_LOG) || ss.insertSheet(SHEET_LOG);
  logSheet.getRange(1, 1, 1, logHeaders.length).setValues([logHeaders]);

  ensureReminderTrigger_();
  return { ok: true, data: { initialized: true } };
}

function ensureReminderTrigger_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'checkReminders') {
      return;
    }
  }
  ScriptApp.newTrigger('checkReminders')
    .timeBased()
    .everyMinutes(5)
    .create();
}

function serializeForClient(value) {
  if (value === null || value === undefined || typeof value === 'function') {
    return null;
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  if (Array.isArray(value)) {
    var arr = [];
    for (var i = 0; i < value.length; i++) {
      arr.push(serializeForClient(value[i]));
    }
    return arr;
  }
  if (typeof value === 'object') {
    var out = {};
    var keys = Object.keys(value);
    for (var j = 0; j < keys.length; j++) {
      out[keys[j]] = serializeForClient(value[keys[j]]);
    }
    return out;
  }
  return value;
}

function formatCellDate_(val, pattern, sheetTz) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, sheetTz || TZ, pattern);
  }
  return String(val || '').trim();
}

function getDashboardData() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheetTz = ss.getSpreadsheetTimeZone() || TZ;
    var tugasSheet = ss.getSheetByName(SHEET_TUGAS);
    var logSheet = ss.getSheetByName(SHEET_LOG);

    var tasks = [];
    if (tugasSheet && tugasSheet.getLastRow() > 1) {
      var rows = tugasSheet.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        var r = rows[i];
        if (!r[0] && !r[1]) continue;
        tasks.push({
          id: String(r[0] || ''),
          judul: String(r[1] || ''),
          tanggal: formatCellDate_(r[2], 'yyyy-MM-dd', sheetTz),
          jam: formatCellDate_(r[3], 'HH:mm', sheetTz),
          status: String(r[4] || 'Belum'),
          sudahDiingatkan: String(r[5] || 'tidak'),
          dibuatPada: serializeForClient(r[6])
        });
      }
      tasks.sort(function(a, b) {
        var keyA = a.tanggal + ' ' + a.jam;
        var keyB = b.tanggal + ' ' + b.jam;
        return keyA < keyB ? -1 : (keyA > keyB ? 1 : 0);
      });
    }

    var logs = [];
    if (logSheet && logSheet.getLastRow() > 1) {
      var logRows = logSheet.getDataRange().getValues();
      for (var j = logRows.length - 1; j >= 1; j--) {
        var lr = logRows[j];
        if (!lr[0] && !lr[3]) continue;
        logs.push({
          timestamp: formatCellDate_(lr[0], 'yyyy-MM-dd HH:mm:ss', TZ),
          taskId: String(lr[1] || ''),
          judul: String(lr[2] || ''),
          error: String(lr[3] || ''),
          retryStatus: String(lr[4] || '')
        });
      }
    }

    var props = PropertiesService.getScriptProperties();
    var hasConfig = !!(props.getProperty('TELEGRAM_BOT_TOKEN') && props.getProperty('TELEGRAM_CHAT_ID'));

    return serializeForClient({
      ok: true,
      data: {
        tasks: tasks,
        logs: logs,
        telegramConfigured: hasConfig,
        serverTime: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')
      }
    });
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

function addTask(payload) {
  var lock = LockService.getScriptLock();
  try {
    var judul = String((payload && payload.judul) || '').trim();
    var tanggal = String((payload && payload.tanggal) || '').trim();
    var jam = String((payload && payload.jam) || '').trim();

    if (!judul || !tanggal || !jam) {
      return { ok: false, message: 'Judul, Tanggal, dan Jam pengingat wajib diisi.' };
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal) || !/^\d{2}:\d{2}$/.test(jam)) {
      return { ok: false, message: 'Format Tanggal (YYYY-MM-DD) atau Jam (HH:mm) tidak valid.' };
    }

    lock.waitLock(10000);
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SHEET_TUGAS);
    if (!sheet) {
      return { ok: false, message: 'Sheet "Tugas" belum diinisialisasi. Jalankan setupDatabase().' };
    }

    var id = 'T-' + new Date().getTime() + '-' + Math.floor(Math.random() * 1000);
    var nowStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([id, judul, "'" + tanggal, "'" + jam, 'Belum', 'tidak', nowStr]);

    return serializeForClient({
      ok: true,
      data: {
        id: id,
        judul: judul,
        tanggal: tanggal,
        jam: jam,
        status: 'Belum',
        sudahDiingatkan: 'tidak'
      }
    });
  } catch (err) {
    return { ok: false, message: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function markTaskDone(taskId) {
  var lock = LockService.getScriptLock();
  try {
    var id = String(taskId || '').trim();
    if (!id) {
      return { ok: false, message: 'ID tugas tidak valid.' };
    }

    lock.waitLock(10000);
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SHEET_TUGAS);
    if (!sheet) {
      return { ok: false, message: 'Sheet "Tugas" tidak ditemukan.' };
    }

    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === id) {
        sheet.getRange(i + 1, 5).setValue('Selesai');
        return { ok: true, data: { id: id, status: 'Selesai' } };
      }
    }
    return { ok: false, message: 'Tugas tidak ditemukan.' };
  } catch (err) {
    return { ok: false, message: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function isTaskDue_(status, reminded, tanggal, jam, nowStr) {
  return status === 'Belum' && reminded === 'tidak' && tanggal && jam && (tanggal + ' ' + jam <= nowStr);
}

function checkReminders() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return;
  }

  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheetTz = ss.getSpreadsheetTimeZone() || TZ;
    var tugasSheet = ss.getSheetByName(SHEET_TUGAS);
    var logSheet = ss.getSheetByName(SHEET_LOG);
    if (!tugasSheet || tugasSheet.getLastRow() < 2) {
      return;
    }

    var props = PropertiesService.getScriptProperties();
    var token = props.getProperty('TELEGRAM_BOT_TOKEN');
    var chatId = props.getProperty('TELEGRAM_CHAT_ID');
    var nowStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    var nowFull = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');

    var rows = tugasSheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var id = String(rows[i][0] || '');
      var judul = String(rows[i][1] || '');
      var tanggal = formatCellDate_(rows[i][2], 'yyyy-MM-dd', sheetTz);
      var jam = formatCellDate_(rows[i][3], 'HH:mm', sheetTz);
      var status = String(rows[i][4] || '');
      var reminded = String(rows[i][5] || '');

      if (!isTaskDue_(status, reminded, tanggal, jam, nowStr)) {
        continue;
      }

      if (!token || !chatId) {
        if (logSheet) {
          logSheet.appendRow([nowFull, id, judul, 'TELEGRAM_BOT_TOKEN atau TELEGRAM_CHAT_ID belum diatur di Script Properties', 'Menunggu retry']);
        }
        continue;
      }

      try {
        var text = 'Pengingat Tugas:\n' + judul + '\nJam Pengingat: ' + tanggal + ' ' + jam + ' WIB';
        var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
          method: 'post',
          contentType: 'application/json',
          payload: JSON.stringify({ chat_id: chatId, text: text }),
          muteHttpExceptions: true
        });
        var code = res.getResponseCode();
        var body = JSON.parse(res.getContentText() || '{}');

        if (code === 200 && body.ok === true) {
          tugasSheet.getRange(i + 1, 6).setValue('ya');
          SpreadsheetApp.flush();
        } else {
          throw new Error('HTTP ' + code + ': ' + (body.description || res.getContentText()));
        }
      } catch (sendErr) {
        if (logSheet) {
          logSheet.appendRow([nowFull, id, judul, sendErr.message, 'Menunggu retry']);
        }
      }
    }
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function runSelfCheck() {
  if (!isTaskDue_('Belum', 'tidak', '2025-01-01', '09:00', '2025-01-01 09:05')) {
    throw new Error('SelfCheck gagal: tugas lewat waktu seharusnya due');
  }
  if (isTaskDue_('Selesai', 'tidak', '2025-01-01', '09:00', '2025-01-01 09:05')) {
    throw new Error('SelfCheck gagal: tugas Selesai tidak boleh due');
  }
  if (isTaskDue_('Belum', 'ya', '2025-01-01', '09:00', '2025-01-01 09:05')) {
    throw new Error('SelfCheck gagal: tugas sudah diingatkan tidak boleh due');
  }
  var serialized = serializeForClient({ d: new Date('2025-01-01T00:00:00Z'), ok: true });
  if (typeof serialized.d !== 'string') {
    throw new Error('SelfCheck gagal: Date harus diserialisasi ke string');
  }
  return 'OK';
}

/* ===== WarisanKu <-> Google Sheets (Code.gs) =====
1) Buka spreadsheet anda > Extensions > Apps Script
2) Padam semua kod sedia ada dan tampal kod ini
3) Tukar nilai API_SECRET di bawah kepada kata kunci rahsia anda, lalu Simpan (Ctrl+S)
4) Deploy > New deployment > jenis: Web app
   - Execute as : Me
   - Who has access : Anyone
5) Salin Web app URL (/exec) & masukkan Kunci API yang sama dalam aplikasi WarisanKu
Nota: log pendaftaran tidak memerlukan API key kerana borang daftar digunakan sebelum tetapan API boleh diisi. Permintaan itu hanya boleh menambah baris Pendaftaran; jangan kongsi spreadsheet kepada umum. */

var API_SECRET = 'tukar-kunci-rahsia-anda-2026';
var SHEET_NAME = 'WarisanKu';
var HEADERS = ['id','nama','jantina','lahir','meninggal','hidup','ayah','ibu','pasangan','lokasi','pekerjaan','catatan','foto','foto2'];
var REGISTRATION_SHEET_NAME = 'Pendaftaran';
var REGISTRATION_HEADERS = ['id_akaun','nama','nama_pengguna','peranan','tarikh_daftar'];

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
  }
  if (s.getLastRow() < 1) {
    s.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return s;
}

function getRegistrationSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(REGISTRATION_SHEET_NAME);
  if (!s) s = ss.insertSheet(REGISTRATION_SHEET_NAME);
  if (s.getLastRow() < 1) {
    s.getRange(1, 1, 1, REGISTRATION_HEADERS.length).setValues([REGISTRATION_HEADERS]);
    s.setFrozenRows(1);
  }
  return s;
}

function safeFormula_(v) {
  var str = (v === null || v === undefined) ? '' : String(v);
  if (/^[=+\-@]/.test(str)) return "'" + str;
  return str;
}

function cellStr_(v) {
  if (v instanceof Date) {
    var m = v.getMonth() + 1, d = v.getDate();
    return v.getFullYear() + '-' + (m < 10 ? '0' : '') + m + '-' + (d < 10 ? '0' : '') + d;
  }
  var str = (v === null || v === undefined) ? '' : String(v);
  return str.replace(/^'([=+\-@])/, '$1');
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    if (API_SECRET && (!e || !e.parameter || e.parameter.key !== API_SECRET)) {
      return out_({ ok: false, error: 'Kunci API tidak sah atau tiada.' });
    }
    var s = getSheet_();
    var last = s.getLastRow();
    var rows = [];
    if (last > 1) {
      rows = s.getRange(2, 1, last - 1, HEADERS.length).getValues()
        .filter(function(r) { return r[0]; })
        .map(function(r) {
          return {
            id: cellStr_(r[0]),
            nama: cellStr_(r[1]),
            jantina: cellStr_(r[2]),
            lahir: cellStr_(r[3]),
            meninggal: cellStr_(r[4]),
            hidup: (cellStr_(r[5]) === '1'),
            ayah: cellStr_(r[6]),
            ibu: cellStr_(r[7]),
            pasangan: cellStr_(r[8]),
            lokasi: cellStr_(r[9]),
            pekerjaan: cellStr_(r[10]),
            catatan: cellStr_(r[11]),
            foto: cellStr_(r[12]) + cellStr_(r[13])
          };
        });
    }
    return out_({ ok: true, rows: rows });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.action !== 'register' && API_SECRET && body.key !== API_SECRET) {
      return out_({ ok: false, error: 'Kunci API tidak sah.' });
    }
    if (body.action === 'register') {
      var r = body.registration || {};
      var id = String(r.id || '').trim();
      var nama = String(r.nama || '').trim();
      var username = String(r.username || '').trim().toLowerCase();
      var role = String(r.role || '');
      if (!id || id.length > 80 || !nama || nama.length > 100 || !/^[a-z0-9_.]{3,20}$/.test(username) || (role !== 'admin' && role !== 'waris')) {
        return out_({ ok: false, error: 'Maklumat pendaftaran tidak sah.' });
      }
      var lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        var rs = getRegistrationSheet_();
        rs.appendRow([safeFormula_(id), safeFormula_(nama), safeFormula_(username), role, new Date()]);
        var row = rs.getLastRow();
        rs.getRange(row, 1, 1, 4).setNumberFormat('@');
        rs.getRange(row, 5).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      } finally {
        lock.releaseLock();
      }
      return out_({ ok: true });
    }
    if (body.action === 'push') {
      var s = getSheet_();
      s.clearContents();
      s.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
      var rows = (body.rows || []).map(function(r) {
        var f = r.foto || '';
        return [
          safeFormula_(r.id),
          safeFormula_(r.nama),
          safeFormula_(r.jantina),
          safeFormula_(r.lahir),
          safeFormula_(r.meninggal),
          r.hidup ? 1 : 0,
          safeFormula_(r.ayah),
          safeFormula_(r.ibu),
          safeFormula_(r.pasangan),
          safeFormula_(r.lokasi),
          safeFormula_(r.pekerjaan),
          safeFormula_(r.catatan),
          f.slice(0, 49000),
          f.slice(49000, 98000)
        ];
      });
      if (rows.length) {
        s.getRange(2, 1, rows.length, HEADERS.length)
          .setNumberFormat('@')
          .setValues(rows);
      }
      return out_({ ok: true, count: rows.length });
    }
    return out_({ ok: false, error: 'Tindakan tidak dikenali: ' + body.action });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

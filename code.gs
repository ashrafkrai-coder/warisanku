/* ===== WarisanKu <-> Google Sheets (Code.gs) =====
1) Buka spreadsheet anda > Extensions > Apps Script
2) Padam semua kod sedia ada dan tampal kod ini
3) Tukar nilai API_SECRET di bawah kepada kata kunci rahsia anda, lalu Simpan (Ctrl+S)
4) Deploy > New deployment > jenis: Web app
   - Execute as : Me
   - Who has access : Anyone
5) Salin Web app URL (/exec) & masukkan Kunci API yang sama dalam aplikasi WarisanKu */

var API_SECRET = 'tukar-kunci-rahsia-anda-2026';
var SHEET_NAME = 'WarisanKu';
var HEADERS = ['id','nama','jantina','lahir','meninggal','hidup','ayah','ibu','pasangan','lokasi','pekerjaan','catatan','foto','foto2'];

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
    if (API_SECRET && body.key !== API_SECRET) {
      return out_({ ok: false, error: 'Kunci API tidak sah.' });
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
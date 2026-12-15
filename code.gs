/* ===== WarisanKu <-> Google Sheets (Code.gs) =====
1) Buka spreadsheet anda > Extensions > Apps Script
2) Padam semua kod sedia ada dan tampal kod ini
3) Tukar nilai API_SECRET di bawah kepada kata kunci rahsia anda, lalu Simpan (Ctrl+S)
4) Deploy > New deployment > jenis: Web app
   - Execute as : Me
   - Who has access : Anyone
5) Salin Web app URL (/exec) & masukkan Kunci API yang sama dalam aplikasi WarisanKu
Nota: authStatus/authRegister/authStart/authFinish/authValidate ialah endpoint awam untuk membolehkan login sebelum pengguna mengisi API key. Akaun disimpan di tab Akaun dengan salt/verifier PBKDF2; hadkan akses spreadsheet. Daftar pertama menjadi Admin, seterusnya Waris. Tukar peranan dalam lajur peranan tab Akaun untuk melantik Admin tambahan. */

var API_SECRET = 'tukar-kunci-rahsia-anda-2026';
var SHEET_NAME = 'WarisanKu';
var HEADERS = ['id','nama','jantina','lahir','meninggal','hidup','ayah','ibu','pasangan','lokasi','pekerjaan','catatan','foto','foto2'];
var REGISTRATION_SHEET_NAME = 'Pendaftaran';
var REGISTRATION_HEADERS = ['id_akaun','nama','nama_pengguna','peranan','tarikh_daftar'];
var ACCOUNTS_SHEET_NAME = 'Akaun';
var ACCOUNT_HEADERS = ['id','nama','nama_pengguna','salt','iterations','verifier','peranan','aktif','tarikh_daftar'];
var AUTH_KDF_ITERATIONS = 210000;
var AUTH_SESSION_SECONDS = 21600;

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

function getAccountsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(ACCOUNTS_SHEET_NAME);
  if (!s) s = ss.insertSheet(ACCOUNTS_SHEET_NAME);
  if (s.getLastRow() < 1) {
    s.getRange(1, 1, 1, ACCOUNT_HEADERS.length).setValues([ACCOUNT_HEADERS]);
    s.setFrozenRows(1);
  }
  return s;
}

function findAccount_(username) {
  var s = getAccountsSheet_();
  var last = s.getLastRow();
  if (last < 2) return null;
  var rows = s.getRange(2, 1, last - 1, ACCOUNT_HEADERS.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][2]).toLowerCase() === username) {
      return { row: i + 2, id: String(rows[i][0]), nama: String(rows[i][1]), username: String(rows[i][2]), salt: String(rows[i][3]), iterations: Number(rows[i][4]), verifier: String(rows[i][5]), role: String(rows[i][6]), active: String(rows[i][7]).toLowerCase() !== 'false' };
    }
  }
  return null;
}

function publicAccount_(a) {
  return { id: a.id, nama: a.nama, username: a.username, role: a.role };
}

function bytesHex_(bytes) {
  return bytes.map(function(b) { var n = b < 0 ? b + 256 : b; return ('0' + n.toString(16)).slice(-2); }).join('');
}

function issueAuthSession_(a) {
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('session:' + token, JSON.stringify(publicAccount_(a)), AUTH_SESSION_SECONDS);
  return token;
}

function authPost_(body) {
  var action = body.action;
  if (action === 'authStatus') {
    var s = getAccountsSheet_();
    return { ok: true, initialized: s.getLastRow() > 1 };
  }
  if (action === 'authRegister') {
    var r = body.account || {};
    var id = String(r.id || '').trim();
    var nama = String(r.nama || '').trim();
    var username = String(r.username || '').trim().toLowerCase();
    var salt = String(r.salt || '').trim().toLowerCase();
    var verifier = String(r.verifier || '').trim().toLowerCase();
    if (!id || id.length > 80 || !nama || nama.length > 100 || !/^[a-z0-9_.]{3,20}$/.test(username) || !/^[a-f0-9]{32}$/.test(salt) || !/^[a-f0-9]{64}$/.test(verifier) || Number(r.iterations) !== AUTH_KDF_ITERATIONS) {
      return { ok: false, error: 'Maklumat pendaftaran tidak sah.' };
    }
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var s = getAccountsSheet_();
      if (findAccount_(username)) return { ok: false, error: 'Nama pengguna telah digunakan.' };
      var first = s.getLastRow() < 2;
      var role = first ? 'admin' : 'waris';
      s.appendRow([safeFormula_(id), safeFormula_(nama), safeFormula_(username), salt, AUTH_KDF_ITERATIONS, verifier, role, true, new Date()]);
      var row = s.getLastRow();
      s.getRange(row, 1, 1, 8).setNumberFormat('@');
      s.getRange(row, 9).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      var reg = getRegistrationSheet_();
      reg.appendRow([safeFormula_(id), safeFormula_(nama), safeFormula_(username), role, new Date()]);
      var rr = reg.getLastRow();
      reg.getRange(rr, 1, 1, 4).setNumberFormat('@');
      reg.getRange(rr, 5).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      var account = { id: id, nama: nama, username: username, role: role };
      return { ok: true, user: account, token: issueAuthSession_(account) };
    } finally {
      lock.releaseLock();
    }
  }
  if (action === 'authStart') {
    var username = String(body.username || '').trim().toLowerCase();
    var cache = CacheService.getScriptCache();
    if (Number(cache.get('authfail:' + username) || 0) >= 8) return { ok: false, error: 'Terlalu banyak cubaan. Cuba lagi dalam 15 minit.' };
    var account = findAccount_(username);
    if (!account || !account.active) return { ok: false, error: 'Nama pengguna atau kata laluan tidak sah.' };
    var challengeId = Utilities.getUuid().replace(/-/g, '');
    var challenge = Utilities.getUuid() + ':' + new Date().getTime();
    CacheService.getScriptCache().put('challenge:' + challengeId, JSON.stringify({ username: username, challenge: challenge }), 120);
    return { ok: true, salt: account.salt, iterations: account.iterations, challengeId: challengeId, challenge: challenge };
  }
  if (action === 'authFinish') {
    var challengeId = String(body.challengeId || '');
    var cache = CacheService.getScriptCache();
    var raw = cache.get('challenge:' + challengeId);
    cache.remove('challenge:' + challengeId);
    if (!raw) return { ok: false, error: 'Sesi log masuk tamat. Cuba lagi.' };
    var challenge = JSON.parse(raw);
    var account = findAccount_(challenge.username);
    if (!account || !account.active) return { ok: false, error: 'Nama pengguna atau kata laluan tidak sah.' };
    var challengeBytes = Utilities.newBlob(challenge.challenge, 'text/plain').getBytes();
    var expected = bytesHex_(Utilities.computeHmacSha256Signature(challengeBytes, hexBytes_(account.verifier)));
    if (!constantTimeEqual_(expected, String(body.proof || '').toLowerCase())) {
      var failKey = 'authfail:' + challenge.username;
      var failures = Number(cache.get(failKey) || 0) + 1;
      cache.put(failKey, String(failures), 900);
      return { ok: false, error: 'Nama pengguna atau kata laluan tidak sah.' };
    }
    cache.remove('authfail:' + challenge.username);
    return { ok: true, user: publicAccount_(account), token: issueAuthSession_(account) };
  }
  if (action === 'authValidate') {
    var token = String(body.token || '');
    var session = CacheService.getScriptCache().get('session:' + token);
    if (!session) return { ok: false, error: 'Sesi tamat. Log masuk semula.' };
    var u = JSON.parse(session);
    var current = findAccount_(u.username);
    if (!current || !current.active) return { ok: false, error: 'Akaun tidak aktif.' };
    var updated = publicAccount_(current);
    CacheService.getScriptCache().put('session:' + token, JSON.stringify(updated), AUTH_SESSION_SECONDS);
    return { ok: true, user: updated };
  }
  return null;
}

function hexBytes_(hex) {
  var bytes = [];
  for (var i = 0; i < hex.length; i += 2) {
    var b = parseInt(hex.substr(i, 2), 16);
    bytes.push(b > 127 ? b - 256 : b);
  }
  return bytes;
}

function constantTimeEqual_(a, b) {
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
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
    var authResponse = authPost_(body);
    if (authResponse) return out_(authResponse);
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

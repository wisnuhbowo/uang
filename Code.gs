/**
 * Aplikasi Pencatatan Uang — Backend API (Google Apps Script)
 * Versi ini melayani DATA sebagai JSON, supaya bisa dipanggil oleh PWA/APK
 * yang di-hosting terpisah (mis. GitHub Pages). Data tetap di Google Sheet.
 *
 * Cara pakai: lihat "Panduan-PWA-dan-APK.md".
 *
 * Endpoint:
 *   GET  ?action=list                      -> { ok:true, data:[...] }
 *   POST { action:'add',    t:{...} }      -> { ok:true, id:'TX...' }
 *   POST { action:'update', id:'TX..', t } -> { ok:true }
 *   POST { action:'delete', id:'TX..' }    -> { ok:true }
 *
 * Catatan: tulis (POST) dikirim sebagai text/plain berisi JSON, supaya
 * browser tidak melakukan "preflight" CORS yang tidak didukung Apps Script.
 */

const SHEET_NAME = 'Transaksi';
const HEADERS = ['ID', 'Tanggal', 'Jenis', 'Kategori', 'Dompet', 'Nominal', 'Catatan', 'Dibuat', 'Diubah'];

/* ====== Endpoint ====== */

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'list';
  try {
    if (action === 'list') {
      return json_({ ok: true, data: getTransactions_() });
    }
    return json_({ ok: false, error: 'Aksi tidak dikenal: ' + action });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action;
    if (action === 'add') {
      return json_({ ok: true, id: addTransaction_(body.t) });
    }
    if (action === 'update') {
      return json_({ ok: updateTransaction_(body.id, body.t) });
    }
    if (action === 'delete') {
      return json_({ ok: deleteTransaction_(body.id) });
    }
    return json_({ ok: false, error: 'Aksi tidak dikenal: ' + action });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/* ====== Util ====== */

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  // Migrasi: pastikan kolom 'Diubah' ada untuk sheet lama
  if (sh.getLastColumn() < HEADERS.length) {
    sh.getRange(1, HEADERS.length).setValue(HEADERS[HEADERS.length - 1]);
  }
  return sh;
}

/** Ubah nilai (Date/teks/angka) menjadi epoch milidetik; cadangan dari id 'TX<epoch>'. */
function toEpoch_(v, id) {
  if (v instanceof Date) return v.getTime();
  if (typeof v === 'number' && v) return v;
  if (v) {
    var t = new Date(v).getTime();
    if (!isNaN(t)) return t;
  }
  var m = String(id).match(/TX(\d+)/);
  return m ? Number(m[1]) : 0;
}

/** Ubah nilai tanggal (Date atau teks) menjadi 'yyyy-MM-dd'. */
function formatDate_(d) {
  if (d instanceof Date) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(d || '');
}

/* ====== Operasi data ====== */

function getTransactions_() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  return values
    .map(function (r) {
      var id = String(r[0]);
      var dibuat = toEpoch_(r[7], id);
      var diubah = (r.length > 8 && r[8] !== '' && r[8] != null) ? toEpoch_(r[8], id) : dibuat;
      return {
        id: id,
        tanggal: formatDate_(r[1]),
        jenis: String(r[2]),
        kategori: String(r[3]),
        dompet: String(r[4]),
        nominal: Number(r[5]) || 0,
        catatan: String(r[6] || ''),
        dibuat: dibuat,
        diubah: diubah
      };
    })
    .filter(function (t) { return t.id; });
}

function addTransaction_(t) {
  const sh = getSheet_();
  const now = new Date();
  const id = 'TX' + now.getTime();
  sh.appendRow([
    id,
    String(t.tanggal),
    String(t.jenis),
    String(t.kategori),
    String(t.dompet),
    Number(t.nominal) || 0,
    String(t.catatan || ''),
    now,   // Dibuat
    now    // Diubah
  ]);
  return id;
}

function updateTransaction_(id, t) {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return false;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      const row = i + 2;
      // Kolom: 2=Tanggal,3=Jenis,4=Kategori,5=Dompet,6=Nominal,7=Catatan
      sh.getRange(row, 2, 1, 6).setValues([[
        String(t.tanggal), String(t.jenis), String(t.kategori),
        String(t.dompet), Number(t.nominal) || 0, String(t.catatan || '')
      ]]);
      sh.getRange(row, 9).setValue(new Date()); // Diubah
      return true;
    }
  }
  return false;
}

function deleteTransaction_(id) {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return false;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      sh.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

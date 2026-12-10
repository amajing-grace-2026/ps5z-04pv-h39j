/**
 * Server database online untuk "Laporan Visit Harian".
 * Laporan disimpan di sheet "Visit" pada Google Sheet tempat script ini dipasang,
 * supaya HP dan laptop melihat data yang sama.
 *
 * Cara pasang (sekali saja):
 *  1. Buat Google Sheet baru (mis. "Database Visit Harian").
 *  2. Menu Ekstensi → Apps Script. Hapus isi Code.gs, tempel seluruh file ini.
 *  3. Ganti KUNCI di bawah dengan kunci rahasia (tombol "Buat kunci acak" di aplikasi).
 *  4. Simpan → Terapkan (Deploy) → Deployment baru → jenis "Aplikasi web":
 *       Jalankan sebagai: Saya   ·   Yang memiliki akses: Siapa saja
 *     Izinkan akses saat diminta, lalu salin URL yang berakhiran /exec.
 *  5. Di aplikasi: Pengaturan → Database online → tempel URL + kunci → Simpan & sinkron.
 *
 * Kalau Code.gs diubah lagi: Terapkan → Kelola deployment → edit (ikon pensil) →
 * Versi: Versi baru → Terapkan. URL tetap sama.
 */
var KUNCI = 'GANTI-DENGAN-KUNCI-RAHASIA';
var SHEET = 'Visit';
var HEAD = ['id', 'Tanggal', 'Kode toko', 'Nama toko', 'Grade', 'Diubah (ms)', 'Dihapus', 'Data lengkap (jangan diedit)'];

function doGet() {
  return ContentService.createTextOutput('Server Laporan Visit Harian aktif. Buka aplikasinya untuk sinkron.');
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (KUNCI.indexOf('GANTI-') === 0) throw new Error('KUNCI di Code.gs belum diganti.');
    if (req.key !== KUNCI) throw new Error('Kunci salah.');
    out = sync_(req.push || []);
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.getRange('A:H').setNumberFormat('@');   // simpan apa adanya (tanggal & kode tidak diubah Sheets)
  }
  return s;
}

/* Gabung laporan dari perangkat (yang lebih baru menang), lalu kirim balik semua laporan. */
function sync_(push) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var s = sheet_(), n = s.getLastRow();
    var rows = n > 1 ? s.getRange(2, 1, n - 1, HEAD.length).getValues() : [];
    var idx = {}, changed = false;
    rows.forEach(function (r, i) { idx[r[0]] = i; });
    push.forEach(function (v) {
      if (!v || !v.id) return;
      var upd = Number(v.upd) || 0;
      var row = [String(v.id), v.date || '', v.code || '', v.name || '', v.grade || '', String(upd), v.deleted ? 'ya' : '', JSON.stringify(v)];
      var i = idx[v.id];
      if (i == null) { idx[v.id] = rows.length; rows.push(row); changed = true; }
      else if (upd > Number(rows[i][5])) { rows[i] = row; changed = true; }
    });
    if (changed) s.getRange(2, 1, rows.length, HEAD.length).setNumberFormat('@').setValues(rows);
    var visits = [];
    rows.forEach(function (r) { try { visits.push(JSON.parse(r[7])); } catch (e) {} });
    return { ok: true, visits: visits, at: Date.now() };
  } finally {
    lock.releaseLock();
  }
}

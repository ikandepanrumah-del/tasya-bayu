/**
 * Penyimpan RSVP & Ucapan undangan (Google Sheet + Apps Script). Gratis.
 *
 * CARA PASANG (±5 menit, cukup sekali):
 * 1. Buat Google Sheet baru, beri nama "Ucapan Tasya & Bayu".
 * 2. Menu Ekstensi > Apps Script. Hapus isi Code.gs, tempel seluruh file ini, Simpan.
 * 3. Klik Terapkan (Deploy) > Deployment baru > pilih jenis "Aplikasi web".
 *    - Jalankan sebagai: Saya
 *    - Yang memiliki akses: Siapa saja
 *    Klik Terapkan, izinkan akses, lalu salin URL yang berakhiran /exec.
 * 4. Tempel URL itu ke DATA.sheetURL di index.html.
 *
 * Semua RSVP dan ucapan masuk ke sheet "Ucapan" dan bisa dibuka/diunduh kapan saja.
 */
const SHEET = 'Ucapan';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['Waktu', 'Nama', 'Kehadiran', 'Jumlah', 'Ucapan']);
  }
  return sh;
}

// Daftar ucapan (terbaru di atas)
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const list = rows.reverse().map(r => ({
    waktu: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    nama: String(r[1]), hadir: String(r[2]), jumlah: String(r[3]), ucapan: String(r[4])
  }));
  return ContentService.createTextOutput(JSON.stringify(list)).setMimeType(ContentService.MimeType.JSON);
}

// Simpan satu RSVP/ucapan. Input dibatasi panjangnya agar sheet tetap rapi.
function doPost(e) {
  const d = JSON.parse(e.postData.contents || '{}');
  const clean = (v, n) => String(v || '').replace(/^[=+\-@]/, "'").trim().slice(0, n); // cegah formula injection
  const nama = clean(d.nama, 60), ucapan = clean(d.ucapan, 500);
  const hadir = d.hadir === 'Hadir' ? 'Hadir' : 'Tidak Hadir';
  const jumlah = Math.min(Math.max(parseInt(d.jumlah, 10) || 1, 1), 10);
  if (nama.length < 2 || ucapan.length < 2) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false })).setMimeType(ContentService.MimeType.JSON);
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { sheet_().appendRow([new Date(), nama, hadir, jumlah, ucapan]); } finally { lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}

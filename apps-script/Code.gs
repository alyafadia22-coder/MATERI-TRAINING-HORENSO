/**
 * HORensO - Penyimpanan nilai training ke Google Sheets
 * Pasang script ini pada Google Apps Script yang terikat ke spreadsheet.
 *
 * Sebelum deploy:
 * 1. Buka Project Settings > Script Properties.
 * 2. Tambahkan ADMIN_KEY dengan nilai rahasia pilihan Anda.
 * 3. Deploy sebagai Web app, Execute as: Me, Who has access: Anyone.
 */
const SHEET_NAME = 'Rekap Nilai';

function setupSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Waktu Terkirim', 'Nama Karyawan', 'ID Karyawan', 'Divisi/Bagian', 'Jenis Tes', 'Nilai', 'Jawaban Benar', 'Jumlah Soal']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const type = String(data.type || '').toLowerCase();
    const name = String(data.name || '').trim();
    const employeeId = String(data.pid || '').trim();
    const team = String(data.team || '').trim();
    const score = Number(data.score);
    const correct = Number(data.correct);
    const total = Number(data.total);
    if (!['pre', 'post'].includes(type)) throw new Error('Jenis tes tidak valid.');
    if (!name || !employeeId) throw new Error('Nama dan ID karyawan wajib diisi.');
    if (![score, correct, total].every(Number.isFinite) || score < 0 || score > 100 || total !== 10 || correct < 0 || correct > total) {
      throw new Error('Nilai tes tidak valid.');
    }
    const sh = setupSheet_();
    sh.appendRow([new Date(), name, employeeId, team, type === 'pre' ? 'Tes Awal' : 'Tes Akhir', score, correct, total]);
    return json_({ ok: true, message: 'Nilai berhasil dikirim.' });
  } catch (err) {
    return json_({ ok: false, message: err.message || 'Gagal menyimpan nilai.' });
  }
}

function doGet(e) {
  try {
    const key = (e && e.parameter && e.parameter.key) || '';
    const expected = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
    if (!expected || key !== expected) return json_({ ok: false, message: 'Akses admin tidak diizinkan.' });
    const sh = setupSheet_();
    const values = sh.getDataRange().getValues();
    const rows = values.slice(1).map(r => ({
      timestamp: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      name: String(r[1]), pid: String(r[2]), team: String(r[3]),
      type: String(r[4]), score: Number(r[5]), correct: Number(r[6]), total: Number(r[7])
    }));
    const payload = JSON.stringify({ ok: true, rows: rows });
    const callback = String((e && e.parameter && e.parameter.callback) || '');
    if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) return ContentService.createTextOutput(callback + '(' + payload + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
    return json_({ ok: true, rows: rows });
  } catch (err) {
    return json_({ ok: false, message: err.message || 'Gagal membaca rekap.' });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// DAILY CEKLIS INVICTA - penghubung Google Sheets
// Ganti TOKEN dengan kata rahasia buatanmu sendiri, lalu samakan di pengaturan aplikasi.
const TOKEN = 'GANTI_DENGAN_TOKEN_RAHASIA';

function doGet(e) {
  if (e.parameter.token !== TOKEN) return out({ error: 'Token salah' });
  const s = sh('State');
  const n = s.getLastRow();
  const raw = n ? s.getRange(1, 1, n, 1).getValues().map(r => r[0]).join('') : '';
  return out({ data: raw ? JSON.parse(raw) : null });
}

function doPost(e) {
  const b = JSON.parse(e.postData.contents);
  if (b.token !== TOKEN) return out({ error: 'Token salah' });
  // Sheet "State": data mentah aplikasi, dipotong per 40.000 karakter
  const parts = JSON.stringify(b.state).match(/[\s\S]{1,40000}/g) || [];
  const s = sh('State');
  s.clear();
  if (parts.length) s.getRange(1, 1, parts.length, 1).setValues(parts.map(p => [p]));
  // Sheet "Log": rekap yang enak dibaca manusia
  const l = sh('Log');
  l.clear();
  l.getRange(1, 1, 1, 7).setValues([['Tanggal', 'Jam', 'Tugas', 'Kategori', 'Prioritas', 'Selesai', 'Catatan']]);
  if (b.rows && b.rows.length) l.getRange(2, 1, b.rows.length, 7).setValues(b.rows);
  return out({ ok: true });
}

function sh(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

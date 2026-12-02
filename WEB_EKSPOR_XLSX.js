/* ======================================================
   WEB_EKSPOR_XLSX.js   (dipakai web SL & web SANFELO, isi file sama)
   ------------------------------------------------------
   Unduh nota sebagai file Excel (.xlsx), dipakai untuk PO Keluar.
   Sheet nota yang SUDAH terisi (file cetak / file kerja web) disalin ke spreadsheet sementara,
   rumus diganti nilai (rumus yang merujuk sheet lain akan rusak di file baru), baris & kolom di luar
   nota dibuang, lalu diekspor sebagai .xlsx. Spreadsheet sementara langsung dibuang ke sampah Drive.
   Data asli tidak disentuh sama sekali.
   ====================================================== */

function webEksporXlsx_(ss, sh, barisAkhir, kolomAkhir, namaFile) {
  sh.getRange(1, 1, barisAkhir, kolomAkhir).setBackground('#ffffff'); // sama dengan sebelum export PDF
  SpreadsheetApp.flush();
  const nama = (WEB_LATIHAN_ ? 'LATIHAN - ' : '') + namaFile.replace(/[\\\/:*?"<>|]/g, '').trim() + '.xlsx';
  const tmp = SpreadsheetApp.create('SEMENTARA - ' + nama);
  try {
    try { tmp.setSpreadsheetTimeZone(ss.getSpreadsheetTimeZone()); } catch (err) { /* biarkan bawaan */ }
    try { tmp.setSpreadsheetLocale(ss.getSpreadsheetLocale()); } catch (err) { /* biarkan bawaan */ }
    const salin = sh.copyTo(tmp);
    tmp.getSheets().forEach(function (s) { if (s.getSheetId() !== salin.getSheetId()) tmp.deleteSheet(s); });
    salin.setName(String(sh.getName()).replace(/_/g, ' '));

    // rumus -> nilai yang tampil di nota
    const area = sh.getRange(1, 1, barisAkhir, kolomAkhir);
    const rumus = area.getFormulas(), nilai = area.getValues();
    const bukanNilai = function (v) { return v !== null && typeof v === 'object' && !(v instanceof Date); }; // mis. gambar di sel
    for (let i = 0; i < rumus.length; i++) {
      if (!rumus[i].some(function (f) { return f; })) continue;
      if (nilai[i].some(bukanNilai)) {
        for (let j = 0; j < rumus[i].length; j++) {
          if (rumus[i][j] && !bukanNilai(nilai[i][j])) salin.getRange(i + 1, j + 1).setValue(nilai[i][j]);
        }
      } else {
        salin.getRange(i + 1, 1, 1, kolomAkhir).setValues([nilai[i]]);
      }
    }
    // hanya area nota
    const maxB = salin.getMaxRows(), maxK = salin.getMaxColumns();
    if (maxB > barisAkhir) salin.deleteRows(barisAkhir + 1, maxB - barisAkhir);
    if (maxK > kolomAkhir) salin.deleteColumns(kolomAkhir + 1, maxK - kolomAkhir);
    SpreadsheetApp.flush();

    const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
    const resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('Export Excel gagal (HTTP ' + resp.getResponseCode() + ').');
    // tidak disimpan ke Drive: isi file dikirim ke browser lalu diunduh ke komputer
    return { nama: nama, pdf: Utilities.base64Encode(resp.getBlob().getBytes()) };
  } finally {
    try { DriveApp.getFileById(tmp.getId()).setTrashed(true); } catch (err) { Logger.log('File Excel sementara gagal dibuang: ' + err); }
  }
}

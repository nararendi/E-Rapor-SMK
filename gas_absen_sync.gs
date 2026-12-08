/**
 * Google Apps Script Backend - Sinkronisasi Data Siswa, Rombel & Absensi (S/I/A)
 * untuk e-Rapor SMK <-> https://absen-smkassalaam-ijpl.vercel.app/
 *
 * Cara Setup & Deploy:
 * 1. Buka Google Sheets aplikasi absensi -> Extensions -> Apps Script.
 * 2. Tempel kode ini, lalu simpan (Ctrl+S).
 * 3. Jalankan fungsi `initialSetup` SEKALI di editor Apps Script (pilih `initialSetup` -> Run)
 *    atau refresh Spreadsheet lalu klik menu "e-Rapor Sync" -> "Buat / Cek Sheet Awal"
 *    untuk membuat sheet `Data_Siswa`, `Data_Rombel`, dan `Rekap_Absensi` otomatis.
 * 4. Deploy -> New deployment -> Web app (Execute as: Me, Who has access: Anyone).
 * 5. Salin URL Web App (`https://script.google.com/macros/s/.../exec`) lalu tempel
 *    pada menu Data Master & Siswa di e-Rapor SMK dan klik "Tarik / Sinkron Data".
 */

const RAPOR_SYNC_CONFIG = {
  SHEET_SISWA: 'Data_Siswa',     // Kolom: NISN, NIPD, Nama Lengkap, JK, Kelas
  SHEET_ROMBEL: 'Data_Rombel',   // Kolom: ID, Nama Rombel, Tingkat, Fase, Jurusan, Wali Kelas
  SHEET_ABSENSI: 'Rekap_Absensi' // Kolom: NISN, Nama Lengkap, Sakit, Izin, Alpa
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('e-Rapor Sync')
    .addItem('Buat / Cek Sheet Awal', 'initialSetup')
    .addToUi();
}

function initialSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ensureSheetWithHeaders(ss, RAPOR_SYNC_CONFIG.SHEET_SISWA, [
    'NISN', 'NIPD', 'Nama Lengkap', 'JK', 'Kelas'
  ], '#065f46');

  ensureSheetWithHeaders(ss, RAPOR_SYNC_CONFIG.SHEET_ROMBEL, [
    'ID', 'Nama Rombel', 'Tingkat', 'Fase', 'Jurusan', 'Wali Kelas'
  ], '#0f766e');

  ensureSheetWithHeaders(ss, RAPOR_SYNC_CONFIG.SHEET_ABSENSI, [
    'NISN', 'Nama Lengkap', 'Sakit', 'Izin', 'Alpa'
  ], '#1e293b');

  return {
    status: 'success',
    message: 'Sheet Data_Siswa, Data_Rombel, dan Rekap_Absensi siap digunakan!'
  };
}

function ensureSheetWithHeaders(ss, sheetName, headers, headerColor) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    const range = sheet.getRange(1, 1, 1, headers.length);
    range.setBackground(headerColor || '#065f46')
         .setFontColor('#ffffff')
         .setFontWeight('bold')
         .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    for (let i = 1; i <= headers.length; i++) {
      sheet.setColumnWidth(i, 180);
    }
  }
  return sheet;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || 'getRaporSync';

    if (action === 'getRaporSync' || action === 'getAll') {
      return jsonOutput(getRaporSyncData());
    }

    return jsonOutput({ status: 'error', message: 'Action tidak dikenal: ' + action });
  } catch (err) {
    return jsonOutput({ status: 'error', message: err.toString() });
  }
}

function getRaporSyncData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (
    !ss.getSheetByName(RAPOR_SYNC_CONFIG.SHEET_SISWA) ||
    !ss.getSheetByName(RAPOR_SYNC_CONFIG.SHEET_ROMBEL) ||
    !ss.getSheetByName(RAPOR_SYNC_CONFIG.SHEET_ABSENSI)
  ) {
    initialSetup();
  }

  const siswa = readSheetRows(ss.getSheetByName(RAPOR_SYNC_CONFIG.SHEET_SISWA)).map((r) => ({
    nisn: String(r.nisn || r.NISN || '').replace(/^'/, '').trim(),
    nipd: String(r.nipd || r.nis || r.NIPD || r.NIS || '-').replace(/^'/, '').trim(),
    nama: String(r.nama || r.nama_lengkap || r['Nama Lengkap'] || '').trim(),
    jk: String(r.jk || r.jenis_kelamin || r['L/P'] || 'L').trim().toUpperCase(),
    kelas: String(r.kelas || r.rombel || r.Rombel || '').trim(),
  })).filter((s) => s.nisn && s.nama);

  const rombels = readSheetRows(ss.getSheetByName(RAPOR_SYNC_CONFIG.SHEET_ROMBEL)).map((r, idx) => ({
    id: String(r.id || 'R' + String(idx + 1).padStart(2, '0')),
    nama: String(r.nama || r.kelas || r.rombel || r['Nama Rombel'] || '').trim(),
    tingkat: String(r.tingkat || r.Tingkat || '').trim(),
    fase: String(r.fase || r.Fase || '').trim(),
    jurusan: String(r.jurusan || r.kompetensi || r.Jurusan || '-').trim(),
    walas: String(r.walas || r.wali_kelas || r['Wali Kelas'] || '-').trim(),
  })).filter((r) => r.nama);

  const absensi = readSheetRows(ss.getSheetByName(RAPOR_SYNC_CONFIG.SHEET_ABSENSI)).map((r) => ({
    nisn: String(r.nisn || r.NISN || '').replace(/^'/, '').trim(),
    sakit: Number(r.sakit || r.Sakit || r.S || 0) || 0,
    izin: Number(r.izin || r.Izin || r.I || 0) || 0,
    alpa: Number(r.alpa || r.alpha || r.Alpa || r.A || 0) || 0,
  })).filter((a) => a.nisn);

  return {
    status: 'success',
    source: 'https://absen-smkassalaam-ijpl.vercel.app/',
    siswa: siswa,
    rombels: rombels,
    absensi: absensi,
  };
}

function readSheetRows(sheet) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map((h) => String(h).trim());
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const key = headers[c];
      if (key) obj[key] = values[i][c];
    }
    rows.push(obj);
  }
  return rows;
}

function jsonOutput(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

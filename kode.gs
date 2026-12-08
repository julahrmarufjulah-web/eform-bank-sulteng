const SHEET_APPLICATIONS = 'Pengajuan_Kredit';
const SHEET_USERS = 'User_Petugas';
const SHEET_TEMPLATES = 'Template_Formulir';

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'ping';
    if (action === 'getApplications') {
      return jsonResponse({ ok: true, applications: readApplicationsSheet() });
    }
    if (action === 'getTemplates') {
      return jsonResponse({ ok: true, templates: readTemplatesSheet() });
    }
    return jsonResponse({ ok: true, message: 'E-Form Bank Sulteng Cabang Buol GAS aktif' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.parameter && e.parameter.data) || (e && e.postData && e.postData.contents) || '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';

    if (action === 'upsertApplication' && body.record) {
      upsertApplicationRow(body.record);
      return jsonResponse({ ok: true, id: body.record.id });
    }
    if (action === 'updateVerification' && body.id) {
      updateVerificationRow(body);
      return jsonResponse({ ok: true, id: body.id });
    }
    if (action === 'deleteApplication' && body.id) {
      deleteApplicationRow(body.id);
      return jsonResponse({ ok: true, id: body.id });
    }
    if (action === 'syncUsers' && Array.isArray(body.users)) {
      syncUsersSheet(body.users);
      return jsonResponse({ ok: true, count: body.users.length });
    }
    if (action === 'syncTemplates' && Array.isArray(body.templates)) {
      syncFormTemplatesSheet(body.templates);
      return jsonResponse({ ok: true, count: body.templates.length });
    }

    return jsonResponse({ ok: false, error: 'Aksi tidak dikenal: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function getSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  const sheetId = props.getProperty('SPREADSHEET_ID');
  if (sheetId) {
    return SpreadsheetApp.openById(sheetId);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('SPREADSHEET_ID belum diatur di Script Properties.');
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0 && headers && headers.length > 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readApplicationsSheet() {
  const ss = getSpreadsheet();
  const headers = ['id', 'tanggal_pengajuan', 'nama_lengkap', 'nik', 'nip', 'nama_instansi', 'jumlah_kredit', 'jangka_waktu', 'status_verifikasi', 'catatan_petugas', 'payload_json', 'files_json', 'internal_json', 'updated_at'];
  const sheet = ensureSheet(ss, SHEET_APPLICATIONS, headers);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return rows.map(r => ({
    id: String(r[0] || ''),
    tanggalPengajuan: String(r[1] || ''),
    statusVerifikasi: String(r[8] || 'Menunggu Verifikasi'),
    catatanPetugas: String(r[9] || ''),
    data: safeJsonParse(r[10], {}),
    files: safeJsonParse(r[11], {}),
    internalBank: safeJsonParse(r[12], {})
  })).filter(item => item.id);
}

function upsertApplicationRow(rec) {
  const ss = getSpreadsheet();
  const headers = ['id', 'tanggal_pengajuan', 'nama_lengkap', 'nik', 'nip', 'nama_instansi', 'jumlah_kredit', 'jangka_waktu', 'status_verifikasi', 'catatan_petugas', 'payload_json', 'files_json', 'internal_json', 'updated_at'];
  const sheet = ensureSheet(ss, SHEET_APPLICATIONS, headers);
  const d = rec.data || {};
  const rowValues = [
    String(rec.id || ''),
    String(rec.tanggalPengajuan || ''),
    String(d.namaLengkap || ''),
    String(d.nik || ''),
    String(d.nip || ''),
    String(d.namaInstansi || ''),
    Number(d.jumlahKredit || 0),
    String(d.jangkaWaktu || ''),
    String(rec.statusVerifikasi || 'Menunggu Verifikasi'),
    String(rec.catatanPetugas || ''),
    JSON.stringify(d),
    JSON.stringify(rec.files || {}),
    JSON.stringify(rec.internalBank || {}),
    new Date().toISOString()
  ];

  const foundRow = findRowById(sheet, rec.id);
  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
}

function updateVerificationRow(body) {
  const ss = getSpreadsheet();
  const headers = ['id', 'tanggal_pengajuan', 'nama_lengkap', 'nik', 'nip', 'nama_instansi', 'jumlah_kredit', 'jangka_waktu', 'status_verifikasi', 'catatan_petugas', 'payload_json', 'files_json', 'internal_json', 'updated_at'];
  const sheet = ensureSheet(ss, SHEET_APPLICATIONS, headers);
  const rowIdx = findRowById(sheet, body.id);
  if (rowIdx < 2) return;

  if (typeof body.statusVerifikasi === 'string') {
    sheet.getRange(rowIdx, 9).setValue(body.statusVerifikasi);
  }
  if (typeof body.catatanPetugas === 'string') {
    sheet.getRange(rowIdx, 10).setValue(body.catatanPetugas);
  }
  if (body.files) {
    sheet.getRange(rowIdx, 12).setValue(JSON.stringify(body.files));
  }
  if (body.internalBank) {
    sheet.getRange(rowIdx, 13).setValue(JSON.stringify(body.internalBank));
  }
  sheet.getRange(rowIdx, 14).setValue(new Date().toISOString());
}

function deleteApplicationRow(id) {
  const ss = getSpreadsheet();
  const headers = ['id', 'tanggal_pengajuan', 'nama_lengkap', 'nik', 'nip', 'nama_instansi', 'jumlah_kredit', 'jangka_waktu', 'status_verifikasi', 'catatan_petugas', 'payload_json', 'files_json', 'internal_json', 'updated_at'];
  const sheet = ensureSheet(ss, SHEET_APPLICATIONS, headers);
  const rowIdx = findRowById(sheet, id);
  if (rowIdx >= 2) {
    sheet.deleteRow(rowIdx);
  }
}

function syncUsersSheet(users) {
  const ss = getSpreadsheet();
  const headers = ['id', 'name', 'username', 'pin', 'role'];
  const sheet = ensureSheet(ss, SHEET_USERS, headers);
  sheet.clear();
  sheet.appendRow(headers);
  sheet.setFrozenRows(1);
  if (users.length > 0) {
    const rows = users.map(u => [
      String(u.id || ''),
      String(u.name || ''),
      String(u.username || ''),
      String(u.pin || ''),
      String(u.role || 'Petugas Kredit')
    ]);
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
}

function readTemplatesSheet() {
  const ss = getSpreadsheet();
  const headers = ['id', 'judul', 'keterangan', 'file_name', 'file_size_kb', 'url', 'uploaded_by', 'uploaded_at'];
  const sheet = ensureSheet(ss, SHEET_TEMPLATES, headers);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return rows.map(r => ({
    id: String(r[0] || ''),
    judul: String(r[1] || ''),
    keterangan: String(r[2] || ''),
    fileName: String(r[3] || ''),
    fileSizeKb: Number(r[4] || 0),
    url: String(r[5] || ''),
    uploadedBy: String(r[6] || ''),
    uploadedAt: String(r[7] || '')
  })).filter(t => t.id && t.url);
}

function syncFormTemplatesSheet(list) {
  const ss = getSpreadsheet();
  const headers = ['id', 'judul', 'keterangan', 'file_name', 'file_size_kb', 'url', 'uploaded_by', 'uploaded_at'];
  const sheet = ensureSheet(ss, SHEET_TEMPLATES, headers);
  sheet.clear();
  sheet.appendRow(headers);
  sheet.setFrozenRows(1);

  if (Array.isArray(list) && list.length > 0) {
    const rows = list.map(t => [
      String(t.id || ''),
      String(t.judul || ''),
      String(t.keterangan || ''),
      String(t.fileName || ''),
      Number(t.fileSizeKb || 0),
      String(t.url || ''),
      String(t.uploadedBy || ''),
      String(t.uploadedAt || '')
    ]);
    sheet.getRange(2, 1, rows.length, 8).setValues(rows);
  }
  return list;
}

function findRowById(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      return i + 2;
    }
  }
  return -1;
}

function safeJsonParse(str, fallback) {
  if (!str) return fallback;
  if (typeof str === 'object') return str;
  try {
    return JSON.parse(str);
  } catch (e) {
    return fallback;
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

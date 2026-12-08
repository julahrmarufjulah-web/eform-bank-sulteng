/**
 * ============================================================================
 * E-FORM PENGAJUAN KREDIT - PT. BANK SULTENG CABANG BUOL
 * File: Kode.gs (Google Apps Script)
 * ============================================================================
 * Cara Deploy:
 * 1. Buka Google Sheet -> Extensions -> Apps Script.
 * 2. Tempel seluruh kode ini ke Kode.gs lalu simpan.
 * 3. Jalankan fungsi `setupSheets()` sekali untuk membuat sheet otomatis.
 * 4. Klik Deploy -> New deployment -> Type: Web app.
 * 5. Execute as: Me | Who has access: Anyone -> Deploy & salin Web App URL.
 * ============================================================================
 */

const SHEET_APPS = 'Pengajuan_Kredit';
const SHEET_USERS = 'User_Petugas';

function getSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    return SpreadsheetApp.openById(savedId);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    props.setProperty('SPREADSHEET_ID', active.getId());
    return active;
  }
  const created = SpreadsheetApp.create('E-Form Kredit Bank Sulteng Cabang Buol');
  props.setProperty('SPREADSHEET_ID', created.getId());
  return created;
}

function setupSheets() {
  const ss = getSpreadsheet();

  let appSheet = ss.getSheetByName(SHEET_APPS);
  if (!appSheet) {
    appSheet = ss.insertSheet(SHEET_APPS);
  }

  const appHeaders = [
    'id',
    'tanggal_pengajuan',
    'nama_lengkap',
    'nik',
    'nip',
    'nama_instansi',
    'jumlah_kredit',
    'jangka_waktu',
    'status_verifikasi',
    'catatan_petugas',
    'payload_json',
    'files_json',
    'internal_bank_json',
    'updated_at'
  ];

  if (appSheet.getLastRow() === 0) {
    appSheet.appendRow(appHeaders);
    appSheet.setFrozenRows(1);
  }

  let userSheet = ss.getSheetByName(SHEET_USERS);
  if (!userSheet) {
    userSheet = ss.insertSheet(SHEET_USERS);
  }

  const userHeaders = ['id', 'name', 'username', 'pin', 'role', 'updated_at'];
  if (userSheet.getLastRow() === 0) {
    userSheet.appendRow(userHeaders);
    userSheet.appendRow([
      'usr_admin',
      'Administrator Kredit',
      'admin',
      '1234',
      'Admin Utama',
      new Date().toISOString()
    ]);
    userSheet.setFrozenRows(1);
  }

  return {
    ok: true,
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl()
  };
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseIncomingData(e) {
  if (!e) return {};
  if (e.parameter && e.parameter.data) {
    return JSON.parse(e.parameter.data);
  }
  if (e.postData && e.postData.contents) {
    const raw = e.postData.contents.trim();
    if (raw.startsWith('{') || raw.startsWith('[')) {
      return JSON.parse(raw);
    }
    if (e.parameter) {
      return e.parameter;
    }
  }
  return e.parameter || {};
}

function doGet(e) {
  try {
    setupSheets();
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'listApplications';

    if (action === 'ping') {
      return jsonResponse({ ok: true, message: 'Bank Sulteng Cabang Buol GAS aktif', timestamp: new Date().toISOString() });
    }

    if (action === 'listUsers') {
      return jsonResponse({ ok: true, users: getAllUsers() });
    }

    return jsonResponse({ ok: true, applications: getAllApplications() });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    setupSheets();
    const body = parseIncomingData(e);
    const action = body.action || 'upsertApplication';

    if (action === 'upsertApplication') {
      const saved = upsertApplication(body.record || body);
      return jsonResponse({ ok: true, record: saved });
    }

    if (action === 'updateVerification') {
      const updated = updateVerification(body);
      return jsonResponse({ ok: true, record: updated });
    }

    if (action === 'deleteApplication') {
      const deleted = deleteApplicationById(body.id);
      return jsonResponse({ ok: true, deleted });
    }

    if (action === 'syncUsers') {
      const users = syncStaffUsers(body.users || []);
      return jsonResponse({ ok: true, users });
    }

    return jsonResponse({ ok: false, error: 'Aksi tidak dikenali: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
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

function getAllApplications() {
  const sheet = getSpreadsheet().getSheetByName(SHEET_APPS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const rows = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
  const list = rows
    .filter(r => r[0])
    .map(r => {
      const dataObj = safeJsonParse(r[10], {});
      const filesObj = safeJsonParse(r[11], {});
      const internalObj = safeJsonParse(r[12], {});
      return {
        id: String(r[0]),
        tanggalPengajuan: String(r[1] || ''),
        statusVerifikasi: String(r[8] || 'Menunggu Verifikasi'),
        catatanPetugas: String(r[9] || ''),
        data: Object.assign({
          namaLengkap: String(r[2] || ''),
          nik: String(r[3] || ''),
          nip: String(r[4] || ''),
          namaInstansi: String(r[5] || ''),
          jumlahKredit: Number(r[6] || 0),
          jangkaWaktu: String(r[7] || '')
        }, dataObj),
        files: filesObj,
        internalBank: internalObj,
        updatedAt: String(r[13] || '')
      };
    });

  return list.reverse();
}

function upsertApplication(rec) {
  if (!rec || !rec.id) {
    throw new Error('ID permohonan wajib diisi.');
  }

  const sheet = getSpreadsheet().getSheetByName(SHEET_APPS);
  const d = rec.data || {};
  const nowIso = new Date().toISOString();

  const rowValues = [
    String(rec.id),
    String(rec.tanggalPengajuan || new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'long', year: 'numeric' })),
    String(d.namaLengkap || rec.nama_lengkap || ''),
    String(d.nik || rec.nik || ''),
    String(d.nip || rec.nip || ''),
    String(d.namaInstansi || rec.nama_instansi || ''),
    Number(d.jumlahKredit || rec.jumlah_kredit || 0),
    String(d.jangkaWaktu || rec.jangka_waktu || ''),
    String(rec.statusVerifikasi || rec.status_verifikasi || 'Menunggu Verifikasi'),
    String(rec.catatanPetugas || rec.catatan_petugas || ''),
    JSON.stringify(d),
    JSON.stringify(rec.files || {}),
    JSON.stringify(rec.internalBank || rec.internal_bank || {}),
    nowIso
  ];

  const lastRow = sheet.getLastRow();
  let foundRow = -1;
  if (lastRow > 1) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(rec.id)) {
        foundRow = i + 2;
        break;
      }
    }
  }

  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, 14).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  return rec;
}

function updateVerification(payload) {
  const id = String(payload.id || '');
  if (!id) throw new Error('ID permohonan tidak ditemukan.');

  const sheet = getSpreadsheet().getSheetByName(SHEET_APPS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) throw new Error('Data permohonan kosong.');

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === id) {
      const rowNum = i + 2;
      if (payload.statusVerifikasi !== undefined) {
        sheet.getRange(rowNum, 9).setValue(String(payload.statusVerifikasi));
      }
      if (payload.catatanPetugas !== undefined) {
        sheet.getRange(rowNum, 10).setValue(String(payload.catatanPetugas));
      }
      if (payload.files !== undefined) {
        sheet.getRange(rowNum, 12).setValue(JSON.stringify(payload.files));
      }
      if (payload.internalBank !== undefined) {
        sheet.getRange(rowNum, 13).setValue(JSON.stringify(payload.internalBank));
      }
      sheet.getRange(rowNum, 14).setValue(new Date().toISOString());
      return { id, statusVerifikasi: payload.statusVerifikasi };
    }
  }

  throw new Error('Permohonan dengan ID ' + id + ' tidak ditemukan.');
}

function deleteApplicationById(id) {
  const targetId = String(id || '');
  if (!targetId) throw new Error('ID permohonan wajib diisi.');

  const sheet = getSpreadsheet().getSheetByName(SHEET_APPS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false;

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === targetId) {
      sheet.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

function getAllUsers() {
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  return rows
    .filter(r => r[2])
    .map(r => ({
      id: String(r[0]),
      name: String(r[1]),
      username: String(r[2]),
      pin: String(r[3]),
      role: String(r[4] || 'Petugas Kredit')
    }));
}

function syncStaffUsers(usersList) {
  if (!Array.isArray(usersList)) {
    throw new Error('Format daftar user harus array.');
  }
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }

  const nowIso = new Date().toISOString();
  const cleanList = usersList.length > 0
    ? usersList
    : [{ id: 'usr_admin', name: 'Administrator Kredit', username: 'admin', pin: '1234', role: 'Admin Utama' }];

  const values = cleanList.map(u => [
    String(u.id || ('usr_' + Date.now())),
    String(u.name || ''),
    String(u.username || ''),
    String(u.pin || ''),
    String(u.role || 'Petugas Kredit'),
    nowIso
  ]);

  sheet.getRange(2, 1, values.length, 6).setValues(values);
  return cleanList;
}

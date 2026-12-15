// ============================================================================
// GARI SLIK — FULL GOOGLE APPS SCRIPT (Code.gs)
// Spreadsheet Aplikasi : GARI SLIK (DB_MONITORING & Pengaturan)
// Spreadsheet Login    : 1W1-NRQdacfBkkXUjxsO3BK286MDz7HNJD0JDgOegRDs (Sheet 1: ADK, Sheet 'akun_slip_AO': AO)
// Spreadsheet Target   : 1bvz4zzV6Bz--gX2Mfs1m8PbVX7j6XeSB (bisa diganti di UI oleh ADK)
// ============================================================================

const LOGIN_SPREADSHEET_ID = '1W1-NRQdacfBkkXUjxsO3BK286MDz7HNJD0JDgOegRDs';
const AO_USER_SHEET_NAME = 'akun_slip_AO';
const DEFAULT_TARGET_SS_ID = '1bvz4zzV6Bz--gX2Mfs1m8PbVX7j6XeSB';
const DEFAULT_TARGET_GID = 1297661104;
const FOLDER_LAMPIRAN = 'GARI_SLIK_LAMPIRAN_KTP';
const DB_SHEET_NAME = 'DB_MONITORING';
const PROP_SERVER_KEY = 'ARDINAKA_SERVER_KEY';
const PROP_TARGET_SS_ID = 'TARGET_SPREADSHEET_ID';
const PROP_CUSTOM_AOS = 'CUSTOM_AO_LIST';
const PROP_MAX_STORAGE_MB = 'MAX_STORAGE_MB';
const PROP_MAX_STORAGE_INPUT = 'MAX_STORAGE_INPUT';
const PROP_MAX_STORAGE_UNIT = 'MAX_STORAGE_UNIT';

// Daftar model Vision mumpuni untuk rotasi otomatis jika limit/error
const GEMINI_OCR_MODELS = [
  'gemini-3.5-flash-lite',
  'gemini-3.6-flash',
  'gemini-3.8-flash',
  'gemini-3.1-flash-lite',
  'gemini-3.1-pro'
];

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('GARI SLIK — Bank Jatim Cabang Batam')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// 1. AUTENTIKASI LOGIN (SHEET 1: AKUN ADK, SHEET 'akun_slip_AO': AKUN AO)
function loginUser(username, password) {
  const uname = String(username || '').trim();
  const pass = String(password || '').trim();
  if (!uname || !pass) {
    throw new Error('Username dan Password wajib diisi.');
  }

  const loginSs = SpreadsheetApp.openById(LOGIN_SPREADSHEET_ID);

  // Cek Sheet 1 (Master User ADK: Ardan, Fahmi, Dedy, dll.)
  const adkSheet = loginSs.getSheets()[0];
  const adkLast = adkSheet.getLastRow();
  if (adkLast >= 2) {
    const rows = adkSheet.getRange(2, 1, adkLast - 1, 7).getValues();
    for (let i = 0; i < rows.length; i++) {
      const [userId, namaUser, colUsername, colPassword, roleAccess, statusAkun, keterangan] = rows[i];
      if (String(colUsername).trim().toLowerCase() === uname.toLowerCase() && String(colPassword).trim() === pass) {
        if (String(statusAkun).trim().toLowerCase() !== 'aktif') {
          throw new Error('Akun Anda berstatus non-aktif (' + statusAkun + ').');
        }
        return {
          status: 'ok',
          user: {
            userId: String(userId).trim(),
            namaUser: String(namaUser).trim(),
            username: String(colUsername).trim(),
            role: String(roleAccess || 'ADK').trim().toUpperCase(),
            userType: 'ADK',
            keterangan: String(keterangan || '').trim()
          }
        };
      }
    }
  }

  // Cek Sheet 'akun_slip_AO' (Master User AO)
  const aoSheet = getOrCreateAoUserSheet_(loginSs);
  const aoLast = aoSheet.getLastRow();
  if (aoLast >= 2) {
    const aoRows = aoSheet.getRange(2, 1, aoLast - 1, 7).getValues();
    for (let j = 0; j < aoRows.length; j++) {
      const [userId, namaAo, colUsername, colPassword, roleAccess, statusAkun, keterangan] = aoRows[j];
      if (String(colUsername).trim().toLowerCase() === uname.toLowerCase() && String(colPassword).trim() === pass) {
        if (String(statusAkun).trim().toLowerCase() !== 'aktif') {
          throw new Error('Akun AO Anda berstatus non-aktif (' + statusAkun + '). Hubungi ADK.');
        }
        return {
          status: 'ok',
          user: {
            userId: String(userId).trim(),
            namaUser: String(namaAo).trim(),
            username: String(colUsername).trim(),
            role: 'AO',
            userType: 'AO',
            keterangan: String(keterangan || '').trim()
          }
        };
      }
    }
  }

  throw new Error('Username atau Password tidak sesuai.');
}

// 1B. MASTER USER AO (KHUSUS AKUN ADK DI TAB PENGATURAN)
function getOrCreateAoUserSheet_(loginSs) {
  const ss = loginSs || SpreadsheetApp.openById(LOGIN_SPREADSHEET_ID);
  let sheet = ss.getSheetByName(AO_USER_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(AO_USER_SHEET_NAME);
    sheet.getRange(1, 1, 1, 7).setValues([[
      'USER ID', 'NAMA AO', 'USERNAME', 'PASSWORD', 'ROLE', 'STATUS', 'KETERANGAN'
    ]]).setFontWeight('bold').setBackground('#fee2e2');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function listAoUsers() {
  const sheet = getOrCreateAoUserSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const rows = sheet.getRange(2, 1, last - 1, 7).getValues();
  return rows
    .map((r, idx) => ({
      rowIndex: idx + 2,
      userId: String(r[0] || '').trim(),
      namaAo: String(r[1] || '').trim(),
      username: String(r[2] || '').trim(),
      role: String(r[4] || 'AO').trim(),
      status: String(r[5] || 'AKTIF').trim(),
      keterangan: String(r[6] || '').trim()
    }))
    .filter(u => u.username !== '');
}

function createAoUser(payload) {
  const namaAo = String(payload.namaAo || '').trim().toUpperCase();
  const username = String(payload.username || '').trim();
  const password = String(payload.password || '').trim();
  const status = String(payload.status || 'AKTIF').trim().toUpperCase();
  const keterangan = String(payload.keterangan || 'Akun AO').trim();

  if (!namaAo || !username || !password) {
    throw new Error('Nama AO, Username, dan Password wajib diisi.');
  }

  const loginSs = SpreadsheetApp.openById(LOGIN_SPREADSHEET_ID);
  const aoSheet = getOrCreateAoUserSheet_(loginSs);

  // Cek duplikat username di Sheet 1 maupun akun_slip_AO
  const existing = listAoUsers();
  if (existing.some(u => u.username.toLowerCase() === username.toLowerCase())) {
    throw new Error('Username "' + username + '" sudah terdaftar di akun_slip_AO.');
  }

  const adkSheet = loginSs.getSheets()[0];
  const adkLast = adkSheet.getLastRow();
  if (adkLast >= 2) {
    const adkUnames = adkSheet.getRange(2, 3, adkLast - 1, 1).getValues();
    for (let i = 0; i < adkUnames.length; i++) {
      if (String(adkUnames[i][0]).trim().toLowerCase() === username.toLowerCase()) {
        throw new Error('Username "' + username + '" sudah dipakai oleh akun ADK.');
      }
    }
  }

  const userId = 'AO-' + Utilities.formatDate(new Date(), 'GMT+7', 'yyMMddHHmmss');
  aoSheet.appendRow([userId, namaAo, username, password, 'AO', status, keterangan]);
  return listAoUsers();
}

function toggleAoUserStatus(rowIndex, newStatus) {
  const sheet = getOrCreateAoUserSheet_();
  const rIdx = Number(rowIndex);
  if (!rIdx || rIdx < 2) throw new Error('Baris user tidak valid.');
  const st = String(newStatus || 'AKTIF').trim().toUpperCase();
  sheet.getRange(rIdx, 6).setValue(st);
  return listAoUsers();
}

function deleteAoUser(rowIndex) {
  const sheet = getOrCreateAoUserSheet_();
  const rIdx = Number(rowIndex);
  if (!rIdx || rIdx < 2) throw new Error('Baris user tidak valid.');
  sheet.deleteRow(rIdx);
  return listAoUsers();
}

// 2. BOOTSTRAP DATA: GARI SLIK DB + TARGET REGISTER SLIK SHEETS + CUSTOM AO + STORAGE + AO USERS
function getAppBootstrapData(userType) {
  const appSs = getOrCreateGariSlikAppSs_();
  const props = PropertiesService.getScriptProperties();
  const targetSsId = props.getProperty(PROP_TARGET_SS_ID) || DEFAULT_TARGET_SS_ID;
  const hasServerKey = Boolean(props.getProperty(PROP_SERVER_KEY));

  const maxStorageMb = Number(props.getProperty(PROP_MAX_STORAGE_MB) || 0);
  const maxStorageInput = Number(props.getProperty(PROP_MAX_STORAGE_INPUT) || 0);
  const maxStorageUnit = props.getProperty(PROP_MAX_STORAGE_UNIT) || 'MB';

  let customAos = [];
  try {
    customAos = JSON.parse(props.getProperty(PROP_CUSTOM_AOS) || '[]');
    if (!Array.isArray(customAos)) customAos = [];
  } catch (e) {
    customAos = [];
  }

  // Ambil DB_MONITORING (15 kolom)
  const db = getOrCreateDbSheet_(appSs);
  const dbLast = db.getLastRow();
  let dbRecords = [];
  let activeLampiranKb = 0;
  if (dbLast > 1) {
    const allStatusAndSize = db.getRange(2, 10, dbLast - 1, 2).getValues();
    for (let i = 0; i < allStatusAndSize.length; i++) {
      if (String(allStatusAndSize[i][1]).trim() === 'AKTIF') {
        activeLampiranKb += (Number(allStatusAndSize[i][0]) || 0);
      }
    }

    const startRow = Math.max(2, dbLast - 149);
    const vals = db.getRange(startRow, 1, dbLast - startRow + 1, 15).getValues();
    dbRecords = vals.map((r, idx) => ({
      rowIndex: startRow + idx,
      timestamp: String(r[0]),
      operator: String(r[1]),
      sheetName: String(r[2]),
      noRegister: String(r[3]),
      namaAo: String(r[4]),
      nik: String(r[5]).replace(/^'/, ''),
      nama: String(r[6]),
      fileUrl: String(r[7]),
      fileId: String(r[8]),
      sizeKb: Number(r[9]) || 0,
      status: String(r[10]),
      statusSlik: String(r[11] || 'BELUM DISLIK'),
      ketPasangan: String(r[12] || ''),
      targetRow: Number(r[13]) || 0,
      targetSsId: String(r[14] || targetSsId)
    })).reverse();
  }

  // Ambil daftar sheet & baris terbawah dari Spreadsheet Target
  let targetInfo = {
    connected: false,
    targetSsId: targetSsId,
    targetName: '',
    targetUrl: '',
    errorMsg: '',
    sheets: []
  };

  try {
    const targetSs = SpreadsheetApp.openById(targetSsId);
    targetInfo.connected = true;
    targetInfo.targetName = targetSs.getName();
    targetInfo.targetUrl = targetSs.getUrl();
    targetInfo.sheets = targetSs.getSheets().map(s => {
      const lastRowSheet = s.getLastRow();
      let currentLastRow = 3;
      if (lastRowSheet > 3) {
        const colA = s.getRange(4, 1, lastRowSheet - 3, 1).getValues();
        for (let i = colA.length - 1; i >= 0; i--) {
          if (String(colA[i][0]).trim() !== '') {
            currentLastRow = 4 + i;
            break;
          }
        }
      }
      const lastNomor = currentLastRow > 3 ? (Number(s.getRange(currentLastRow, 1).getValue()) || 0) : 0;
      const prevFormula = currentLastRow > 3 ? String(s.getRange(currentLastRow, 2).getFormula() || '') : '';
      const noRegMode = /&\s*F\d+/i.test(prevFormula) ? 'AO_NAMA' : 'AO';
      return {
        name: s.getName(),
        gid: s.getSheetId(),
        lastRow: currentLastRow,
        lastNomor: lastNomor,
        noRegMode: noRegMode
      };
    });
  } catch (err) {
    targetInfo.errorMsg = 'Tidak bisa membuka Spreadsheet Target (' + err.message + ').';
  }

  const usedBytes = DriveApp.getStorageUsed();
  const limitBytes = DriveApp.getStorageLimit();
  const aoUsers = String(userType || '').toUpperCase() === 'ADK' ? listAoUsers() : [];

  return {
    appSsName: appSs.getName(),
    appSsUrl: appSs.getUrl(),
    defaultGid: DEFAULT_TARGET_GID,
    targetInfo: targetInfo,
    dbRecords: dbRecords,
    customAos: customAos,
    aoUsers: aoUsers,
    hasServerKey: hasServerKey,
    storageSettings: {
      maxStorageMb: maxStorageMb,
      maxStorageInput: maxStorageInput,
      maxStorageUnit: maxStorageUnit,
      appUsedMb: Number((activeLampiranKb / 1024).toFixed(2))
    },
    driveQuota: {
      usedMb: Math.round(usedBytes / (1024 * 1024)),
      limitMb: Math.round(limitBytes / (1024 * 1024))
    }
  };
}

// 2B. KELOLA DAFTAR NAMA AO TAMBAHAN PERMANEN
function saveCustomAo(aoName) {
  const clean = String(aoName || '').trim().toUpperCase();
  if (!clean) throw new Error('Nama AO tidak boleh kosong.');
  const props = PropertiesService.getScriptProperties();
  let list = [];
  try {
    list = JSON.parse(props.getProperty(PROP_CUSTOM_AOS) || '[]');
    if (!Array.isArray(list)) list = [];
  } catch (e) {
    list = [];
  }
  if (!list.includes(clean)) {
    list.push(clean);
    props.setProperty(PROP_CUSTOM_AOS, JSON.stringify(list));
  }
  return list;
}

function removeCustomAo(aoName) {
  const clean = String(aoName || '').trim().toUpperCase();
  const props = PropertiesService.getScriptProperties();
  let list = [];
  try {
    list = JSON.parse(props.getProperty(PROP_CUSTOM_AOS) || '[]');
    if (!Array.isArray(list)) list = [];
  } catch (e) {
    list = [];
  }
  list = list.filter(x => x !== clean);
  props.setProperty(PROP_CUSTOM_AOS, JSON.stringify(list));
  return list;
}

// 3. SIMPAN TARGET SPREADSHEET LINK / ID, KUNCI ARDINAKA SERVER & BATAS PENYIMPANAN
function updateAppSettings(targetLinkOrId, serverKey, maxStorageValue, maxStorageUnit) {
  const props = PropertiesService.getScriptProperties();
  if (targetLinkOrId) {
    const raw = String(targetLinkOrId).trim();
    const matchD = raw.match(/\/d\/([a-zA-Z0-9-_]+)/);
    const matchId = raw.match(/[?&]id=([a-zA-Z0-9-_]+)/);
    const cleanId = matchD ? matchD[1] : (matchId ? matchId[1] : raw);

    try {
      SpreadsheetApp.openById(cleanId);
      props.setProperty(PROP_TARGET_SS_ID, cleanId);
    } catch (err) {
      throw new Error('Link/ID Spreadsheet Target tidak valid atau bukan Google Spreadsheet (' + cleanId + ').');
    }
  }
  if (serverKey !== null && serverKey !== undefined) {
    const cleanKey = String(serverKey).trim().replace(/^["']|["']$/g, '');
    if (cleanKey) {
      props.setProperty(PROP_SERVER_KEY, cleanKey);
    }
  }
  if (maxStorageValue !== null && maxStorageValue !== undefined && maxStorageValue !== '') {
    const numVal = Number(maxStorageValue);
    if (isNaN(numVal) || numVal < 0) {
      throw new Error('Batas maksimal penyimpanan harus berupa angka >= 0.');
    }
    const unit = String(maxStorageUnit || 'MB').toUpperCase() === 'GB' ? 'GB' : 'MB';
    const maxMb = numVal === 0 ? 0 : (unit === 'GB' ? Math.round(numVal * 1024) : Math.round(numVal));
    props.setProperty(PROP_MAX_STORAGE_MB, String(maxMb));
    props.setProperty(PROP_MAX_STORAGE_INPUT, String(numVal));
    props.setProperty(PROP_MAX_STORAGE_UNIT, unit);
  }
  return getAppBootstrapData('ADK');
}

// 4. PEMBACAAN KTP VIA ARDINAKA DIGITAL SERVER (ROTASI MULTI-MODEL OTOMATIS)
function scanKtpWithServer(base64Data, mimeType) {
  const apiKey = String(PropertiesService.getScriptProperties().getProperty(PROP_SERVER_KEY) || '')
    .trim()
    .replace(/^["']|["']$/g, '');
  if (!apiKey) {
    throw new Error('Kunci Ardinaka Digital Server belum diatur di tab Pengaturan.');
  }

  const cleanBase64 = String(base64Data || '')
    .replace(/^data:[^;]+;base64,/i, '')
    .replace(/\s+/g, '');
  if (!cleanBase64) {
    throw new Error('Data gambar KTP kosong atau tidak valid.');
  }

  const prompt = `Ekstrak semua KTP Indonesia yang terlihat pada gambar ini (bisa 1 KTP atau 2 KTP sekaligus dalam 1 foto).
PERHATIAN KONDISI FOTO:
- Foto bisa dalam posisi miring atau vertikal/terputar 90 derajat, 180 derajat, atau 270 derajat.
- Foto bisa berupa fotokopi hitam-putih (B/W), berbayang, kontras rendah, atau foto dari layar HP/monitor (bergaris moire).
- Validasi silang 16 digit NIK dengan tanggal lahir & jenis kelamin: pada KTP Indonesia, digit ke-7 sampai ke-12 adalah DDMMYY (untuk PEREMPUAN, DD ditambah 40). Pastikan angka 0/6/8/9/1/7 dibaca akurat sesuai validasi silang tersebut.
- Baca juga field ALAMAT lengkap (Jalan/Perumahan, RT/RW, Kel/Desa, Kecamatan) dan STATUS PERKAWINAN (misal: BELUM KAWIN, KAWIN, CERAI HIDUP, CERAI MATI).

Kembalikan HANYA JSON array valid tanpa markdown, dengan format:
[
  {
    "nik": "16 digit angka saja",
    "nama": "NAMA HURUF KAPITAL",
    "tempatLahir": "KOTA/KABUPATEN HURUF KAPITAL",
    "tglLahir": "DD-MM-YYYY",
    "jenisKelamin": "LAKI-LAKI atau PEREMPUAN",
    "alamat": "ALAMAT LENGKAP HURUF KAPITAL",
    "statusPerkawinan": "BELUM KAWIN / KAWIN / CERAI HIDUP / CERAI MATI",
    "ibuKandung": "",
    "npwp": ""
  }
]`;

  const requestPayload = JSON.stringify({
    contents: [{
      parts: [
        { text: prompt },
        { inlineData: { mimeType: mimeType || 'image/jpeg', data: cleanBase64 } }
      ]
    }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json'
    }
  });

  const errors = [];
  const triedModels = {};

  for (let i = 0; i < GEMINI_OCR_MODELS.length; i++) {
    const model = GEMINI_OCR_MODELS[i];
    triedModels[model] = true;
    const attempt = tryCallGeminiModel_(model, apiKey, requestPayload);
    if (attempt.ok) {
      return { modelUsed: model, items: attempt.items };
    }
    if (attempt.fatalAuth) {
      throw new Error('Ardinaka Digital Server merespons kode ' + attempt.status + ' — ' + attempt.error);
    }
    errors.push(model + ' (' + attempt.status + '): ' + attempt.error);
  }

  const discovered = discoverAvailableGeminiModels_(apiKey);
  for (let j = 0; j < discovered.length; j++) {
    const dynModel = discovered[j];
    if (triedModels[dynModel]) continue;
    triedModels[dynModel] = true;
    const attempt = tryCallGeminiModel_(dynModel, apiKey, requestPayload);
    if (attempt.ok) {
      return { modelUsed: dynModel, items: attempt.items };
    }
    errors.push(dynModel + ' (' + attempt.status + '): ' + attempt.error);
  }

  throw new Error('Ardinaka Digital Server sedang sibuk atau mencapai batas (' + errors.slice(0, 3).join(' | ') + ')');
}

function tryCallGeminiModel_(modelName, apiKey, requestPayload) {
  const endpoint = 'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(modelName) + ':generateContent?key=' + encodeURIComponent(apiKey);

  const response = UrlFetchApp.fetch(endpoint, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: requestPayload
  });

  const statusCode = response.getResponseCode();
  const rawBody = response.getContentText();
  if (statusCode !== 200) {
    let detail = '';
    try {
      const errJson = JSON.parse(rawBody);
      detail = errJson && errJson.error && errJson.error.message ? errJson.error.message : rawBody;
    } catch (e) {
      detail = rawBody;
    }
    const isAuthError = statusCode === 401 || statusCode === 403 ||
      (statusCode === 400 && /API key not valid|API_KEY_INVALID/i.test(detail));
    return { ok: false, fatalAuth: isAuthError, status: statusCode, error: detail };
  }

  try {
    const json = JSON.parse(rawBody);
    const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '[]';
    const cleaned = rawText.replace(/```json|```/g, '').trim();
    const parsed = JSON.parse(cleaned);
    if (!Array.isArray(parsed) || !parsed.length) {
      return { ok: false, fatalAuth: false, status: 200, error: 'Tidak ada data KTP yang terdeteksi.' };
    }
    const items = parsed.map(x => ({
      nik: String(x.nik || '').replace(/\D/g, '').slice(0, 16),
      nama: String(x.nama || '').toUpperCase().trim(),
      tempatLahir: String(x.tempatLahir || '').toUpperCase().trim(),
      tglLahir: String(x.tglLahir || '').trim(),
      jenisKelamin: String(x.jenisKelamin || '').toUpperCase().includes('PEREMPUAN') ? 'PEREMPUAN' : 'LAKI-LAKI',
      alamat: String(x.alamat || '').toUpperCase().trim(),
      statusPerkawinan: String(x.statusPerkawinan || '').toUpperCase().trim(),
      ibuKandung: String(x.ibuKandung || '').toUpperCase().trim(),
      npwp: String(x.npwp || '').trim()
    }));
    return { ok: true, items: items };
  } catch (parseErr) {
    return { ok: false, fatalAuth: false, status: 200, error: 'Format respons server tidak valid: ' + parseErr.message };
  }
}

function discoverAvailableGeminiModels_(apiKey) {
  try {
    const resp = UrlFetchApp.fetch(
      'https://generativelanguage.googleapis.com/v1beta/models?key=' + encodeURIComponent(apiKey),
      { method: 'get', muteHttpExceptions: true }
    );
    if (resp.getResponseCode() !== 200) return [];
    const data = JSON.parse(resp.getContentText());
    const models = Array.isArray(data.models) ? data.models : [];
    return models
      .filter(m => {
        const name = String(m.name || '').replace(/^models\//, '');
        const methods = m.supportedGenerationMethods || [];
        return methods.includes('generateContent') &&
          /^gemini-/i.test(name) &&
          !/(tts|embedding|imagen|veo|aqa|robotics|computer-use)/i.test(name);
      })
      .map(m => String(m.name || '').replace(/^models\//, ''))
      .slice(0, 8);
  } catch (e) {
    return [];
  }
}

// 5. BUAT SHEET BARU DI TARGET SPREADSHEET DENGAN TEMPLATE PERSIS LAMPIRAN + KOLOM N & O
function createNewSlikSheet(sheetName) {
  const props = PropertiesService.getScriptProperties();
  const targetSsId = props.getProperty(PROP_TARGET_SS_ID) || DEFAULT_TARGET_SS_ID;
  const targetSs = SpreadsheetApp.openById(targetSsId);

  const newName = String(sheetName || '').trim().toUpperCase();
  if (!newName) throw new Error('Nama sheet tidak boleh kosong.');
  if (targetSs.getSheetByName(newName)) throw new Error('Sheet "' + newName + '" sudah ada.');

  const newSheet = targetSs.insertSheet(newName);

  // Template Persis Lampiran: Baris 1-3 Dusty Mauve (#d5a6bd), Border Hitam, Bold Centered
  newSheet.getRange(1, 1, 3, 15).setBackground('#d5a6bd');
  newSheet.getRange(1, 1, 2, 1).setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  newSheet.getRange(1, 2, 2, 14).merge().setBorder(true, true, true, true, false, false, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  const headers = [[
    'nomor', 'NO REGISTER', 'tanggal', 'NAMA AO', 'NIK', 'NAMA',
    'IBU KANDUNG', 'JENIS KELAMIN', 'TEMPAT LAHIR', 'TGL LAHIR',
    'NPWP', 'NAMA AO', 'PERUNTUKAN INFORMASI DEBITUR',
    'KETERANGAN PASANGAN', 'STATUS SLIK'
  ]];
  newSheet.getRange(3, 1, 1, 15)
    .setValues(headers)
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  newSheet.setRowHeight(3, 28);
  newSheet.setFrozenRows(3);

  const widths = [75, 230, 95, 95, 155, 210, 175, 115, 145, 105, 115, 95, 240, 230, 140];
  widths.forEach((w, idx) => newSheet.setColumnWidth(idx + 1, w));

  return { name: newSheet.getName(), gid: newSheet.getSheetId(), lastRow: 3, lastNomor: 0, noRegMode: 'AO' };
}

// 6. SUBMIT BARIS KE TARGET SPREADSHEET + KOLOM N (PASANGAN) + KOLOM O (BELUM DISLIK) + DRIVE + DB
function submitSlikRows(payload) {
  const props = PropertiesService.getScriptProperties();
  const targetSsId = props.getProperty(PROP_TARGET_SS_ID) || DEFAULT_TARGET_SS_ID;
  const targetSs = SpreadsheetApp.openById(targetSsId);
  const appSs = getOrCreateGariSlikAppSs_();

  let sheet = payload.sheetName ? targetSs.getSheetByName(payload.sheetName) : null;
  if (!sheet) {
    sheet = targetSs.getSheets().find(s => s.getSheetId() === DEFAULT_TARGET_GID) || targetSs.getActiveSheet();
  }

  const rows = payload.items || [];
  if (!rows.length) throw new Error('Data KTP kosong.');

  const db = getOrCreateDbSheet_(appSs);

  // Cek batas penyimpanan maksimal jika disetting (> 0 MB)
  const maxStorageMb = Number(props.getProperty(PROP_MAX_STORAGE_MB) || 0);
  const saveDrive = payload.saveDrive !== false;
  let currentActiveKb = 0;
  if (maxStorageMb > 0 && saveDrive) {
    const dbLast = db.getLastRow();
    if (dbLast > 1) {
      const vals = db.getRange(2, 10, dbLast - 1, 2).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (String(vals[i][1]).trim() === 'AKTIF') {
          currentActiveKb += (Number(vals[i][0]) || 0);
        }
      }
    }
  }

  const uploadedCache = {};
  let folder = null;

  function uploadBase64ToDrive_(b64, labelNama) {
    const cleanB64 = String(b64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
    if (!saveDrive || !cleanB64) {
      return { fileUrl: '-', fileId: '', sizeKb: 0 };
    }
    const cacheKey = cleanB64.slice(0, 64) + '_' + cleanB64.length;
    if (uploadedCache[cacheKey]) return uploadedCache[cacheKey];

    const bytes = Utilities.base64Decode(cleanB64);
    const sizeKb = Math.round(bytes.length / 1024);

    if (maxStorageMb > 0 && ((currentActiveKb + sizeKb) / 1024) > maxStorageMb) {
      throw new Error(
        'Batas penyimpanan lampiran (' + maxStorageMb + ' MB) terlampaui. ' +
        'Hapus permanen lampiran lama di tab Riwayat atau naikkan batas di Pengaturan.'
      );
    }

    if (!folder) folder = getOrCreateMonthFolder_();
    const firstNama = String(labelNama || 'KTP').replace(/[^A-Z0-9]/gi, '_');
    const fileName = 'KTP_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss') + '_' + firstNama + '.jpg';
    const blob = Utilities.newBlob(bytes, 'image/jpeg', fileName);
    const savedFile = folder.createFile(blob);
    savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    currentActiveKb += sizeKb;
    const res = { fileUrl: savedFile.getUrl(), fileId: savedFile.getId(), sizeKb: sizeKb };
    uploadedCache[cacheKey] = res;
    return res;
  }

  // Cari baris terbawah di Target Sheet
  const lastRowSheet = sheet.getLastRow();
  let currentLastRow = 3;
  if (lastRowSheet > 3) {
    const colA = sheet.getRange(4, 1, lastRowSheet - 3, 1).getValues();
    for (let i = colA.length - 1; i >= 0; i--) {
      if (String(colA[i][0]).trim() !== '') {
        currentLastRow = 4 + i;
        break;
      }
    }
  }

  // Pastikan header Kolom N & O ada jika sheet belum memilikinya
  if (String(sheet.getRange(3, 14).getValue()).trim() === '') {
    sheet.getRange(3, 14).setValue('KETERANGAN PASANGAN').setFontWeight('bold').setHorizontalAlignment('center');
  }
  if (String(sheet.getRange(3, 15).getValue()).trim() === '') {
    sheet.getRange(3, 15).setValue('STATUS SLIK').setFontWeight('bold').setHorizontalAlignment('center');
  }

  const initialLastRow = currentLastRow;
  const prevFormula = initialLastRow > 3 ? String(sheet.getRange(initialLastRow, 2).getFormula() || '').trim() : '';
  const hasPrevFormula = prevFormula.startsWith('=');
  const prevIncludesNama = hasPrevFormula ? /&\s*F\d+/i.test(prevFormula) : false;

  let lastNomor = currentLastRow > 3 ? (Number(sheet.getRange(currentLastRow, 1).getValue()) || 0) : 0;
  const nowStr = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss');
  const operatorName = String(payload.operator || 'User').trim();
  const inserted = [];
  let lastFileUrl = '-';

  rows.forEach((item) => {
    const itemImg = item.imageBase64 || payload.imageBase64 || '';
    const driveRes = uploadBase64ToDrive_(itemImg, item.nama);
    if (driveRes.fileUrl !== '-') lastFileUrl = driveRes.fileUrl;

    lastNomor += 1;
    const targetRow = currentLastRow + 1;
    currentLastRow = targetRow;

    const ao = String(payload.namaAo || '').trim();
    const nama = String(item.nama || '').trim().toUpperCase();
    const ketPasangan = String(item.ketPasangan || ('SINGLE (DEBITUR: ' + nama + ')')).trim().toUpperCase();
    const statusSlik = 'BELUM DISLIK';

    const noRegText = prevIncludesNama
      ? ('065/BTM/199/KRD/' + lastNomor + '/' + ao + '/' + nama)
      : ('065/BTM/199/KRD/' + lastNomor + '/' + ao);
    const formulaNoReg = hasPrevFormula
      ? prevFormula.replace(new RegExp('(\\$?[A-Z]{1,3})' + initialLastRow + '(?!\\d)', 'g'), '$1' + targetRow)
      : ('="065/BTM/199/KRD/"&A' + targetRow + '&"/"&D' + targetRow);

    const range = sheet.getRange(targetRow, 1, 1, 15);
    range.setValues([[
      lastNomor,
      formulaNoReg,
      payload.tanggal || '',
      ao,
      "'" + String(item.nik || '').trim(),
      nama,
      String(item.ibuKandung || '').toUpperCase(),
      String(item.jenisKelamin || '').toUpperCase(),
      String(item.tempatLahir || '').toUpperCase(),
      String(item.tglLahir || '').trim(),
      String(item.npwp || '').trim(),
      '=D' + targetRow,
      String(payload.tujuan || 'PENGAJUAN KREDIT').toUpperCase(),
      ketPasangan,
      statusSlik
    ]]);
    range.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(targetRow, 15).setBackground('#fef3c7').setFontColor('#92400e').setFontWeight('bold').setHorizontalAlignment('center');

    db.appendRow([
      nowStr,
      operatorName,
      sheet.getName(),
      noRegText,
      ao,
      "'" + String(item.nik || '').trim(),
      nama,
      driveRes.fileUrl,
      driveRes.fileId,
      driveRes.sizeKb,
      driveRes.fileId ? 'AKTIF' : 'TANPA FOTO',
      statusSlik,
      ketPasangan,
      targetRow,
      targetSsId
    ]);

    inserted.push({ row: targetRow, nomor: lastNomor, noRegister: noRegText, nama: nama, fileUrl: driveRes.fileUrl, statusSlik: statusSlik });
  });

  return {
    status: 'success',
    sheetName: sheet.getName(),
    lastRow: currentLastRow,
    inserted: inserted,
    fileUrl: lastFileUrl,
    nextNomor: lastNomor + 1
  };
}

// 6B. TANDAI SUDAH DI-SLIK (KHUSUS AKUN ADK)
function markSlikCompleted(rowIndex, targetSheetName, targetRowNum, targetSsId) {
  const appSs = getOrCreateGariSlikAppSs_();
  const db = getOrCreateDbSheet_(appSs);
  const rIdx = Number(rowIndex);
  if (!rIdx || rIdx < 2) throw new Error('Baris riwayat tidak valid.');

  db.getRange(rIdx, 12).setValue('SUDAH DISLIK');

  const tRow = Number(targetRowNum);
  const ssId = String(targetSsId || PropertiesService.getScriptProperties().getProperty(PROP_TARGET_SS_ID) || DEFAULT_TARGET_SS_ID);
  if (tRow > 3 && targetSheetName) {
    try {
      const targetSs = SpreadsheetApp.openById(ssId);
      const sheet = targetSs.getSheetByName(String(targetSheetName));
      if (sheet) {
        sheet.getRange(tRow, 15)
          .setValue('SUDAH DISLIK')
          .setBackground('#d1fae5')
          .setFontColor('#065f46')
          .setFontWeight('bold')
          .setHorizontalAlignment('center');
      }
    } catch (e) {}
  }

  return { status: 'success' };
}

// 7. HAPUS PERMANEN LAMPIRAN FOTO DI GOOGLE DRIVE (TANPA MASUK SAMPAH)
function deleteDriveAttachment(fileId, rowIndex) {
  if (fileId) {
    const cleanId = String(fileId).trim();
    const resp = UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(cleanId) + '?supportsAllDrives=true',
      {
        method: 'delete',
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      }
    );
    const code = resp.getResponseCode();
    if (code >= 400 && code !== 404) {
      throw new Error('Gagal hapus permanen dari Drive (kode ' + code + '): ' + resp.getContentText());
    }
  }
  if (rowIndex) {
    const appSs = getOrCreateGariSlikAppSs_();
    const db = getOrCreateDbSheet_(appSs);
    db.getRange(Number(rowIndex), 11).setValue('DIHAPUS PERMANEN');
  }
  return { status: 'success' };
}

// HELPER: Ambil atau buat Spreadsheet internal GARI SLIK jika script standalone
function getOrCreateGariSlikAppSs_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('GARI_SLIK_DB_ID');
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (e) {}
  }
  const files = DriveApp.getFilesByName('GARI SLIK');
  while (files.hasNext()) {
    const f = files.next();
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS) {
      try {
        const ss = SpreadsheetApp.open(f);
        props.setProperty('GARI_SLIK_DB_ID', ss.getId());
        return ss;
      } catch (e) {}
    }
  }
  const created = SpreadsheetApp.create('GARI SLIK');
  props.setProperty('GARI_SLIK_DB_ID', created.getId());
  return created;
}

function getOrCreateDbSheet_(ss) {
  let db = ss.getSheetByName(DB_SHEET_NAME);
  if (!db) {
    db = ss.insertSheet(DB_SHEET_NAME);
    db.getRange(1, 1, 1, 15).setValues([[
      'TIMESTAMP', 'OPERATOR LOGIN', 'SHEET TUJUAN', 'NO REGISTER', 'NAMA AO',
      'NIK', 'NAMA', 'LINK LAMPIRAN KTP', 'FILE ID', 'UKURAN (KB)', 'STATUS FOTO',
      'STATUS SLIK', 'KETERANGAN PASANGAN', 'TARGET ROW', 'TARGET SS ID'
    ]]).setFontWeight('bold');
  } else {
    if (String(db.getRange(1, 12).getValue()).trim() === '') {
      db.getRange(1, 12, 1, 4).setValues([[
        'STATUS SLIK', 'KETERANGAN PASANGAN', 'TARGET ROW', 'TARGET SS ID'
      ]]).setFontWeight('bold');
    }
  }
  return db;
}

function getOrCreateMonthFolder_() {
  const rootIter = DriveApp.getFoldersByName(FOLDER_LAMPIRAN);
  const root = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder(FOLDER_LAMPIRAN);
  const monthName = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM');
  const subIter = root.getFoldersByName(monthName);
  return subIter.hasNext() ? subIter.next() : root.createFolder(monthName);
}

// 8. AMBIL KONTEN TAB REKAP SLIK (iDeb)
function getSlikRekapHtml() {
  return HtmlService.createHtmlOutputFromFile('Slikrekap').getContent();
}

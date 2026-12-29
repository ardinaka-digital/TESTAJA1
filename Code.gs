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
const PROP_TARGET_FOLDER_ID = 'TARGET_DRIVE_FOLDER_ID';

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
    const vals = db.getRange(startRow, 1, dbLast - startRow + 1, 17).getValues();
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
      targetSsId: String(r[14] || targetSsId),
      pdfUrl: String(r[15] || ''),
      signatureStatus: String(r[16] || '')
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
    targetFolderInfo: getTargetFolderInfo_(),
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


// 4B. SCAN DOKUMEN PERMOHONAN KREDIT & VALIDASI TANDA TANGAN DENGAN KTP
function scanPermohonanWithGemini(permohonanBase64, mimeType, ktpBase64List) {
  const apiKey = PropertiesService.getScriptProperties().getProperty(PROP_SERVER_KEY);
  if (!apiKey) {
    throw new Error('Kunci Akses Ardinaka Digital Server belum diatur. Silakan hubungi akun ADK.');
  }

  const cleanPermohonan = String(permohonanBase64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
  if (!cleanPermohonan) throw new Error('Gambar dokumen permohonan kosong.');

  const ktpList = Array.isArray(ktpBase64List) ? ktpBase64List.slice(0, 2) : [];
  const parts = [];

  const prompt = `Anda adalah sistem verifikasi dokumen kredit perbankan Bank Jatim.
Gambar PERTAMA adalah DOKUMEN FORMULIR PERMOHONAN KREDIT.
${ktpList.length > 0 ? 'Gambar berikutnya (' + ktpList.length + ' gambar) adalah foto KTP DEBITUR' + (ktpList.length > 1 ? ' dan KTP PASANGAN DEBITUR' : '') + ' sebagai pembanding tanda tangan.' : 'Tidak ada foto KTP pembanding yang dilampirkan.'}

TUGAS ANDA:
1. Baca NAMA PEMOHON / NAMA TERANG pada Formulir Permohonan Kredit (bagian Data Calon Debitur dan/atau di bawah kolom tanda tangan Pemohon).
2. Periksa secara teliti area tanda tangan Pemohon pada Formulir Permohonan Kredit: apakah ada CORETAN TANDA TANGAN (tulisan tangan/goresan pena/tanda tangan digital) atau kosong/hanya garis/nama ketikan?
   - hasSignature = true HANYA jika benar-benar terlihat coretan/goresan tanda tangan pada area Pemohon.
   - hasSignature = false jika area tanda tangan kosong, hanya titik-titik, atau tidak ada coretan tanda tangan.
3. Jika hasSignature = true dan ada gambar KTP pembanding: bandingkan bentuk/pola goresan tanda tangan pada Formulir Permohonan Kredit dengan tanda tangan yang tertera pada KTP Debitur (atau KTP Pasangan Debitur jika ada).
   - "MATCH": goresan tanda tangan terlihat mirip/sesuai dengan tanda tangan pada KTP Debitur atau KTP Pasangan.
   - "SLIGHTLY_DIFFERENT": ada kemiripan parsial namun terdapat perbedaan tarikan garis/detail dengan KTP.
   - "DIFFERENT": tanda tangan berbeda jelas dengan tanda tangan di KTP (atau tanda tangan di KTP buram/tidak terbaca).
   - "NO_KTP_REF": jika tidak ada foto KTP pembanding.

Kembalikan HANYA JSON object valid tanpa markdown:
{
  "namaPemohon": "NAMA PEMOHON HURUF KAPITAL",
  "nikPemohon": "16 digit NIK jika terbaca atau string kosong",
  "namaPasangan": "NAMA PASANGAN JIKA ADA atau string kosong",
  "tujuanKredit": "TUJUAN KREDIT JIKA ADA atau string kosong",
  "hasSignature": true,
  "signatureDescription": "deskripsi singkat coretan tanda tangan yang terlihat",
  "signatureMatchStatus": "MATCH",
  "matchedOwner": "DEBITUR",
  "signatureNotes": "alasan singkat hasil pencocokan tanda tangan"
}`;

  parts.push({ text: prompt });
  parts.push({ inlineData: { mimeType: mimeType || 'image/jpeg', data: cleanPermohonan } });

  ktpList.forEach(function(ktpB64) {
    const cleanKtp = String(ktpB64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
    if (cleanKtp) {
      parts.push({ inlineData: { mimeType: 'image/jpeg', data: cleanKtp } });
    }
  });

  const requestPayload = JSON.stringify({
    contents: [{ parts: parts }],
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
    const attempt = tryCallGeminiPermohonanModel_(model, apiKey, requestPayload);
    if (attempt.ok) return { modelUsed: model, result: attempt.result };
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
    const attempt = tryCallGeminiPermohonanModel_(dynModel, apiKey, requestPayload);
    if (attempt.ok) return { modelUsed: dynModel, result: attempt.result };
    errors.push(dynModel + ' (' + attempt.status + '): ' + attempt.error);
  }

  throw new Error('Ardinaka Digital Server sedang sibuk (' + errors.slice(0, 3).join(' | ') + ')');
}

function tryCallGeminiPermohonanModel_(modelName, apiKey, requestPayload) {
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
    const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
    const cleaned = rawText.replace(/```json|```/g, '').trim();
    const parsed = JSON.parse(cleaned);
    const obj = Array.isArray(parsed) ? (parsed[0] || {}) : parsed;
    return {
      ok: true,
      result: {
        namaPemohon: String(obj.namaPemohon || '').toUpperCase().trim(),
        nikPemohon: String(obj.nikPemohon || '').replace(/\D/g, '').slice(0, 16),
        namaPasangan: String(obj.namaPasangan || '').toUpperCase().trim(),
        tujuanKredit: String(obj.tujuanKredit || '').toUpperCase().trim(),
        hasSignature: Boolean(obj.hasSignature),
        signatureDescription: String(obj.signatureDescription || '').trim(),
        signatureMatchStatus: String(obj.signatureMatchStatus || 'DIFFERENT').toUpperCase().trim(),
        matchedOwner: String(obj.matchedOwner || 'TIDAK_COCOK').toUpperCase().trim(),
        signatureNotes: String(obj.signatureNotes || '').trim()
      }
    };
  } catch (parseErr) {
    return { ok: false, fatalAuth: false, status: 200, error: 'Format respons dokumen tidak valid: ' + parseErr.message };
  }
}


// 4C. SCAN AKTA PENDIRIAN PERUSAHAAN & HALAMAN SUSUNAN PENGURUS (BADAN USAHA)
function scanAktaWithGemini(aktaBase64, mimeType, extraImagesBase64) {
  const apiKey = PropertiesService.getScriptProperties().getProperty(PROP_SERVER_KEY);
  if (!apiKey) {
    throw new Error('Kunci Akses Ardinaka Digital Server belum diatur. Silakan hubungi akun ADK.');
  }

  const cleanAkta = String(aktaBase64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
  const extras = Array.isArray(extraImagesBase64) ? extraImagesBase64.slice(0, 4) : [];
  if (!cleanAkta && !extras.length) {
    throw new Error('Gambar akta pendirian kosong.');
  }

  const prompt = `Anda adalah sistem pembaca dokumen perbankan Bank Jatim untuk pendaftaran SLIK OJK Badan Usaha.
Foto yang dikirim bisa berupa DOKUMEN APAPUN terkait perusahaan: Akta Pendirian, Akta Perubahan / Susunan Pengurus, Kartu NPWP Badan Usaha, SK Kemenkumham / AHU, NIB, atau dokumen legal lainnya.

ATURAN PENTING:
- Deteksi jenis dokumen secara otomatis ke field "detectedDocType" (misal: "AKTA PENDIRIAN", "NPWP BADAN USAHA", "SK AHU / NIB", "SUSUNAN PENGURUS", atau "DOKUMEN PERUSAHAAN").
- Isi HANYA field yang benar-benar terbaca pada foto ini! Jika suatu field tidak tercantum di foto (misal foto hanya kartu NPWP tanpa akta), kembalikan string kosong "" untuk field lain. JANGAN menebak data yang tidak tertulis di gambar.
- Format tanggalPendirian: DD-MM-YYYY (jika ada).
- Format npwp: angka saja tanpa titik/strip (jika ada).
- Jika ada daftar pengurus/direksi/komisaris/persero, masukkan ke pengurusList.

Kembalikan HANYA JSON object valid tanpa markdown:
{
  "detectedDocType": "AKTA PENDIRIAN / NPWP BADAN USAHA / SK AHU / SUSUNAN PENGURUS",
  "namaPerusahaan": "",
  "nomorAkta": "",
  "tanggalPendirian": "",
  "tempatPendirian": "",
  "namaNotaris": "",
  "npwp": "",
  "pengurusList": [
    { "nama": "NAMA PENGURUS HURUF KAPITAL", "jabatan": "DIREKTUR / KOMISARIS / PERSERO" }
  ]
}`;

  const parts = [{ text: prompt }];
  if (cleanAkta) {
    parts.push({ inlineData: { mimeType: mimeType || 'image/jpeg', data: cleanAkta } });
  }
  extras.forEach(function(b64) {
    const clean = String(b64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
    if (clean) {
      parts.push({ inlineData: { mimeType: 'image/jpeg', data: clean } });
    }
  });

  const requestPayload = JSON.stringify({
    contents: [{ parts: parts }],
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
    const attempt = tryCallGeminiAktaModel_(model, apiKey, requestPayload);
    if (attempt.ok) return { modelUsed: model, result: attempt.result };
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
    const attempt = tryCallGeminiAktaModel_(dynModel, apiKey, requestPayload);
    if (attempt.ok) return { modelUsed: dynModel, result: attempt.result };
    errors.push(dynModel + ' (' + attempt.status + '): ' + attempt.error);
  }

  throw new Error('Ardinaka Digital Server sedang sibuk (' + errors.slice(0, 3).join(' | ') + ')');
}

function tryCallGeminiAktaModel_(modelName, apiKey, requestPayload) {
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
    const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
    const cleaned = rawText.replace(/```json|```/g, '').trim();
    const parsed = JSON.parse(cleaned);
    const obj = Array.isArray(parsed) ? (parsed[0] || {}) : parsed;
    const rawPengurus = Array.isArray(obj.pengurusList) ? obj.pengurusList : [];
    return {
      ok: true,
      result: {
        detectedDocType: String(obj.detectedDocType || 'DOKUMEN PERUSAHAAN').toUpperCase().trim(),
        namaPerusahaan: String(obj.namaPerusahaan || '').toUpperCase().trim(),
        nomorAkta: String(obj.nomorAkta || '').trim(),
        tanggalPendirian: String(obj.tanggalPendirian || '').trim(),
        tempatPendirian: String(obj.tempatPendirian || '').toUpperCase().trim(),
        namaNotaris: String(obj.namaNotaris || '').toUpperCase().trim(),
        npwp: String(obj.npwp || '').replace(/\D/g, ''),
        pengurusList: rawPengurus
          .map(p => ({
            nama: String((p && p.nama) || '').toUpperCase().trim(),
            jabatan: String((p && p.jabatan) || 'PENGURUS').toUpperCase().trim()
          }))
          .filter(p => p.nama !== '')
      }
    };
  } catch (parseErr) {
    return { ok: false, fatalAuth: false, status: 200, error: 'Format respons akta tidak valid: ' + parseErr.message };
  }
}


// 4D. SCAN FOTO KARTU KELUARGA (KK) UNTUK VALIDASI PASANGAN
function scanKkWithGemini(kkBase64, mimeType, coupleNames) {
  const apiKey = PropertiesService.getScriptProperties().getProperty(PROP_SERVER_KEY);
  if (!apiKey) {
    throw new Error('Kunci Akses Ardinaka Digital Server belum diatur. Silakan hubungi akun ADK.');
  }
  const cleanKk = String(kkBase64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
  if (!cleanKk) throw new Error('Gambar Kartu Keluarga (KK) kosong.');

  const namesList = Array.isArray(coupleNames) ? coupleNames.filter(Boolean) : [];
  const prompt = `Anda adalah sistem verifikasi dokumen perbankan Bank Jatim.
Baca foto KARTU KELUARGA (KK) Indonesia ini secara akurat.
${namesList.length ? 'Periksa apakah nama-nama berikut tercatat dalam KK ini: ' + namesList.join(', ') + '.' : ''}

Kembalikan HANYA JSON object valid tanpa markdown:
{
  "noKk": "16 digit Nomor KK jika terbaca",
  "kepalaKeluarga": "NAMA KEPALA KELUARGA HURUF KAPITAL",
  "alamatKk": "ALAMAT LENGKAP KK HURUF KAPITAL",
  "anggotaList": [
    {
      "nama": "NAMA ANGGOTA HURUF KAPITAL",
      "nik": "16 digit NIK",
      "statusHubungan": "KEPALA KELUARGA / ISTRI / ANAK / LAINNYA",
      "statusPerkawinan": "KAWIN / BELUM KAWIN / CERAI HIDUP / CERAI MATI"
    }
  ],
  "matchNotes": "ringkasan singkat apakah pasangan tercatat dalam 1 KK ini"
}`;

  const requestPayload = JSON.stringify({
    contents: [{
      parts: [
        { text: prompt },
        { inlineData: { mimeType: mimeType || 'image/jpeg', data: cleanKk } }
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
    const attempt = tryCallGeminiKkModel_(model, apiKey, requestPayload);
    if (attempt.ok) return { modelUsed: model, result: attempt.result };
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
    const attempt = tryCallGeminiKkModel_(dynModel, apiKey, requestPayload);
    if (attempt.ok) return { modelUsed: dynModel, result: attempt.result };
    errors.push(dynModel + ' (' + attempt.status + '): ' + attempt.error);
  }
  throw new Error('Ardinaka Digital Server sedang sibuk (' + errors.slice(0, 3).join(' | ') + ')');
}

function tryCallGeminiKkModel_(modelName, apiKey, requestPayload) {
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
    } catch (e) { detail = rawBody; }
    const isAuthError = statusCode === 401 || statusCode === 403 ||
      (statusCode === 400 && /API key not valid|API_KEY_INVALID/i.test(detail));
    return { ok: false, fatalAuth: isAuthError, status: statusCode, error: detail };
  }
  try {
    const json = JSON.parse(rawBody);
    const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
    const cleaned = rawText.replace(/```json|```/g, '').trim();
    const parsed = JSON.parse(cleaned);
    const obj = Array.isArray(parsed) ? (parsed[0] || {}) : parsed;
    const rawAnggota = Array.isArray(obj.anggotaList) ? obj.anggotaList : [];
    return {
      ok: true,
      result: {
        noKk: String(obj.noKk || '').replace(/\D/g, '').slice(0, 16),
        kepalaKeluarga: String(obj.kepalaKeluarga || '').toUpperCase().trim(),
        alamatKk: String(obj.alamatKk || '').toUpperCase().trim(),
        anggotaList: rawAnggota.map(a => ({
          nama: String((a && a.nama) || '').toUpperCase().trim(),
          nik: String((a && a.nik) || '').replace(/\D/g, '').slice(0, 16),
          statusHubungan: String((a && a.statusHubungan) || '').toUpperCase().trim(),
          statusPerkawinan: String((a && a.statusPerkawinan) || '').toUpperCase().trim()
        })).filter(a => a.nama !== ''),
        matchNotes: String(obj.matchNotes || '').trim()
      }
    };
  } catch (parseErr) {
    return { ok: false, fatalAuth: false, status: 200, error: 'Format respons KK tidak valid: ' + parseErr.message };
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
  newSheet.getRange(1, 1, 3, 17).setBackground('#d5a6bd');
  newSheet.getRange(1, 1, 2, 1).setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  newSheet.getRange(1, 2, 2, 16).merge().setBorder(true, true, true, true, false, false, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  const headers = [[
    'nomor', 'NO REGISTER', 'tanggal', 'NAMA AO', 'NIK', 'NAMA',
    'IBU KANDUNG', 'JENIS KELAMIN', 'TEMPAT LAHIR', 'TGL LAHIR',
    'NPWP', 'NAMA AO', 'PERUNTUKAN INFORMASI DEBITUR',
    'KETERANGAN PASANGAN', 'STATUS SLIK', 'LINK DOKUMEN (PDF)', 'STATUS TANDA TANGAN'
  ]];
  newSheet.getRange(3, 1, 1, 17)
    .setValues(headers)
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  newSheet.setRowHeight(3, 28);
  newSheet.setFrozenRows(3);

  const widths = [75, 230, 95, 95, 155, 210, 175, 115, 145, 105, 115, 95, 240, 230, 140, 220, 210];
  widths.forEach((w, idx) => newSheet.setColumnWidth(idx + 1, w));

  return { name: newSheet.getName(), gid: newSheet.getSheetId(), lastRow: 3, lastNomor: 0, noRegMode: 'AO' };
}


function safeSetFileSharing_(file) {
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {
    // Abaikan jika folder tujuan adalah Shared Folder lintas akun / Workspace yang membatasi setSharing;
    // file tetap mewarisi izin akses dari folder tujuan.
    Logger.log('safeSetFileSharing_ skipped: ' + shareErr.message);
  }
}

function createCombinedSlikPdf_(folder, meta) {
  const permB64 = String(meta.permohonanBase64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
  const aktaB64 = String(meta.aktaBase64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
  const aktaExtras = Array.isArray(meta.aktaExtraImages) ? meta.aktaExtraImages.filter(Boolean) : [];
  const kkB64 = String(meta.kkBase64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
  const ktpList = Array.isArray(meta.ktpImages) ? meta.ktpImages.filter(k => k && k.base64) : [];
  if (!permB64 && !aktaB64 && !aktaExtras.length && !kkB64 && !ktpList.length) {
    return { fileUrl: '-', fileId: '', sizeKb: 0 };
  }

  const isBU = String(meta.entityType || '').toUpperCase() === 'PERUSAHAAN';
  const summaryItems = Array.isArray(meta.summaryItems) ? meta.summaryItems : [];

  let html = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,Helvetica,sans-serif;color:#1e293b;margin:16px;font-size:12px;}' +
    '.full-img{max-width:100%;max-height:960px;display:block;margin:0 auto;}' +
    '.ktp-box{margin-bottom:14px;page-break-inside:avoid;text-align:center;}' +
    '.ktp-name{font-size:11px;font-weight:bold;color:#1e293b;margin:0 0 4px 0;text-align:left;}' +
    '.ktp-img{max-width:100%;max-height:420px;border:1px solid #e2e8f0;display:block;margin:0 auto;}' +
    '.page-break{page-break-before:always;}' +
    '.hdr{border-bottom:2px solid #dc2626;padding-bottom:8px;margin-bottom:14px;}' +
    '.hdr h1{font-size:15px;margin:0;color:#991b1b;}' +
    '.hdr p{font-size:11px;margin:3px 0 0 0;color:#64748b;}' +
    '.meta{width:100%;border-collapse:collapse;margin-bottom:14px;font-size:11px;}' +
    '.meta td{padding:6px 8px;border:1px solid #cbd5e1;vertical-align:top;}' +
    '.meta .lbl{background:#f8fafc;font-weight:bold;width:22%;color:#334155;}' +
    '.tbl{width:100%;border-collapse:collapse;margin-top:8px;font-size:11px;}' +
    '.tbl th{background:#f1f5f9;padding:6px 8px;border:1px solid #cbd5e1;text-align:left;color:#1e293b;}' +
    '.tbl td{padding:6px 8px;border:1px solid #cbd5e1;vertical-align:top;}' +
    '.sec-h{font-size:12px;font-weight:bold;color:#0f172a;margin:14px 0 4px 0;border-left:3px solid #dc2626;padding-left:8px;}' +
    '.box-kk{padding:8px 10px;border:1px solid #cbd5e1;background:#f8fafc;font-size:11px;margin-top:8px;}' +
    '</style></head><body>';

  let hasPrevPage = false;

  // LEMBAR 1: Foto Formulir Permohonan (bersih, tanpa caption/header)
  if (permB64) {
    html += '<img class="full-img" src="data:image/jpeg;base64,' + permB64 + '" />';
    hasPrevPage = true;
  }

  // LEMBAR BERIKUTNYA: Lampiran Foto KTP (hanya nama singkat di atas gambar)
  if (ktpList.length) {
    if (hasPrevPage) html += '<div class="page-break"></div>';
    ktpList.forEach(function(k) {
      const cleanK = String(k.base64).replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
      if (!cleanK) return;
      html += '<div class="ktp-box"><p class="ktp-name">' + (k.nama || '-') + '</p>' +
        '<img class="ktp-img" src="data:image/jpeg;base64,' + cleanK + '" /></div>';
    });
    hasPrevPage = true;
  }

  // LEMBAR BERIKUTNYA: Foto KK (jika dilampirkan)
  if (kkB64) {
    if (hasPrevPage) html += '<div class="page-break"></div>';
    html += '<div class="ktp-box"><p class="ktp-name">KARTU KELUARGA (KK)</p>' +
      '<img class="full-img" src="data:image/jpeg;base64,' + kkB64 + '" /></div>';
    hasPrevPage = true;
  }

  // LEMBAR BERIKUTNYA: Foto Akta Pendirian & Halaman Notariil (bersih, 1 gambar per lembar bila banyak)
  if (aktaB64) {
    if (hasPrevPage) html += '<div class="page-break"></div>';
    html += '<img class="full-img" src="data:image/jpeg;base64,' + aktaB64 + '" />';
    hasPrevPage = true;
  }
  aktaExtras.forEach(function(eb64) {
    const cleanE = String(eb64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
    if (!cleanE) return;
    if (hasPrevPage) html += '<div class="page-break"></div>';
    html += '<img class="full-img" src="data:image/jpeg;base64,' + cleanE + '" />';
    hasPrevPage = true;
  });

  // LEMBAR TERAKHIR: RANGKUMAN & KETERANGAN (TERMASUK NAMA AO)
  if (hasPrevPage) html += '<div class="page-break"></div>';
  html += '<div class="hdr">' +
    '<h1>RANGKUMAN &amp; KETERANGAN BERKAS SLIK OJK</h1>' +
    '<p>Bank Jatim Cabang Batam • ' + (isBU ? 'Badan Usaha / Perusahaan' : 'Perorangan') + '</p>' +
    '</div>';

  html += '<table class="meta">' +
    '<tr><td class="lbl">Nama AO</td><td><strong>' + (meta.namaAo || '-') + '</strong></td><td class="lbl">Operator Login</td><td>' + (meta.operator || '-') + '</td></tr>' +
    '<tr><td class="lbl">Tanggal Pengajuan</td><td>' + (meta.tanggal || '-') + '</td><td class="lbl">Status Tanda Tangan</td><td><strong>' + (meta.signatureStatus || '-') + '</strong></td></tr>' +
    '<tr><td class="lbl">Tujuan / Peruntukan</td><td colspan="3">' + (meta.tujuan || 'PENGAJUAN KREDIT') + '</td></tr>';
  if (isBU && meta.aktaInfo) {
    html += '<tr><td class="lbl">Nama Badan Usaha</td><td><strong>' + (meta.aktaInfo.namaPerusahaan || meta.debiturNama || '-') + '</strong></td><td class="lbl">Nomor Akta</td><td>' + (meta.aktaInfo.nomorAkta || '-') + '</td></tr>' +
      '<tr><td class="lbl">Tempat / Tgl Pendirian</td><td>' + (meta.aktaInfo.tempatPendirian || '-') + ', ' + (meta.aktaInfo.tanggalPendirian || '-') + '</td><td class="lbl">Nama Notaris</td><td>' + (meta.aktaInfo.namaNotaris || '-') + '</td></tr>' +
      '<tr><td class="lbl">NPWP Badan Usaha</td><td colspan="3">' + (meta.aktaInfo.npwp || '-') + '</td></tr>';
  }
  html += '</table>';

  if (summaryItems.length) {
    html += '<div class="sec-h">Daftar Subjek Pengajuan SLIK</div>';
    html += '<table class="tbl"><thead><tr><th style="width:6%;">No</th><th>Nama</th><th>NIK / NPWP</th><th>Keterangan</th></tr></thead><tbody>';
    summaryItems.forEach(function(it, idx) {
      html += '<tr><td>' + (idx + 1) + '</td><td><strong>' + (it.nama || '-') + '</strong></td><td>' + (it.nik || it.npwp || '-') + '</td><td>' + (it.ketPasangan || '-') + '</td></tr>';
    });
    html += '</tbody></table>';
  }

  if (meta.kkInfo && (meta.kkInfo.noKk || meta.kkInfo.kepalaKeluarga || meta.kkInfo.matchNotes)) {
    html += '<div class="sec-h">Verifikasi Kartu Keluarga (KK)</div>';
    html += '<div class="box-kk">' +
      '<strong>No. KK:</strong> ' + (meta.kkInfo.noKk || '-') +
      ' &nbsp;|&nbsp; <strong>Kepala Keluarga:</strong> ' + (meta.kkInfo.kepalaKeluarga || '-') + '<br/>' +
      '<strong>Alamat KK:</strong> ' + (meta.kkInfo.alamatKk || '-') + '<br/>' +
      '<strong>Catatan:</strong> ' + (meta.kkInfo.matchNotes || 'Foto KK terlampir pada berkas ini.') +
      '</div>';
  }

  html += '</body></html>';

  const pdfBlob = Utilities.newBlob(html, 'text/html', 'berkas.html').getAs(MimeType.PDF);
  const safeName = String(meta.debiturNama || 'DEBITUR').replace(/[^A-Z0-9]/gi, '_');
  const fileName = 'BERKAS_SLIK_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss') + '_' + safeName + '.pdf';
  pdfBlob.setName(fileName);

  const savedPdf = folder.createFile(pdfBlob);
  safeSetFileSharing_(savedPdf);
  const sizeKb = Math.round(pdfBlob.getBytes().length / 1024);
  return { fileUrl: savedPdf.getUrl(), fileId: savedPdf.getId(), sizeKb: sizeKb };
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

  function uploadBase64ToDrive_(b64, labelNama, prefix) {
    const cleanB64 = String(b64 || '').replace(/^data:[^;]+;base64,/i, '').replace(/\s+/g, '');
    if (!saveDrive || !cleanB64) {
      return { fileUrl: '-', fileId: '', sizeKb: 0 };
    }
    const cacheKey = (prefix || 'KTP') + '_' + cleanB64.slice(0, 64) + '_' + cleanB64.length;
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
    const firstNama = String(labelNama || 'DOKUMEN').replace(/[^A-Z0-9]/gi, '_');
    const filePrefix = prefix || 'KTP';
    const fileName = filePrefix + '_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss') + '_' + firstNama + '.jpg';
    const blob = Utilities.newBlob(bytes, 'image/jpeg', fileName);
    const savedFile = folder.createFile(blob);
    safeSetFileSharing_(savedFile);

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

  // Pastikan header Kolom N, O, P, Q ada jika sheet belum memilikinya
  if (String(sheet.getRange(3, 14).getValue()).trim() === '') {
    sheet.getRange(3, 14).setValue('KETERANGAN PASANGAN').setFontWeight('bold').setHorizontalAlignment('center');
  }
  if (String(sheet.getRange(3, 15).getValue()).trim() === '') {
    sheet.getRange(3, 15).setValue('STATUS SLIK').setFontWeight('bold').setHorizontalAlignment('center');
  }
  if (String(sheet.getRange(3, 16).getValue()).trim() === '') {
    sheet.getRange(3, 16).setValue('LINK DOKUMEN (PDF)').setFontWeight('bold').setHorizontalAlignment('center');
  }
  if (String(sheet.getRange(3, 17).getValue()).trim() === '') {
    sheet.getRange(3, 17).setValue('STATUS TANDA TANGAN').setFontWeight('bold').setHorizontalAlignment('center');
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
  const signatureStatus = String(payload.signatureStatusLabel || 'TANDA TANGAN SESUAI KTP').trim().toUpperCase();

  // Kumpulkan KTP unik (dan Akta jika Badan Usaha) untuk digabung menjadi 1 PDF
  let combinedPdfRes = { fileUrl: '-', fileId: '', sizeKb: 0 };
  const hasAnyDocForPdf = payload.permohonanBase64 || payload.aktaBase64 || payload.kkBase64 || (payload.aktaExtraImages && payload.aktaExtraImages.length) || rows.some(r => r.imageBase64);
  if (saveDrive && hasAnyDocForPdf) {
    if (!folder) folder = getOrCreateMonthFolder_();
    const seenKtp = {};
    const ktpImagesForPdf = [];
    rows.forEach(function(r) {
      if (r.isBadanUsaha) return; // Akta sudah masuk di bagian khusus Akta
      const b64 = r.imageBase64 || payload.imageBase64 || '';
      if (b64) {
        const key = b64.slice(0, 48) + '_' + b64.length;
        if (!seenKtp[key]) {
          seenKtp[key] = true;
          ktpImagesForPdf.push({ nama: r.nama, nik: r.nik, base64: b64 });
        }
      }
    });
    combinedPdfRes = createCombinedSlikPdf_(folder, {
      entityType: payload.entityType || 'PERORANGAN',
      aktaInfo: payload.aktaInfo || null,
      aktaBase64: payload.aktaBase64 || '',
      aktaExtraImages: payload.aktaExtraImages || [],
      debiturNama: (payload.aktaInfo && payload.aktaInfo.namaPerusahaan) || (rows[0] && rows[0].nama) || 'DEBITUR',
      namaAo: String(payload.namaAo || '').trim(),
      tanggal: payload.tanggal || '',
      signatureStatus: signatureStatus,
      operator: operatorName,
      tujuan: String(payload.tujuan || 'PENGAJUAN KREDIT').toUpperCase(),
      kkBase64: payload.kkBase64 || '',
      kkInfo: payload.kkInfo || null,
      summaryItems: rows.map(function(r) { return { nama: r.nama, nik: r.nik, npwp: r.npwp, ketPasangan: r.ketPasangan }; }),
      permohonanBase64: payload.permohonanBase64 || '',
      ktpImages: ktpImagesForPdf
    });
  }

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

    const range = sheet.getRange(targetRow, 1, 1, 17);
    range.setValues([[
      lastNomor,
      formulaNoReg,
      payload.tanggal || '',
      ao,
      String(item.nik || '').trim() ? ("'" + String(item.nik || '').trim()) : '',
      nama,
      String(item.ibuKandung || '').toUpperCase(),
      String(item.jenisKelamin || '').toUpperCase(),
      String(item.tempatLahir || '').toUpperCase(),
      String(item.tglLahir || '').trim(),
      String(item.npwp || '').trim() ? ("'" + String(item.npwp || '').trim()) : '',
      '=D' + targetRow,
      String(payload.tujuan || 'PENGAJUAN KREDIT').toUpperCase(),
      ketPasangan,
      statusSlik,
      combinedPdfRes.fileUrl,
      signatureStatus
    ]]);
    // Warna pembeda jelas & lembut per entitas (kolom A-N) + BOLD untuk Debitur/Badan Usaha
    let rowBg = '#e0f2fe'; // Biru langit lembut: Debitur Utama (Single)
    let isBoldPrimary = true;
    if (item.isBadanUsaha || ketPasangan.indexOf('BADAN USAHA') === 0) {
      rowBg = '#dbeafe'; // Biru muda: Perusahaan / Badan Usaha (BOLD)
      isBoldPrimary = true;
    } else if (ketPasangan.indexOf('PENGURUS') === 0) {
      rowBg = '#ede9fe'; // Ungu lavender lembut: Pengurus Perusahaan
      isBoldPrimary = false;
    } else if (ketPasangan.indexOf('PASANGAN DARI') === 0) {
      rowBg = '#fef3c7'; // Kuning krem lembut: Pasangan Debitur
      isBoldPrimary = false;
    } else if (ketPasangan.indexOf('DEBITUR (PASANGAN:') === 0) {
      rowBg = '#dcfce7'; // Hijau mint lembut: Debitur Utama Menikah (BOLD)
      isBoldPrimary = true;
    }
    sheet.getRange(targetRow, 1, 1, 14)
      .setBackground(rowBg)
      .setFontWeight(isBoldPrimary ? 'bold' : 'normal');
    range.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(targetRow, 15).setBackground('#fef3c7').setFontColor('#92400e').setFontWeight('bold').setHorizontalAlignment('center');
    if (signatureStatus.includes('BELUM MIRIP')) {
      sheet.getRange(targetRow, 17).setBackground('#fee2e2').setFontColor('#991b1b').setFontWeight('bold').setHorizontalAlignment('center');
    } else if (signatureStatus.includes('TANPA PERMOHONAN')) {
      sheet.getRange(targetRow, 17).setBackground('#f1f5f9').setFontColor('#475569').setFontWeight('bold').setHorizontalAlignment('center');
    } else {
      sheet.getRange(targetRow, 17).setBackground('#d1fae5').setFontColor('#065f46').setFontWeight('bold').setHorizontalAlignment('center');
    }

    db.appendRow([
      nowStr,
      operatorName,
      sheet.getName(),
      noRegText,
      ao,
      String(item.nik || '').trim() ? ("'" + String(item.nik || '').trim()) : '',
      nama,
      driveRes.fileUrl,
      driveRes.fileId,
      driveRes.sizeKb,
      driveRes.fileId ? 'AKTIF' : 'TANPA FOTO',
      statusSlik,
      ketPasangan,
      targetRow,
      targetSsId,
      combinedPdfRes.fileUrl,
      signatureStatus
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
    db.getRange(1, 1, 1, 17).setValues([[
      'TIMESTAMP', 'OPERATOR LOGIN', 'SHEET TUJUAN', 'NO REGISTER', 'NAMA AO',
      'NIK', 'NAMA', 'LINK LAMPIRAN KTP', 'FILE ID', 'UKURAN (KB)', 'STATUS FOTO',
      'STATUS SLIK', 'KETERANGAN PASANGAN', 'TARGET ROW', 'TARGET SS ID', 'LINK BERKAS PDF', 'STATUS TANDA TANGAN'
    ]]).setFontWeight('bold');
  } else {
    if (String(db.getRange(1, 12).getValue()).trim() === '') {
      db.getRange(1, 12, 1, 4).setValues([[
        'STATUS SLIK', 'KETERANGAN PASANGAN', 'TARGET ROW', 'TARGET SS ID'
      ]]).setFontWeight('bold');
    }
    if (String(db.getRange(1, 16).getValue()).trim() === '') {
      db.getRange(1, 16).setValue('LINK BERKAS PDF').setFontWeight('bold');
    }
    if (String(db.getRange(1, 17).getValue()).trim() === '') {
      db.getRange(1, 17).setValue('STATUS TANDA TANGAN').setFontWeight('bold');
    }
  }
  return db;
}

function extractDriveFolderId_(input) {
  const raw = String(input || '').trim();
  if (!raw) return '';
  const m1 = raw.match(/\/folders\/([a-zA-Z0-9_-]{15,})/);
  if (m1) return m1[1];
  const m2 = raw.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (m2) return m2[1];
  const m3 = raw.match(/^[a-zA-Z0-9_-]{15,}$/);
  if (m3) return raw;
  return '';
}

function getTargetFolderInfo_() {
  const props = PropertiesService.getScriptProperties();
  const customId = String(props.getProperty(PROP_TARGET_FOLDER_ID) || '').trim();
  if (customId) {
    try {
      const f = DriveApp.getFolderById(customId);
      return {
        ok: true,
        isCustom: true,
        folderId: customId,
        folderName: f.getName(),
        folderUrl: f.getUrl(),
        errorMsg: ''
      };
    } catch (err) {
      return {
        ok: false,
        isCustom: true,
        folderId: customId,
        folderName: '',
        folderUrl: 'https://drive.google.com/drive/folders/' + customId,
        errorMsg: 'Folder tujuan tidak dapat diakses (' + err.message + '). Pastikan masih di-share sebagai Editor.'
      };
    }
  }
  const iter = DriveApp.getFoldersByName(FOLDER_LAMPIRAN);
  if (iter.hasNext()) {
    const f = iter.next();
    return {
      ok: true,
      isCustom: false,
      folderId: f.getId(),
      folderName: f.getName(),
      folderUrl: f.getUrl(),
      errorMsg: ''
    };
  }
  return {
    ok: true,
    isCustom: false,
    folderId: '',
    folderName: FOLDER_LAMPIRAN + ' (Otomatis dibuat saat upload)',
    folderUrl: '',
    errorMsg: ''
  };
}

function checkTargetDriveFolder(folderInput) {
  const folderId = extractDriveFolderId_(folderInput);
  if (!folderId) {
    return {
      ok: false,
      folderId: '',
      folderName: '',
      folderUrl: '',
      canEdit: false,
      message: 'Format link atau ID folder Google Drive tidak valid.'
    };
  }

  try {
    const url = 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(folderId) +
      '?fields=id,name,mimeType,trashed,capabilities(canAddChildren,canEdit)&supportsAllDrives=true';
    const resp = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    const code = resp.getResponseCode();
    if (code >= 400) {
      let detail = 'Akses ditolak atau folder tidak ditemukan (HTTP ' + code + ').';
      try {
        const errJson = JSON.parse(resp.getContentText() || '{}');
        if (errJson.error && errJson.error.message) detail = errJson.error.message;
      } catch (e) {}
      return {
        ok: false,
        folderId: folderId,
        folderName: '',
        folderUrl: 'https://drive.google.com/drive/folders/' + folderId,
        canEdit: false,
        message: 'Tidak dapat mengakses folder: ' + detail + ' Pastikan link sudah di-share ke akun script sebagai Editor.'
      };
    }

    const meta = JSON.parse(resp.getContentText() || '{}');
    if (meta.trashed) {
      return {
        ok: false,
        folderId: folderId,
        folderName: meta.name || '',
        folderUrl: 'https://drive.google.com/drive/folders/' + folderId,
        canEdit: false,
        message: 'Folder berada di Sampah (Trash). Pulihkan folder terlebih dahulu.'
      };
    }
    if (meta.mimeType !== 'application/vnd.google-apps.folder') {
      return {
        ok: false,
        folderId: folderId,
        folderName: meta.name || '',
        folderUrl: '',
        canEdit: false,
        message: 'Link yang dimasukkan bukan Folder Google Drive (' + (meta.mimeType || 'unknown') + ').'
      };
    }

    const caps = meta.capabilities || {};
    const canEdit = Boolean(caps.canAddChildren || caps.canEdit);
    const folderUrl = 'https://drive.google.com/drive/folders/' + folderId;
    return {
      ok: true,
      folderId: folderId,
      folderName: String(meta.name || 'Folder Tanpa Nama'),
      folderUrl: folderUrl,
      canEdit: canEdit,
      message: canEdit
        ? 'Folder valid & akses Editor aktif. Siap digunakan untuk penyimpanan dan migrasi.'
        : 'Folder ditemukan, tetapi akun script belum memiliki akses Editor (hanya Lihat/Komentar).'
    };
  } catch (err) {
    return {
      ok: false,
      folderId: folderId,
      folderName: '',
      folderUrl: 'https://drive.google.com/drive/folders/' + folderId,
      canEdit: false,
      message: 'Gagal memeriksa folder: ' + err.message
    };
  }
}

function saveTargetDriveFolder(folderInput) {
  const props = PropertiesService.getScriptProperties();
  const raw = String(folderInput || '').trim();
  if (!raw) {
    props.deleteProperty(PROP_TARGET_FOLDER_ID);
    return getAppBootstrapData('ADK');
  }
  const check = checkTargetDriveFolder(raw);
  if (!check.ok || !check.canEdit) {
    throw new Error(check.message || 'Folder tidak valid atau belum memiliki akses Editor.');
  }
  props.setProperty(PROP_TARGET_FOLDER_ID, check.folderId);
  // Pastikan subfolder bulan terbaru langsung siap
  getOrCreateMonthFolder_();
  return getAppBootstrapData('ADK');
}

function isSlikAttachmentFile_(file) {
  const mime = String(file.getMimeType() || '').toLowerCase();
  if (mime.indexOf('application/vnd.google-apps.') === 0) return false;
  const name = String(file.getName() || '').toUpperCase();
  if (/^(KTP|BERKAS_SLIK|PERMOHONAN|AKTA|KK|LAMPIRAN)_/.test(name)) return true;
  if (mime.indexOf('image/') === 0 || mime === 'application/pdf') return true;
  return false;
}

function getOrCreateSubfolderByName_(parentFolder, name) {
  const clean = String(name || '').trim();
  const iter = parentFolder.getFoldersByName(clean);
  return iter.hasNext() ? iter.next() : parentFolder.createFolder(clean);
}

function migrateAttachmentsToFolder(folderInput) {
  const check = checkTargetDriveFolder(folderInput);
  if (!check.ok || !check.canEdit) {
    throw new Error(check.message || 'Folder tujuan tidak valid atau belum memiliki akses Editor.');
  }

  const destId = check.folderId;
  const destRoot = DriveApp.getFolderById(destId);
  const currentMonth = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM');
  // Pastikan subfolder bulan terbaru sudah ada di folder tujuan
  getOrCreateSubfolderByName_(destRoot, currentMonth);

  // Simpan folder tujuan baru sebagai default aktif untuk upload berikutnya
  PropertiesService.getScriptProperties().setProperty(PROP_TARGET_FOLDER_ID, destId);

  let movedCount = 0;
  let copiedCount = 0;
  let skippedCount = 0;
  let failedCount = 0;
  const errors = [];
  const copiedMap = {};
  const monthFolderCache = {};

  function getDestMonthFolder(label) {
    const key = /^\d{4}-\d{2}$/.test(label) ? label : currentMonth;
    if (!monthFolderCache[key]) {
      monthFolderCache[key] = getOrCreateSubfolderByName_(destRoot, key);
    }
    return monthFolderCache[key];
  }

  function processFolder(srcFolder, monthLabel) {
    if (!srcFolder) return;
    const srcId = srcFolder.getId();
    if (srcId === destId) return; // Hindari loop jika folder tujuan berada di dalam folder lama

    const files = srcFolder.getFiles();
    while (files.hasNext()) {
      const file = files.next();
      try {
        if (!isSlikAttachmentFile_(file)) {
          skippedCount++;
          continue;
        }
        const destSub = getDestMonthFolder(monthLabel);
        const fName = file.getName();
        // Hindari duplikat jika file dengan nama sama sudah pernah dimigrasi
        const existing = destSub.getFilesByName(fName);
        if (existing.hasNext()) {
          skippedCount++;
          continue;
        }
        try {
          file.moveTo(destSub);
          movedCount++;
        } catch (moveErr) {
          // Fallback lintas akun jika moveTo ditolak karena perbedaan pemilik (owner)
          const oldId = file.getId();
          const copied = file.makeCopy(fName, destSub);
          try {
            copied.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          } catch (shareErr) {}
          copiedMap[oldId] = { newId: copied.getId(), newUrl: copied.getUrl() };
          copiedCount++;
        }
      } catch (fileErr) {
        failedCount++;
        if (errors.length < 5) {
          errors.push(file.getName() + ': ' + fileErr.message);
        }
      }
    }

    const subFolders = srcFolder.getFolders();
    while (subFolders.hasNext()) {
      const sf = subFolders.next();
      if (sf.getId() === destId) continue;
      const sfName = String(sf.getName() || '').trim();
      const nextLabel = /^\d{4}-\d{2}$/.test(sfName) ? sfName : monthLabel;
      processFolder(sf, nextLabel);
    }
  }

  const rootIter = DriveApp.getFoldersByName(FOLDER_LAMPIRAN);
  let foundAnyRoot = false;
  while (rootIter.hasNext()) {
    foundAnyRoot = true;
    processFolder(rootIter.next(), currentMonth);
  }

  // Perbarui tautan di DB_MONITORING jika ada file yang disalin (fallback lintas akun)
  const copiedIds = Object.keys(copiedMap);
  if (copiedIds.length > 0) {
    try {
      const appSs = getOrCreateGariSlikAppSs_();
      const db = getOrCreateDbSheet_(appSs);
      const last = db.getLastRow();
      if (last >= 2) {
        const numRows = last - 1;
        const range = db.getRange(2, 8, numRows, 9); // Col H (8) s.d. Col P (16)
        const vals = range.getValues();
        let changed = false;
        for (let i = 0; i < vals.length; i++) {
          const oldFileId = String(vals[i][1] || '').trim(); // Col I
          if (oldFileId && copiedMap[oldFileId]) {
            vals[i][0] = copiedMap[oldFileId].newUrl;
            vals[i][1] = copiedMap[oldFileId].newId;
            changed = true;
          }
          const pdfUrl = String(vals[i][8] || '').trim(); // Col P
          if (pdfUrl && pdfUrl !== '-') {
            for (let k = 0; k < copiedIds.length; k++) {
              if (pdfUrl.indexOf(copiedIds[k]) !== -1) {
                vals[i][8] = copiedMap[copiedIds[k]].newUrl;
                changed = true;
                break;
              }
            }
          }
        }
        if (changed) range.setValues(vals);
      }
    } catch (dbErr) {
      if (errors.length < 5) errors.push('Update DB_MONITORING: ' + dbErr.message);
    }
  }

  return {
    ok: true,
    foundSourceFolder: foundAnyRoot,
    folderId: destId,
    folderName: check.folderName,
    folderUrl: check.folderUrl,
    currentMonth: currentMonth,
    movedCount: movedCount,
    copiedCount: copiedCount,
    skippedCount: skippedCount,
    failedCount: failedCount,
    errors: errors,
    bootstrap: getAppBootstrapData('ADK')
  };
}

function getOrCreateMonthFolder_() {
  const props = PropertiesService.getScriptProperties();
  const customId = String(props.getProperty(PROP_TARGET_FOLDER_ID) || '').trim();
  let root;
  if (customId) {
    try {
      root = DriveApp.getFolderById(customId);
    } catch (err) {
      throw new Error('Folder penyimpanan tujuan tidak dapat diakses (' + err.message + '). Cek kembali link folder di menu Pengaturan.');
    }
  } else {
    const rootIter = DriveApp.getFoldersByName(FOLDER_LAMPIRAN);
    root = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder(FOLDER_LAMPIRAN);
  }
  const monthName = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM');
  const subIter = root.getFoldersByName(monthName);
  return subIter.hasNext() ? subIter.next() : root.createFolder(monthName);
}

// 8. AMBIL KONTEN TAB REKAP SLIK (iDeb)
function getSlikRekapHtml() {
  return HtmlService.createHtmlOutputFromFile('Slikrekap').getContent();
}

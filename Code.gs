// ============================================================================
// GARI SLIK — FULL GOOGLE APPS SCRIPT (Code.gs)
// Spreadsheet Aplikasi : GARI SLIK (DB_MONITORING & Pengaturan)
// Spreadsheet Login    : 1W1-NRQdacfBkkXUjxsO3BK286MDz7HNJD0JDgOegRDs
// Spreadsheet Target   : 1bvz4zzV6Bz--gX2Mfs1m8PbVX7j6XeSB (bisa diganti di UI)
// ============================================================================

const LOGIN_SPREADSHEET_ID = '1W1-NRQdacfBkkXUjxsO3BK286MDz7HNJD0JDgOegRDs';
const DEFAULT_TARGET_SS_ID = '1bvz4zzV6Bz--gX2Mfs1m8PbVX7j6XeSB';
const DEFAULT_TARGET_GID = 1297661104;
const FOLDER_LAMPIRAN = 'GARI_SLIK_LAMPIRAN_KTP';
const DB_SHEET_NAME = 'DB_MONITORING';
const PROP_SERVER_KEY = 'ARDINAKA_SERVER_KEY';
const PROP_TARGET_SS_ID = 'TARGET_SPREADSHEET_ID';
const PROP_CUSTOM_AOS = 'CUSTOM_AO_LIST';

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

// 1. AUTENTIKASI LOGIN DARI SPREADSHEET USER
function loginUser(username, password) {
  const uname = String(username || '').trim();
  const pass = String(password || '').trim();
  if (!uname || !pass) {
    throw new Error('Username dan Password wajib diisi.');
  }

  const loginSs = SpreadsheetApp.openById(LOGIN_SPREADSHEET_ID);
  const sheet = loginSs.getSheets()[0];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error('Data user di spreadsheet login kosong.');

  const rows = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  for (let i = 0; i < rows.length; i++) {
    const [userId, namaUser, colUsername, colPassword, roleAccess, statusAkun, keterangan] = rows[i];
    if (String(colUsername).trim() === uname && String(colPassword).trim() === pass) {
      if (String(statusAkun).trim().toLowerCase() !== 'aktif') {
        throw new Error('Akun Anda berstatus non-aktif (' + statusAkun + ').');
      }
      return {
        status: 'ok',
        user: {
          userId: String(userId).trim(),
          namaUser: String(namaUser).trim(),
          username: String(colUsername).trim(),
          role: String(roleAccess).trim(),
          keterangan: String(keterangan).trim()
        }
      };
    }
  }
  throw new Error('Username atau Password tidak sesuai.');
}

// 2. BOOTSTRAP DATA: GARI SLIK DB + TARGET REGISTER SLIK SHEETS + CUSTOM AO
function getAppBootstrapData() {
  const appSs = getOrCreateGariSlikAppSs_();
  const props = PropertiesService.getScriptProperties();
  const targetSsId = props.getProperty(PROP_TARGET_SS_ID) || DEFAULT_TARGET_SS_ID;
  const hasServerKey = Boolean(props.getProperty(PROP_SERVER_KEY));

  let customAos = [];
  try {
    customAos = JSON.parse(props.getProperty(PROP_CUSTOM_AOS) || '[]');
    if (!Array.isArray(customAos)) customAos = [];
  } catch (e) {
    customAos = [];
  }

  // Ambil DB_MONITORING dari file aplikasi GARI SLIK
  const db = getOrCreateDbSheet_(appSs);
  const dbLast = db.getLastRow();
  let dbRecords = [];
  if (dbLast > 1) {
    const startRow = Math.max(2, dbLast - 99);
    const vals = db.getRange(startRow, 1, dbLast - startRow + 1, 11).getValues();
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
      status: String(r[10])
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
      return {
        name: s.getName(),
        gid: s.getSheetId(),
        lastRow: currentLastRow,
        lastNomor: lastNomor
      };
    });
  } catch (err) {
    targetInfo.errorMsg = 'Tidak bisa membuka Spreadsheet Target (' + err.message + '). Jika file masih .xlsx, buka di Google Sheets lalu klik File > Simpan sebagai Google Spreadsheet, lalu tempel link barunya di Pengaturan.';
  }

  const usedBytes = DriveApp.getStorageUsed();
  const limitBytes = DriveApp.getStorageLimit();

  return {
    appSsName: appSs.getName(),
    appSsUrl: appSs.getUrl(),
    defaultGid: DEFAULT_TARGET_GID,
    targetInfo: targetInfo,
    dbRecords: dbRecords,
    customAos: customAos,
    hasServerKey: hasServerKey,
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

// 3. SIMPAN TARGET SPREADSHEET LINK / ID & KUNCI ARDINAKA SERVER
function updateAppSettings(targetLinkOrId, serverKey) {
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
      throw new Error('Link/ID Spreadsheet Target tidak valid atau bukan Google Spreadsheet (' + cleanId + '). Pastikan formatnya Google Spreadsheet (bukan .xlsx atau link folder).');
    }
  }
  if (serverKey !== null && serverKey !== undefined) {
    const cleanKey = String(serverKey).trim().replace(/^["']|["']$/g, '');
    if (cleanKey) {
      props.setProperty(PROP_SERVER_KEY, cleanKey);
    }
  }
  return getAppBootstrapData();
}

// 4. PEMBACAAN KTP VIA ARDINAKA DIGITAL SERVER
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

  const endpoint = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=' + encodeURIComponent(apiKey);
  const prompt = `Ekstrak semua KTP Indonesia yang terlihat pada gambar ini (bisa 1 KTP atau 2 KTP sekaligus dalam 1 foto).
PERHATIAN KONDISI FOTO:
- Foto bisa dalam posisi miring atau vertikal/terputar 90 derajat, 180 derajat, atau 270 derajat.
- Foto bisa berupa fotokopi hitam-putih (B/W), berbayang, kontras rendah, atau foto dari layar HP/monitor (bergaris moire).
- Validasi silang 16 digit NIK dengan tanggal lahir & jenis kelamin: pada KTP Indonesia, digit ke-7 sampai ke-12 adalah DDMMYY (untuk PEREMPUAN, DD ditambah 40). Pastikan angka 0/6/8/9/1/7 dibaca akurat sesuai validasi silang tersebut.

Kembalikan HANYA JSON array valid tanpa markdown, dengan format:
[
  {
    "nik": "16 digit angka saja",
    "nama": "NAMA HURUF KAPITAL",
    "tempatLahir": "KOTA/KABUPATEN HURUF KAPITAL",
    "tglLahir": "DD-MM-YYYY",
    "jenisKelamin": "LAKI-LAKI atau PEREMPUAN",
    "ibuKandung": "",
    "npwp": ""
  }
]`;

  const response = UrlFetchApp.fetch(endpoint, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify({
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
    })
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
    throw new Error('Ardinaka Digital Server merespons kode ' + statusCode + (detail ? ' — ' + detail : ''));
  }

  const json = JSON.parse(rawBody);
  const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '[]';
  const cleaned = rawText.replace(/```json|```/g, '').trim();
  const parsed = JSON.parse(cleaned);
  if (!Array.isArray(parsed) || !parsed.length) {
    throw new Error('Tidak ada data KTP yang terdeteksi.');
  }

  return parsed.map(x => ({
    nik: String(x.nik || '').replace(/\D/g, '').slice(0, 16),
    nama: String(x.nama || '').toUpperCase().trim(),
    tempatLahir: String(x.tempatLahir || '').toUpperCase().trim(),
    tglLahir: String(x.tglLahir || '').trim(),
    jenisKelamin: String(x.jenisKelamin || '').toUpperCase().includes('PEREMPUAN') ? 'PEREMPUAN' : 'LAKI-LAKI',
    ibuKandung: String(x.ibuKandung || '').toUpperCase().trim(),
    npwp: String(x.npwp || '').trim()
  }));
}

// 5. BUAT SHEET BARU DI TARGET SPREADSHEET DENGAN TEMPLATE PERSIS LAMPIRAN
function createNewSlikSheet(sheetName) {
  const props = PropertiesService.getScriptProperties();
  const targetSsId = props.getProperty(PROP_TARGET_SS_ID) || DEFAULT_TARGET_SS_ID;
  const targetSs = SpreadsheetApp.openById(targetSsId);

  const newName = String(sheetName || '').trim().toUpperCase();
  if (!newName) throw new Error('Nama sheet tidak boleh kosong.');
  if (targetSs.getSheetByName(newName)) throw new Error('Sheet "' + newName + '" sudah ada.');

  const newSheet = targetSs.insertSheet(newName);

  // Template Persis Lampiran: Baris 1-3 Dusty Mauve (#d5a6bd), Border Hitam, Bold Centered
  newSheet.getRange(1, 1, 3, 13).setBackground('#d5a6bd');
  newSheet.getRange(1, 1, 2, 1).setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  newSheet.getRange(1, 2, 2, 12).merge().setBorder(true, true, true, true, false, false, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  const headers = [[
    'nomor', 'NO REGISTER', 'tanggal', 'NAMA AO', 'NIK', 'NAMA',
    'IBU KANDUNG', 'JENIS KELAMIN', 'TEMPAT LAHIR', 'TGL LAHIR',
    'NPWP', 'NAMA AO', 'PERUNTUKAN INFORMASI DEBITUR'
  ]];
  newSheet.getRange(3, 1, 1, 13)
    .setValues(headers)
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  newSheet.setRowHeight(3, 28);
  newSheet.setFrozenRows(3);

  const widths = [75, 230, 95, 95, 155, 210, 175, 115, 145, 105, 115, 95, 240];
  widths.forEach((w, idx) => newSheet.setColumnWidth(idx + 1, w));

  return { name: newSheet.getName(), gid: newSheet.getSheetId(), lastRow: 3, lastNomor: 0 };
}

// 6. SUBMIT BARIS KE TARGET SPREADSHEET + LAMPIRAN DRIVE + DB_MONITORING GARI SLIK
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

  // Simpan Lampiran KTP ke Google Drive
  let fileUrl = '-';
  let fileId = '';
  let sizeKb = 0;
  if (payload.imageBase64) {
    const folder = getOrCreateMonthFolder_();
    const bytes = Utilities.base64Decode(payload.imageBase64);
    const firstNama = String(rows[0].nama || 'KTP').replace(/[^A-Z0-9]/gi, '_');
    const fileName = 'KTP_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss') + '_' + firstNama + '.jpg';
    const blob = Utilities.newBlob(bytes, 'image/jpeg', fileName);
    const savedFile = folder.createFile(blob);
    savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileUrl = savedFile.getUrl();
    fileId = savedFile.getId();
    sizeKb = Math.round(bytes.length / 1024);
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

  let lastNomor = currentLastRow > 3 ? (Number(sheet.getRange(currentLastRow, 1).getValue()) || 0) : 0;
  const db = getOrCreateDbSheet_(appSs);
  const nowStr = Utilities.formatDate(new Date(), 'GMT+7', 'yyyy-MM-dd HH:mm:ss');
  const operatorName = String(payload.operator || 'User').trim();
  const inserted = [];

  rows.forEach((item) => {
    lastNomor += 1;
    const targetRow = currentLastRow + 1;
    currentLastRow = targetRow;

    const ao = String(payload.namaAo || '').trim();
    const nama = String(item.nama || '').trim().toUpperCase();
    const noRegText = '065/BTM/199/KRD/' + lastNomor + '/' + ao + '/' + nama;
    const formulaNoReg = '="065/BTM/199/KRD/"&A' + targetRow + '&"/"&D' + targetRow + '&"/"&F' + targetRow;

    const range = sheet.getRange(targetRow, 1, 1, 13);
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
      String(payload.tujuan || 'PENGAJUAN KREDIT').toUpperCase()
    ]]);
    range.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);

    db.appendRow([
      nowStr,
      operatorName,
      sheet.getName(),
      noRegText,
      ao,
      "'" + String(item.nik || '').trim(),
      nama,
      fileUrl,
      fileId,
      sizeKb,
      fileId ? 'AKTIF' : 'TANPA FOTO'
    ]);

    inserted.push({ row: targetRow, nomor: lastNomor, noRegister: noRegText, nama: nama, fileUrl: fileUrl });
  });

  return {
    status: 'success',
    sheetName: sheet.getName(),
    lastRow: currentLastRow,
    inserted: inserted,
    fileUrl: fileUrl,
    nextNomor: lastNomor + 1
  };
}

// 7. HAPUS LAMPIRAN FOTO DI GOOGLE DRIVE
function deleteDriveAttachment(fileId, rowIndex) {
  if (fileId) {
    try { DriveApp.getFileById(String(fileId)).setTrashed(true); } catch (e) {}
  }
  if (rowIndex) {
    const appSs = getOrCreateGariSlikAppSs_();
    const db = getOrCreateDbSheet_(appSs);
    db.getRange(Number(rowIndex), 11).setValue('DIHAPUS');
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
    db.getRange(1, 1, 1, 11).setValues([[
      'TIMESTAMP', 'OPERATOR LOGIN', 'SHEET TUJUAN', 'NO REGISTER', 'NAMA AO',
      'NIK', 'NAMA', 'LINK LAMPIRAN KTP', 'FILE ID', 'UKURAN (KB)', 'STATUS FOTO'
    ]]).setFontWeight('bold');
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

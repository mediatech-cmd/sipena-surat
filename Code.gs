/**
 * ============================================================================
 * BACKEND GOOGLE APPS SCRIPT - SIPENA (SISTEM PENOMORAN ADMINISTRASI)
 * Pola Penomoran : {NO}/DST/UN21.6/{KodeHuruf}.{KodeAngka}/{THN}
 * Counter Surat (001, 002, ...), SK (001, 002, ...), dan Sertifikat (001, 002, ...) terpisah per tahun.
 * Mendukung:
 * 1. Mode Web App langsung (doGet -> Index.html + google.script.run)
 * 2. Mode API Hybrid (doPost JSON) untuk hosting statis (anti error multi-akun)
 * 3. Generate Sertifikat PDF otomatis dari template Google Slides
 * ============================================================================
 */

// Opsional: Isi ID Spreadsheet jika script standalone. Biarkan kosong jika Container-Bound.
const SPREADSHEET_ID = '';
const APP_TIMEZONE = 'Asia/Jakarta';
const ID_HOLIDAY_CALENDAR_IDS = [
  'id.indonesian#holiday@group.v.calendar.google.com',
  'en.indonesian#holiday@group.v.calendar.google.com'
];

// Mengambil Spreadsheet aktif tempat script terikat
function getDbSpreadsheet() {
  return SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Menyajikan antarmuka Web App (Index.html) atau ping endpoint
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'ping') {
    return ContentService.createTextOutput(
      JSON.stringify({ success: true, app: 'SIPENA', timestamp: new Date().toISOString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('SIPENA | Sistem Penomoran Administrasi')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * ENDPOINT API JSON (doPost) - Solusi permanen error Google Drive multi-akun
 * Dipanggil melalui fetch() dari frontend yang di-host di GitHub Pages / Vercel / Netlify
 * dengan credentials: 'omit' dan Content-Type: 'text/plain;charset=utf-8'.
 */
function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const request = JSON.parse(rawBody);
    const action = request.action || '';
    const payload = request.payload || {};
    let result;

    switch (action) {
      case 'getInitialAppData':
        result = getInitialAppData();
        break;
      case 'verifyAdminLogin':
      case 'verifyUserLogin':
        result = verifyAdminLogin(payload.username, payload.password);
        break;
      case 'changeOwnPassword':
        result = changeOwnPassword(payload);
        break;
      case 'saveUserAccount':
        result = saveUserAccount(payload);
        break;
      case 'updateUserAccount':
        result = updateUserAccount(payload);
        break;
      case 'deleteUserAccountById':
        result = deleteUserAccountById(payload.id, payload.actorRole);
        break;
      case 'generateNomorDokumen':
        result = generateNomorDokumen(payload);
        break;
      case 'saveKlasifikasi':
        result = saveKlasifikasi(payload);
        break;
      case 'updateKlasifikasi':
        result = updateKlasifikasi(payload);
        break;
      case 'deleteKlasifikasiById':
        result = deleteKlasifikasiById(payload.id);
        break;
      case 'updateTransaksiNomor':
        result = updateTransaksiNomor(payload);
        break;
      case 'cancelTransaksiNomor':
        result = cancelTransaksiNomor(payload.id);
        break;
      case 'saveSystemSettings':
        result = saveSystemSettings(payload);
        break;
      case 'testCertificateTemplate':
        result = testCertificateTemplate(payload.slideIdOrUrl);
        break;
      case 'generateCertificatePdf':
        result = generateCertificatePdf(payload);
        break;
      case 'uploadDocumentArchive':
        result = uploadDocumentArchive(payload);
        break;
      case 'saveOperator':
        result = saveOperator(payload);
        break;
      case 'updateOperator':
        result = updateOperator(payload);
        break;
      case 'deleteOperatorById':
        result = deleteOperatorById(payload.id);
        break;
      case 'claimReservedNumber':
        result = claimReservedNumber(payload);
        break;
      case 'createManualReservedNumbers':
        result = createManualReservedNumbers(payload);
        break;
      case 'installDailyReserveTrigger':
        result = installDailyReserveTrigger();
        break;
      case 'checkHolidayStatus':
        result = checkHolidayStatus(payload);
        break;
      default:
        result = { success: false, message: 'Aksi API tidak dikenali: ' + action };
    }

    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, message: 'API Error: ' + err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Memastikan semua sheet database sudah dibuat (Auto Self-Healing)
 * Di-cache selama 6 jam via CacheService agar request CRUD & generate nomor tidak lambat.
 */
function ensureDatabaseReady(ssOpt) {
  const ss = ssOpt || getDbSpreadsheet();
  const cache = CacheService.getScriptCache();
  if (cache && cache.get('SIPENA_DB_READY_V6') === '1') {
    return ss;
  }
  if (
    !ss.getSheetByName('Users') ||
    !ss.getSheetByName('Klasifikasi_Surat') ||
    !ss.getSheetByName('Transaksi_Nomor') ||
    !ss.getSheetByName('Log_SK') ||
    !ss.getSheetByName('Daftar_Operator')
  ) {
    setupDatabase();
  } else {
    migrateUsersAndOperatorsOnce(ss);
  }
  if (cache) {
    try { cache.put('SIPENA_DB_READY_V6', '1', 21600); } catch (e) {}
  }
  return ss;
}

/**
 * Mencari nomor baris (1-based) berdasarkan ID di kolom A saja (jauh lebih cepat dari getDataRange)
 */
function findRowIndexById(sheet, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const needle = String(targetId);
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === needle) {
      return i + 2;
    }
  }
  return -1;
}

function ensureSheetMinColumns(sheet, minCols) {
  if (!sheet) return;
  const currentCols = sheet.getMaxColumns();
  if (currentCols < minCols) {
    sheet.insertColumnsAfter(currentCols, minCols - currentCols);
  }
}

/**
 * FUNGSI INISIALISASI DATABASE OTOMATIS
 * Jalankan fungsi ini satu kali di Apps Script Editor sebelum Deployment,
 * atau akan dijalankan otomatis saat aplikasi pertama kali diakses.
 */
function setupDatabase() {
  const ss = getDbSpreadsheet();

  // 1. Sheet Users (Akun Login: Operator, Admin, Super Admin)
  let sheetUsers = ss.getSheetByName('Users');
  if (!sheetUsers) {
    sheetUsers = ss.insertSheet('Users');
    sheetUsers.appendRow(['ID_User', 'Username', 'Password', 'Nama_Lengkap', 'Role', 'Status', 'Unit_Jabatan']);
    sheetUsers.getRange('A1:G1').setFontWeight('bold').setBackground('#EFEDF8');
    sheetUsers.getRange('A:G').setNumberFormat('@');
    // Akun Super Admin Default
    sheetUsers.appendRow(['USR-01', 'admin', 'admin2026', 'Administrator Utama', 'Super Admin', 'Aktif', 'Administrator Sistem']);
  } else {
    ensureSheetMinColumns(sheetUsers, 7);
    if (sheetUsers.getLastRow() >= 1 && !String(sheetUsers.getRange('G1').getValue()).trim()) {
      sheetUsers.getRange('G1').setValue('Unit_Jabatan').setFontWeight('bold').setBackground('#EFEDF8');
    }
    sheetUsers.getRange('A:G').setNumberFormat('@');
  }

  // 2. Sheet Klasifikasi_Surat ({KodeHuruf} & {KodeAngka})
  let sheetKlasifikasi = ss.getSheetByName('Klasifikasi_Surat');
  if (!sheetKlasifikasi) {
    sheetKlasifikasi = ss.insertSheet('Klasifikasi_Surat');
    sheetKlasifikasi.appendRow(['ID_Klasifikasi', 'Kode_Huruf', 'Kode_Angka', 'Keterangan']);
    sheetKlasifikasi.getRange('A1:D1').setFontWeight('bold').setBackground('#EFEDF8');
    sheetKlasifikasi.getRange('A:D').setNumberFormat('@');
    // Data Awal Kode Klasifikasi (gunakan petik tunggal agar leading zero dan titik tidak terformat tanggal)
    sheetKlasifikasi.appendRow(['KLS-01', 'AK', "'01", 'Bidang Akademik & Kemahasiswaan']);
    sheetKlasifikasi.appendRow(['KLS-02', 'KU', "'02", 'Bidang Keuangan & Perencanaan']);
    sheetKlasifikasi.appendRow(['KLS-03', 'KP', "'03", 'Bidang Kepegawaian & SDM']);
    sheetKlasifikasi.appendRow(['KLS-04', 'UM', "'04", 'Umum, Perlengkapan & Rumah Tangga']);
  } else {
    sheetKlasifikasi.getRange('A:D').setNumberFormat('@');
  }

  // 3. Sheet Transaksi_Nomor (Master log gabungan, counter dihitung terpisah per jenis)
  let sheetTransaksi = ss.getSheetByName('Transaksi_Nomor');
  if (!sheetTransaksi) {
    sheetTransaksi = ss.insertSheet('Transaksi_Nomor');
    sheetTransaksi.appendRow([
      'ID_Transaksi',
      'Nomor_Lengkap',
      'Nomor_Urut',
      'Jenis',
      'Kode_Klasifikasi',
      'Perihal',
      'Tujuan',
      'Tanggal_Dokumen',
      'Pemohon',
      'Status',
      'Timestamp',
      'Peran',
      'File_Arsip_Url',
      'File_Arsip_Name',
      'Detail_Sertifikat'
    ]);
    sheetTransaksi.getRange('A1:O1').setFontWeight('bold').setBackground('#EFEDF8');
    sheetTransaksi.getRange('A:O').setNumberFormat('@');
  } else {
    ensureSheetMinColumns(sheetTransaksi, 15);
    if (sheetTransaksi.getLastRow() >= 1) {
      if (!String(sheetTransaksi.getRange('L1').getValue()).trim()) {
        sheetTransaksi.getRange('L1').setValue('Peran').setFontWeight('bold').setBackground('#EFEDF8');
      }
      if (!String(sheetTransaksi.getRange('M1').getValue()).trim()) {
        sheetTransaksi.getRange('M1').setValue('File_Arsip_Url').setFontWeight('bold').setBackground('#EFEDF8');
      }
      if (!String(sheetTransaksi.getRange('N1').getValue()).trim()) {
        sheetTransaksi.getRange('N1').setValue('File_Arsip_Name').setFontWeight('bold').setBackground('#EFEDF8');
      }
      if (!String(sheetTransaksi.getRange('O1').getValue()).trim()) {
        sheetTransaksi.getRange('O1').setValue('Detail_Sertifikat').setFontWeight('bold').setBackground('#EFEDF8');
      }
    }
    sheetTransaksi.getRange('A:O').setNumberFormat('@');
  }

  // 3B. Sheet Log_Surat, Log_SK & Log_Sertifikat (Tab terpisah otomatis per jenis)
  let sheetLogSurat = ss.getSheetByName('Log_Surat');
  if (!sheetLogSurat) {
    sheetLogSurat = ss.insertSheet('Log_Surat');
    sheetLogSurat.appendRow(['No_Urut', 'Nomor_Surat', 'Kode_Klasifikasi', 'Perihal', 'Tujuan', 'Tanggal', 'Pemohon', 'Status']);
    sheetLogSurat.getRange('A1:H1').setFontWeight('bold').setBackground('#EFEBF9');
    sheetLogSurat.getRange('A:H').setNumberFormat('@');
  }

  let sheetLogSk = ss.getSheetByName('Log_SK');
  if (!sheetLogSk) {
    sheetLogSk = ss.insertSheet('Log_SK');
    sheetLogSk.appendRow(['No_Urut', 'Nomor_SK', 'Kode_Klasifikasi', 'Perihal', 'Tujuan', 'Tanggal', 'Pemohon', 'Status']);
    sheetLogSk.getRange('A1:H1').setFontWeight('bold').setBackground('#E6F6F2');
    sheetLogSk.getRange('A:H').setNumberFormat('@');
  }

  let sheetLogSertifikat = ss.getSheetByName('Log_Sertifikat');
  if (!sheetLogSertifikat) {
    sheetLogSertifikat = ss.insertSheet('Log_Sertifikat');
    sheetLogSertifikat.appendRow(['No_Urut', 'Nomor_Sertifikat', 'Kode_Klasifikasi', 'Nama_Kegiatan', 'Penerima', 'Tanggal', 'Pemohon', 'Status']);
    sheetLogSertifikat.getRange('A1:H1').setFontWeight('bold').setBackground('#FDECE7');
    sheetLogSertifikat.getRange('A:H').setNumberFormat('@');
  }

  // 4. Sheet Pengaturan_Sistem (Nama Aplikasi, Subjudul, Logo Base64, Template Sertifikat, Folder Arsip)
  let sheetSettings = ss.getSheetByName('Pengaturan_Sistem');
  if (!sheetSettings) {
    sheetSettings = ss.insertSheet('Pengaturan_Sistem');
    sheetSettings.appendRow(['Key', 'Value']);
    sheetSettings.getRange('A1:B1').setFontWeight('bold').setBackground('#EFEDF8');
    sheetSettings.appendRow(['appName', 'SIPENA']);
    sheetSettings.appendRow(['appSubtitle', 'Sistem Penomoran Administrasi']);
    sheetSettings.appendRow(['logoDataUrl', '']);
    sheetSettings.appendRow(['certTemplateSlideId', '']);
    sheetSettings.appendRow(['certOutputFolderId', '']);
    sheetSettings.appendRow(['docArchiveFolderId', '']);
  } else {
    const sData = sheetSettings.getDataRange().getValues();
    const hasDocArchiveKey = sData.some((r, idx) => idx >= 1 && String(r[0]) === 'docArchiveFolderId');
    if (!hasDocArchiveKey) {
      sheetSettings.appendRow(['docArchiveFolderId', '']);
    }
  }

  // 5. Sheet Daftar_Operator (Daftar nama staff/operator pengambil nomor)
  let sheetOperators = ss.getSheetByName('Daftar_Operator');
  if (!sheetOperators) {
    sheetOperators = ss.insertSheet('Daftar_Operator');
    sheetOperators.appendRow(['ID_Operator', 'Nama_Operator', 'Unit_Jabatan', 'Status']);
    sheetOperators.getRange('A1:D1').setFontWeight('bold').setBackground('#EFEDF8');
    sheetOperators.getRange('A:D').setNumberFormat('@');
  } else {
    sheetOperators.getRange('A:D').setNumberFormat('@');
  }

  // Hapus Sheet1 default jika masih kosong dan ada sheet lain
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  // Siapkan folder arsip Google Drive otomatis (beserta subfolder tahun berjalan)
  SpreadsheetApp.flush();
  try {
    const yearFolder = getOrCreateArchiveFolder(ss, new Date().getFullYear());
    Logger.log('Folder Arsip Drive siap: ' + yearFolder.getUrl());
  } catch (driveErr) {
    Logger.log('GAGAL membuat folder arsip Google Drive: ' + driveErr.toString());
    return 'Setup Sheet berhasil, namun gagal membuat folder Drive: ' + driveErr.toString();
  }

  migrateUsersAndOperatorsOnce(ss);

  // Tandai database siap di cache selama 6 jam
  try {
    CacheService.getScriptCache().put('SIPENA_DB_READY_V6', '1', 21600);
  } catch (e) {}

  return 'Setup Database Berhasil!';
}

/**
 * Helper deduplikasi baris ganda di sheet Users berdasarkan Username / Nama_Lengkap.
 * Prioritas baris yang dipertahankan: USR-01 > role bukan 'Operator' > password sudah diubah (!== 'sipena2026') > baris pertama.
 */
function deduplicateUsersSheet(sheetUsers) {
  if (!sheetUsers) return { removedCount: 0, rows: [] };
  ensureSheetMinColumns(sheetUsers, 7);
  const uLastRow = sheetUsers.getLastRow();
  if (uLastRow < 2) return { removedCount: 0, rows: [] };

  const uData = sheetUsers.getRange(2, 1, uLastRow - 1, 7).getValues();
  const scored = uData.map((row, idx) => {
    const id = String(row[0] || '').trim();
    const uname = String(row[1] || '').trim().toLowerCase();
    const pass = String(row[2] || '').trim();
    const nama = String(row[3] || '').trim().toLowerCase();
    const role = String(row[4] || '').trim();

    let priority = 0;
    if (id === 'USR-01') priority += 100;
    if (role && role !== 'Operator') priority += 10;
    if (pass && pass !== 'sipena2026') priority += 5;

    return { row, idx, id, uname, nama, priority };
  });

  // Pilih pemenang berdasarkan prioritas tertinggi lalu indeks paling awal
  const byPriority = scored.slice().sort((a, b) => {
    if (b.priority !== a.priority) return b.priority - a.priority;
    return a.idx - b.idx;
  });

  const seenUsernames = {};
  const seenNames = {};
  const keptIndices = {};
  let removedCount = 0;

  for (let i = 0; i < byPriority.length; i++) {
    const item = byPriority[i];
    const hasDupUser = item.uname && seenUsernames[item.uname];
    const hasDupName = item.nama && seenNames[item.nama];
    if (hasDupUser || hasDupName) {
      removedCount++;
      continue;
    }
    if (item.uname) seenUsernames[item.uname] = true;
    if (item.nama) seenNames[item.nama] = true;
    keptIndices[item.idx] = true;
  }

  const cleanRows = [];
  for (let j = 0; j < uData.length; j++) {
    if (keptIndices[j]) {
      cleanRows.push(uData[j]);
    }
  }

  if (removedCount > 0) {
    if (cleanRows.length > 0) {
      sheetUsers.getRange(2, 1, cleanRows.length, 7).setValues(cleanRows);
    }
    const newEndRow = cleanRows.length + 1;
    const rowsToDelete = uLastRow - newEndRow;
    if (rowsToDelete > 0) {
      sheetUsers.deleteRows(newEndRow + 1, rowsToDelete);
    }
  }

  return { removedCount: removedCount, rows: cleanRows };
}

/**
 * Fungsi manual opsional dari Apps Script Editor untuk membersihkan user ganda sewaktu-waktu.
 */
function cleanupDuplicateUsers() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = getDbSpreadsheet();
    const sheetUsers = ss.getSheetByName('Users');
    if (!sheetUsers) {
      return { success: false, message: 'Sheet Users tidak ditemukan.' };
    }
    const result = deduplicateUsersSheet(sheetUsers);
    return {
      success: true,
      removedCount: result.removedCount,
      remainingUsers: result.rows.length
    };
  } catch (e) {
    return { success: false, message: 'Gagal membersihkan user duplikat: ' + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Migrasi satu kali (permanen via PropertiesService + Double-Checked Locking):
 * 1. Deduplikasi baris ganda di sheet Users
 * 2. Upgrade USR-01 ('admin') dari 'Admin' ke 'Super Admin'
 * 3. Sinkronkan operator dari Daftar_Operator ke Users agar bisa login dengan role 'Operator'
 */
function migrateUsersAndOperatorsOnce(ss) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SIPENA_USERS_MIGRATED_V5') === '1') return;

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    // Double-check setelah memperoleh lock agar request paralel tidak menyalin ulang
    if (props.getProperty('SIPENA_USERS_MIGRATED_V5') === '1') return;

    const sheetUsers = ss.getSheetByName('Users');
    if (!sheetUsers) return;

    ensureSheetMinColumns(sheetUsers, 7);
    if (sheetUsers.getLastRow() >= 1 && !String(sheetUsers.getRange('G1').getValue()).trim()) {
      sheetUsers.getRange('G1').setValue('Unit_Jabatan').setFontWeight('bold').setBackground('#EFEDF8');
    }

    // 1. Bersihkan duplikat yang sudah terlanjur terbentuk (2 RPC jika ada duplikat)
    const dedup = deduplicateUsersSheet(sheetUsers);
    const uData = dedup.rows;
    const existingUsernames = {};
    const existingNames = {};

    for (let i = 0; i < uData.length; i++) {
      const id = String(uData[i][0] || '').trim();
      const uname = String(uData[i][1] || '').trim().toLowerCase();
      const nama = String(uData[i][3] || '').trim().toLowerCase();
      const role = String(uData[i][4] || '').trim();
      if (uname) existingUsernames[uname] = true;
      if (nama) existingNames[nama] = true;
      if (id === 'USR-01' && role === 'Admin') {
        sheetUsers.getRange(i + 2, 5).setValue('Super Admin');
      }
    }

    const sheetOps = ss.getSheetByName('Daftar_Operator');
    if (sheetOps && sheetOps.getLastRow() >= 2) {
      const opData = sheetOps.getRange(2, 1, sheetOps.getLastRow() - 1, 4).getValues();
      const rowsToAdd = [];

      for (let j = 0; j < opData.length; j++) {
        const opId = String(opData[j][0] || '').trim();
        const opNama = String(opData[j][1] || '').trim();
        const opUnit = String(opData[j][2] || '').trim();
        const opStatus = String(opData[j][3] || 'Aktif').trim() || 'Aktif';
        if (!opNama || existingNames[opNama.toLowerCase()]) continue;

        let baseUname = opNama.toLowerCase().replace(/[^a-z0-9]/g, '');
        if (!baseUname) baseUname = 'operator' + (j + 1);
        let candidate = baseUname.substring(0, 20);
        let suffix = 1;
        while (existingUsernames[candidate]) {
          candidate = baseUname.substring(0, 16) + suffix;
          suffix++;
        }
        existingUsernames[candidate] = true;
        existingNames[opNama.toLowerCase()] = true;

        rowsToAdd.push([
          opId ? ('USR-' + opId) : ('USR-OP-' + (j + 1)),
          candidate,
          'sipena2026',
          opNama,
          'Operator',
          opStatus,
          opUnit
        ]);
      }

      if (rowsToAdd.length > 0) {
        sheetUsers.getRange(sheetUsers.getLastRow() + 1, 1, rowsToAdd.length, 7).setValues(rowsToAdd);
      }
    }

    props.setProperty('SIPENA_USERS_MIGRATED_V5', '1');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengambil seluruh data awal aplikasi (Settings, Kode Klasifikasi, & Riwayat Nomor)
 */
function getInitialAppData() {
  try {
    ensureDatabaseReady();
    const ss = getDbSpreadsheet();
    const settings = readSystemSettings(ss);
    const klasifikasi = readKlasifikasiList(ss);
    const transaksi = readTransaksiList(ss);
    const operators = readOperatorList(ss);
    const users = readUsersList(ss);

    return {
      success: true,
      settings: settings,
      klasifikasi: klasifikasi,
      transaksi: transaksi,
      operators: operators,
      users: users
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Verifikasi Login Multi-Role (Operator, Admin, Super Admin)
 */
function verifyAdminLogin(username, password) {
  try {
    ensureDatabaseReady();
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName('Users');
    if (!sheet) return { success: false, message: 'Tabel Users belum dibuat.' };

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'Belum ada akun terdaftar.' };
    const cols = Math.min(7, sheet.getLastColumn());
    const data = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
    const inputUser = String(username || '').trim();
    const inputPass = String(password || '').trim();

    for (let i = 0; i < data.length; i++) {
      const rowId = String(data[i][0] || '').trim();
      const rowUser = String(data[i][1] || '').trim();
      const rowPass = String(data[i][2] || '').trim();
      const rowNama = String(data[i][3] || '').trim();
      const rowRole = String(data[i][4] || 'Operator').trim();
      const rowStatus = String(data[i][5] || 'Aktif').trim();
      const rowUnit = cols >= 7 ? String(data[i][6] || '').trim() : '';

      if (rowUser === inputUser && rowPass === inputPass) {
        if (rowStatus !== 'Aktif') {
          return { success: false, message: 'Akun Anda sedang dinonaktifkan. Hubungi Super Admin.' };
        }
        const normalizedRole = (rowRole === 'Super Admin' || rowRole === 'Admin' || rowRole === 'Operator')
          ? rowRole
          : 'Operator';
        return {
          success: true,
          nama: rowNama,
          user: {
            id: rowId,
            username: rowUser,
            nama: rowNama,
            role: normalizedRole,
            unit: rowUnit,
            status: rowStatus
          }
        };
      }
    }
    return { success: false, message: 'Username atau password tidak valid.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Mengubah password milik akun sendiri (Operator / Admin / Super Admin)
 */
function changeOwnPassword(payload) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Users');
    if (!sheet) return { success: false, message: 'Tabel Users tidak ditemukan.' };

    const userId = String(payload && payload.userId || '').trim();
    const username = String(payload && payload.username || '').trim();
    const oldPassword = String(payload && payload.oldPassword || '').trim();
    const newPassword = String(payload && payload.newPassword || '').trim();

    if (!oldPassword || !newPassword) {
      return { success: false, message: 'Password lama dan password baru wajib diisi.' };
    }
    if (newPassword.length < 4) {
      return { success: false, message: 'Password baru minimal 4 karakter.' };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'Akun tidak ditemukan.' };
    const data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();

    for (let i = 0; i < data.length; i++) {
      const rowId = String(data[i][0] || '').trim();
      const rowUser = String(data[i][1] || '').trim();
      const rowPass = String(data[i][2] || '').trim();
      if ((userId && rowId === userId) || (username && rowUser === username)) {
        if (rowPass !== oldPassword) {
          return { success: false, message: 'Password lama tidak sesuai.' };
        }
        sheet.getRange(i + 2, 3).setValue(newPassword);
        return { success: true, message: 'Password berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'Akun tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: 'Gagal mengubah password: ' + e.toString() };
  }
}

/**
 * Mengembalikan nama sheet log terpisah sesuai jenis dokumen
 */
function getLogSheetName(jenis) {
  if (jenis === 'SURAT') return 'Log_Surat';
  if (jenis === 'SK') return 'Log_SK';
  return 'Log_Sertifikat';
}

/**
 * Generate Nomor Dokumen (Surat / SK / Sertifikat) secara TERPISAH & Atomic menggunakan LockService
 * Ketiganya menggunakan format: {NO}/DST/UN21.6/{KodeHuruf}.{KodeAngka}/{THN}
 * Counter SURAT, Counter SK, dan Counter SERTIFIKAT (001, 002, ...) berjalan independen.
 */
function generateNomorDokumen(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000); // Tunggu maksimal 15 detik jika antrean padat

    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Transaksi_Nomor');
    const lastRow = sheet.getLastRow();
    // Hanya baca kolom B-D (Nomor_Lengkap, Nomor_Urut, Jenis) agar jauh lebih cepat
    const colBD = lastRow > 1 ? sheet.getRange(2, 2, lastRow - 1, 3).getValues() : [];

    const currentYear = Number(Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy'));
    const yearSuffix = '/' + currentYear;
    const jenis = payload.jenis; // 'SURAT', 'SK', atau 'SERTIFIKAT'
    let maxUrut = 0;

    // Cari nomor urut tertinggi KHUSUS untuk jenis yang dipilih ('SURAT', 'SK', atau 'SERTIFIKAT') pada tahun berjalan
    for (let i = 0; i < colBD.length; i++) {
      const rowNomor = String(colBD[i][0]);
      const rowUrut = Number(colBD[i][1]) || 0;
      const rowJenis = String(colBD[i][2]);

      if (rowJenis === jenis && rowNomor.endsWith(yearSuffix)) {
        if (rowUrut > maxUrut) {
          maxUrut = rowUrut;
        }
      }
    }

    const jumlah = Math.min(500, Math.max(1, parseInt(payload.jumlah, 10) || 1));
    const startUrut = maxUrut + 1;
    const kodeKlas = String(payload.kodeKlasifikasi || 'UM.01').replace(/^'+/, '').trim();
    const safeKodeKlas = "'" + kodeKlas;
    const baseTime = new Date().getTime();
    const timestamp = Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const peran = String(payload.peran || '').trim();
    const rawTujuanList = Array.isArray(payload.tujuanList)
      ? payload.tujuanList
      : (Array.isArray(payload.penerimaList) ? payload.penerimaList : []);

    let uploadedArchive = null;
    if (jumlah === 1 && payload.archiveFile && payload.archiveFile.base64) {
      uploadedArchive = saveArchiveFileToDrive(ss, payload.archiveFile, {
        nomorUrut: startUrut,
        jenis: jenis,
        kodeKlasifikasi: kodeKlas,
        perihal: payload.perihal,
        year: currentYear
      });
    }

    const masterRows = [];
    const logRows = [];
    const createdRecords = [];

    const isAsprak = jenis === 'SERTIFIKAT' && String(payload.certTemplate || '').toUpperCase() === 'ASPRAK';
    const asprakMatkul = isAsprak ? String(payload.mataKuliah || payload.perihal || '').trim() : '';
    const asprakJpClean = isAsprak ? String(payload.jp || '').replace(/\s*jp\s*$/i, '').trim() : '';
    const asprakMateriFormatted = isAsprak ? formatMateriPraktikum(payload.materiPraktikum || '') : '';
    const peranFinal = isAsprak ? (peran || 'Asisten Praktikum') : peran;

    for (let k = 0; k < jumlah; k++) {
      const currentUrut = startUrut + k;
      const paddedNo = String(currentUrut).padStart(3, '0');
      const nomorLengkap = `${paddedNo}/DST/UN21.6/${kodeKlas}/${currentYear}`;
      const idTransaksi = `TRX-${baseTime}-${k}`;
      const fileUrlItem = (k === 0 && uploadedArchive) ? uploadedArchive.url : '';
      const fileNameItem = (k === 0 && uploadedArchive) ? uploadedArchive.name : '';

      let tujuanItem = String(payload.tujuan || '').trim();
      let perihalItem = isAsprak
        ? (asprakMatkul ? ('Asisten Praktikum - ' + asprakMatkul) : String(payload.perihal || '').trim())
        : String(payload.perihal || '').trim();
      let nimItem = isAsprak ? String(payload.nim || '').trim() : '';

      if (rawTujuanList.length > 0) {
        const rawLine = rawTujuanList.length === 1
          ? String(rawTujuanList[0] || '').trim()
          : String(rawTujuanList[k] || '').trim();
        if (rawLine) {
          const pipeIdx = rawLine.indexOf('|');
          if (pipeIdx !== -1) {
            const leftPart = rawLine.slice(0, pipeIdx).trim();
            const rightPart = rawLine.slice(pipeIdx + 1).trim();
            if (isAsprak) {
              if (leftPart) tujuanItem = leftPart;
              if (rightPart) nimItem = rightPart;
            } else {
              if (leftPart) tujuanItem = leftPart;
              if (rightPart) perihalItem = rightPart;
            }
          } else {
            tujuanItem = rawLine;
          }
        }
      }

      let certDetailObj = null;
      let detailJson = '';
      if (jenis === 'SERTIFIKAT') {
        if (isAsprak) {
          certDetailObj = {
            template: 'ASPRAK',
            nim: nimItem,
            mataKuliah: asprakMatkul,
            jp: asprakJpClean,
            materi: asprakMateriFormatted
          };
          detailJson = JSON.stringify(certDetailObj);
        } else {
          certDetailObj = {
            template: 'PENGHARGAAN',
            nim: '',
            mataKuliah: '',
            jp: '',
            materi: ''
          };
          detailJson = JSON.stringify({ template: 'PENGHARGAAN' });
        }
      }

      masterRows.push([
        idTransaksi,
        nomorLengkap,
        currentUrut,
        jenis,
        safeKodeKlas,
        perihalItem,
        tujuanItem,
        payload.tanggal,
        payload.pemohon,
        'Aktif',
        timestamp,
        peranFinal,
        fileUrlItem,
        fileNameItem,
        detailJson
      ]);

      logRows.push([
        "'" + paddedNo,
        nomorLengkap,
        safeKodeKlas,
        perihalItem,
        tujuanItem,
        payload.tanggal,
        payload.pemohon,
        'Aktif'
      ]);

      const recOut = {
        id: idTransaksi,
        nomorLengkap: nomorLengkap,
        nomorUrut: currentUrut,
        jenis: jenis,
        kodeKlasifikasi: kodeKlas,
        perihal: perihalItem,
        tujuan: tujuanItem,
        tanggal: payload.tanggal,
        pemohon: payload.pemohon,
        status: 'Aktif',
        peran: peranFinal,
        fileUrl: fileUrlItem,
        fileName: fileNameItem
      };
      if (certDetailObj) {
        recOut.certTemplate = certDetailObj.template;
        recOut.certDetail = certDetailObj;
      }
      createdRecords.push(recOut);
    }

    // Batch Write ke Master Transaksi (1 panggilan RPC; fallback expand kolom hanya bila gagal)
    try {
      sheet.getRange(lastRow + 1, 1, masterRows.length, 15).setValues(masterRows);
    } catch (writeErr) {
      ensureSheetMinColumns(sheet, 15);
      sheet.getRange(lastRow + 1, 1, masterRows.length, 15).setValues(masterRows);
    }

    // Batch Write ke Tab Terpisah (Log_Surat, Log_SK, atau Log_Sertifikat)
    const logSheetName = getLogSheetName(jenis);
    const logSheet = ss.getSheetByName(logSheetName);
    if (logSheet) {
      logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, 8).setValues(logRows);
    }

    return {
      success: true,
      isBulk: jumlah > 1,
      totalJumlah: jumlah,
      startNomor: createdRecords[0].nomorLengkap,
      endNomor: createdRecords[createdRecords.length - 1].nomorLengkap,
      record: createdRecords[0],
      records: createdRecords
    };
  } catch (e) {
    return { success: false, message: 'Gagal membuat nomor: ' + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menambah Kode Klasifikasi Surat ({KodeHuruf} & {KodeAngka}) dari Admin Panel
 */
function saveKlasifikasi(item) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Klasifikasi_Surat');

    const newId = String(item.id || ('KLS-' + new Date().getTime()));
    const cleanHuruf = String(item.kodeHuruf || '').trim().toUpperCase();
    const cleanAngka = String(item.kodeAngka || '').replace(/^'+/, '').trim();
    const safeKodeAngka = "'" + cleanAngka;
    const cleanKet = String(item.keterangan || '').trim();

    sheet.getRange(sheet.getLastRow() + 1, 1, 1, 4).setValues([[newId, cleanHuruf, safeKodeAngka, cleanKet]]);
    return {
      success: true,
      item: { id: newId, kodeHuruf: cleanHuruf, kodeAngka: cleanAngka, keterangan: cleanKet }
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Mengubah / Mengedit Kode Klasifikasi Surat dari Admin Panel
 */
function updateKlasifikasi(item) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Klasifikasi_Surat');
    const rowNum = findRowIndexById(sheet, item.id);
    if (rowNum === -1) {
      return { success: false, message: 'ID Klasifikasi tidak ditemukan.' };
    }

    const cleanHuruf = String(item.kodeHuruf || '').trim().toUpperCase();
    const cleanAngka = String(item.kodeAngka || '').replace(/^'+/, '').trim();
    const safeKodeAngka = "'" + cleanAngka;
    const cleanKet = String(item.keterangan || '').trim();

    sheet.getRange(rowNum, 2, 1, 3).setValues([[cleanHuruf, safeKodeAngka, cleanKet]]);
    return {
      success: true,
      item: { id: String(item.id), kodeHuruf: cleanHuruf, kodeAngka: cleanAngka, keterangan: cleanKet }
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Menghapus Kode Klasifikasi Surat berdasarkan ID
 */
function deleteKlasifikasiById(id) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Klasifikasi_Surat');
    const rowNum = findRowIndexById(sheet, id);
    if (rowNum !== -1) {
      sheet.deleteRow(rowNum);
    }
    return { success: true, id: String(id) };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Membatalkan Nomor Transaksi oleh Admin (sinkron ke Log_Surat / Log_SK / Log_Sertifikat)
 */
function cancelTransaksiNomor(id) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Transaksi_Nomor');
    const rowNum = findRowIndexById(sheet, id);
    if (rowNum === -1) {
      return { success: false, message: 'Data dokumen tidak ditemukan.' };
    }

    const metaRow = sheet.getRange(rowNum, 2, 1, 3).getValues()[0];
    const oldNomor = String(metaRow[0]);
    const oldUrut = Number(metaRow[1]) || 0;
    const oldJenis = String(metaRow[2]);
    sheet.getRange(rowNum, 10).setValue('Batal');

    if (oldJenis) {
      const logSheetName = getLogSheetName(oldJenis);
      const logSheet = ss.getSheetByName(logSheetName);
      if (logSheet) {
        const logLastRow = logSheet.getLastRow();
        if (logLastRow > 1) {
          const paddedNo = String(oldUrut).padStart(3, '0');
          const logCols = logSheet.getRange(2, 1, logLastRow - 1, 2).getValues();
          for (let j = 0; j < logCols.length; j++) {
            if (String(logCols[j][1]) === oldNomor || String(logCols[j][0]).replace(/^'+/, '') === paddedNo) {
              logSheet.getRange(j + 2, 8).setValue('Batal');
              break;
            }
          }
        }
      }
    }

    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Mengedit Data Transaksi Nomor Dokumen oleh Admin
 */
function updateTransaksiNomor(payload) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Transaksi_Nomor');
    const targetRow = findRowIndexById(sheet, payload.id);
    if (targetRow === -1) {
      return { success: false, message: 'Data dokumen tidak ditemukan.' };
    }

    const row = sheet.getRange(targetRow, 1, 1, 15).getValues()[0];
    const oldNomor = String(row[1]);
    const oldUrut = Number(row[2]) || 0;
    const oldJenis = String(row[3]);
    const oldStatus = String(row[9]);
    const oldTimestamp = row[10];
    const oldPeran = String(row[11] != null ? row[11] : '').trim();
    const oldFileUrl = String(row[12] != null ? row[12] : '').trim();
    const oldFileName = String(row[13] != null ? row[13] : '').trim();
    const oldDetailRaw = String(row[14] != null ? row[14] : '').trim();
    let updatedDetailRaw = oldDetailRaw;
    let updatedCertDetail = null;

    const cleanKode = String(payload.kodeKlasifikasi || '').replace(/^'+/, '').trim();
    const safeKode = "'" + cleanKode;
    const paddedNo = String(oldUrut).padStart(3, '0');

    // Perbarui Nomor Lengkap berdasarkan kode klasifikasi baru
    const parts = oldNomor.split('/');
    const year = parts.length >= 5 ? parts[parts.length - 1] : new Date().getFullYear();
    const updatedNomorLengkap = `${paddedNo}/DST/UN21.6/${cleanKode}/${year}`;
    const cleanPerihal = String(payload.perihal || '').trim();
    const cleanTujuan = String(payload.tujuan || '').trim();
    const cleanTanggal = String(payload.tanggal || '').trim();
    const cleanPemohon = String(payload.pemohon || '').trim();
    const updatedPeran = payload.peran !== undefined ? String(payload.peran || '').trim() : oldPeran;

    if (oldJenis === 'SERTIFIKAT') {
      const existingDetail = parseCertDetailJson(oldDetailRaw);
      const hasDetailUpdate = payload.certDetail ||
        payload.nim !== undefined ||
        payload.mataKuliah !== undefined ||
        payload.jp !== undefined ||
        payload.materiPraktikum !== undefined;
      if (hasDetailUpdate) {
        const src = payload.certDetail || {};
        const tpl = String(src.template || payload.certTemplate || existingDetail.template || 'PENGHARGAAN').toUpperCase();
        if (tpl === 'ASPRAK') {
          updatedCertDetail = {
            template: 'ASPRAK',
            nim: String(src.nim !== undefined ? src.nim : (payload.nim !== undefined ? payload.nim : existingDetail.nim)).trim(),
            mataKuliah: String(src.mataKuliah !== undefined ? src.mataKuliah : (payload.mataKuliah !== undefined ? payload.mataKuliah : existingDetail.mataKuliah)).trim(),
            jp: String(src.jp !== undefined ? src.jp : (payload.jp !== undefined ? payload.jp : existingDetail.jp)).replace(/\s*jp\s*$/i, '').trim(),
            materi: formatMateriPraktikum(src.materi !== undefined ? src.materi : (payload.materiPraktikum !== undefined ? payload.materiPraktikum : existingDetail.materi))
          };
          updatedDetailRaw = JSON.stringify(updatedCertDetail);
        } else {
          updatedCertDetail = { template: 'PENGHARGAAN', nim: '', mataKuliah: '', jp: '', materi: '' };
          updatedDetailRaw = JSON.stringify({ template: 'PENGHARGAAN' });
        }
      } else {
        updatedCertDetail = existingDetail;
      }
    }

    // 1x batch write ke Transaksi_Nomor
    const updatedRow = [
      row[0],
      updatedNomorLengkap,
      oldUrut,
      oldJenis,
      safeKode,
      cleanPerihal,
      cleanTujuan,
      cleanTanggal,
      cleanPemohon,
      oldStatus,
      oldTimestamp,
      updatedPeran,
      oldFileUrl,
      oldFileName,
      updatedDetailRaw
    ];
    try {
      sheet.getRange(targetRow, 1, 1, 15).setValues([updatedRow]);
    } catch (writeErr) {
      ensureSheetMinColumns(sheet, 15);
      sheet.getRange(targetRow, 1, 1, 15).setValues([updatedRow]);
    }

    // Update juga di tab rekap per jenis jika ada (1x batch write)
    const logSheetName = getLogSheetName(oldJenis);
    const logSheet = ss.getSheetByName(logSheetName);
    if (logSheet) {
      const logLastRow = logSheet.getLastRow();
      if (logLastRow > 1) {
        const logCols = logSheet.getRange(2, 1, logLastRow - 1, 2).getValues();
        for (let j = 0; j < logCols.length; j++) {
          if (String(logCols[j][1]) === oldNomor || String(logCols[j][0]).replace(/^'+/, '') === paddedNo) {
            logSheet.getRange(j + 2, 2, 1, 6).setValues([[
              updatedNomorLengkap,
              safeKode,
              cleanPerihal,
              cleanTujuan,
              cleanTanggal,
              cleanPemohon
            ]]);
            break;
          }
        }
      }
    }

    const updatedRec = {
      id: String(payload.id),
      nomorLengkap: updatedNomorLengkap,
      nomorUrut: oldUrut,
      jenis: oldJenis,
      kodeKlasifikasi: cleanKode,
      perihal: cleanPerihal,
      tujuan: cleanTujuan,
      tanggal: cleanTanggal,
      pemohon: cleanPemohon,
      status: oldStatus,
      peran: updatedPeran,
      fileUrl: oldFileUrl,
      fileName: oldFileName
    };
    if (updatedCertDetail) {
      updatedRec.certTemplate = updatedCertDetail.template;
      updatedRec.certDetail = updatedCertDetail;
    }

    return {
      success: true,
      record: updatedRec
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Menyimpan Pengaturan Identitas, Logo Sistem, & Template Sertifikat Google Slides
 * Dilengkapi proteksi chunking otomatis jika ukuran Base64 mendekati batas 50.000 karakter per sel Google Sheets.
 */
function saveSystemSettings(settingsObj) {
  try {
    ensureDatabaseReady();
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName('Pengaturan_Sistem');
    const existingSettings = readSystemSettings(ss);

    const dataToSave = {
      appName: settingsObj.appName !== undefined
        ? (String(settingsObj.appName || '').trim() || 'SIPENA')
        : existingSettings.appName,
      appSubtitle: settingsObj.appSubtitle !== undefined
        ? (String(settingsObj.appSubtitle || '').trim() || 'Sistem Penomoran Administrasi')
        : existingSettings.appSubtitle
    };

    if (settingsObj.certTemplateSlideId !== undefined) {
      dataToSave.certTemplateSlideId = extractGoogleDriveId(settingsObj.certTemplateSlideId);
    }
    if (settingsObj.certTemplateAsprakSlideId !== undefined) {
      dataToSave.certTemplateAsprakSlideId = extractGoogleDriveId(settingsObj.certTemplateAsprakSlideId);
    }
    if (settingsObj.certOutputFolderId !== undefined) {
      dataToSave.certOutputFolderId = extractGoogleDriveId(settingsObj.certOutputFolderId);
    }
    if (settingsObj.docArchiveFolderId !== undefined) {
      dataToSave.docArchiveFolderId = extractGoogleDriveId(settingsObj.docArchiveFolderId);
    }
    if (settingsObj.dailyReserveSurat !== undefined) {
      const parsedSurat = parseInt(settingsObj.dailyReserveSurat, 10);
      dataToSave.dailyReserveSurat = String(isNaN(parsedSurat) ? 1 : Math.max(0, Math.min(20, parsedSurat)));
    }
    if (settingsObj.dailyReserveSk !== undefined) {
      const parsedSk = parseInt(settingsObj.dailyReserveSk, 10);
      dataToSave.dailyReserveSk = String(isNaN(parsedSk) ? 1 : Math.max(0, Math.min(20, parsedSk)));
    }
    if (settingsObj.dailyReserveKlasifikasi !== undefined) {
      dataToSave.dailyReserveKlasifikasi = String(settingsObj.dailyReserveKlasifikasi || 'UM.01').replace(/^'+/, '').trim() || 'UM.01';
    }
    if (settingsObj.dailyReserveWeekdaysOnly !== undefined) {
      dataToSave.dailyReserveWeekdaysOnly = String(settingsObj.dailyReserveWeekdaysOnly) === 'false' ? 'false' : 'true';
    }
    if (settingsObj.dailyReserveSkipHolidays !== undefined) {
      dataToSave.dailyReserveSkipHolidays = String(settingsObj.dailyReserveSkipHolidays) === 'false' ? 'false' : 'true';
    }
    if (settingsObj.dailyReserveCustomHolidays !== undefined) {
      dataToSave.dailyReserveCustomHolidays = String(settingsObj.dailyReserveCustomHolidays || '').trim();
    }
    if (settingsObj.lastDailyReserveDate !== undefined) {
      dataToSave.lastDailyReserveDate = String(settingsObj.lastDailyReserveDate || '').trim();
    }

    if (settingsObj.logoDataUrl !== undefined) {
      const logoStr = settingsObj.logoDataUrl || '';
      const CHUNK_SIZE = 35000; // Batas aman di bawah batas 50.000 karakter per sel

      // Bersihkan chunk lama jika ada
      const existingData = sheet.getDataRange().getValues();
      for (let i = existingData.length - 1; i >= 1; i--) {
        const rowKey = String(existingData[i][0]);
        if (rowKey.startsWith('logoDataUrl_chunk_')) {
          sheet.deleteRow(i + 1);
        }
      }

      if (logoStr.length > CHUNK_SIZE) {
        const numChunks = Math.ceil(logoStr.length / CHUNK_SIZE);
        dataToSave['logoDataUrl'] = 'CHUNKED:' + numChunks;
        for (let c = 0; c < numChunks; c++) {
          dataToSave['logoDataUrl_chunk_' + c] = logoStr.substring(c * CHUNK_SIZE, (c + 1) * CHUNK_SIZE);
        }
      } else {
        dataToSave['logoDataUrl'] = logoStr;
      }
    }

    // Perbarui atau tambahkan key-value ke sheet
    const currentData = sheet.getDataRange().getValues();
    const keys = Object.keys(dataToSave);

    keys.forEach((key) => {
      let found = false;
      for (let i = 1; i < currentData.length; i++) {
        if (String(currentData[i][0]) === key) {
          sheet.getRange(i + 1, 2).setValue(dataToSave[key]);
          found = true;
          break;
        }
      }
      if (!found) {
        sheet.appendRow([key, dataToSave[key]]);
      }
    });

    return { success: true, settings: readSystemSettings(ss) };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- HELPER READERS & SERTIFIKAT SLIDES ---

function readSystemSettings(ss) {
  const sheet = ss.getSheetByName('Pengaturan_Sistem');
  const result = {
    appName: 'SIPENA',
    appSubtitle: 'Sistem Penomoran Administrasi',
    logoDataUrl: '',
    certTemplateSlideId: '',
    certTemplateAsprakSlideId: '',
    certOutputFolderId: '',
    docArchiveFolderId: '',
    dailyReserveSurat: '1',
    dailyReserveSk: '1',
    dailyReserveKlasifikasi: 'UM.01',
    dailyReserveWeekdaysOnly: 'true',
    dailyReserveSkipHolidays: 'true',
    dailyReserveCustomHolidays: '',
    lastDailyReserveDate: ''
  };
  if (!sheet) return result;
  const data = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    map[String(data[i][0])] = String(data[i][1] || '');
  }

  if ('appName' in map && map['appName']) {
    result.appName = map['appName'] === 'e-Nomor DST UN21.6' ? 'SIPENA' : map['appName'];
  }
  if ('appSubtitle' in map && map['appSubtitle']) {
    result.appSubtitle = map['appSubtitle'] === 'Sistem Penomoran Surat & Sertifikat Digital'
      ? 'Sistem Penomoran Administrasi'
      : map['appSubtitle'];
  }
  if ('certTemplateSlideId' in map) result.certTemplateSlideId = map['certTemplateSlideId'];
  if ('certTemplateAsprakSlideId' in map) result.certTemplateAsprakSlideId = map['certTemplateAsprakSlideId'];
  if ('certOutputFolderId' in map) result.certOutputFolderId = map['certOutputFolderId'];
  if ('docArchiveFolderId' in map) result.docArchiveFolderId = map['docArchiveFolderId'];
  if ('dailyReserveSurat' in map && map['dailyReserveSurat'] !== '') result.dailyReserveSurat = map['dailyReserveSurat'];
  if ('dailyReserveSk' in map && map['dailyReserveSk'] !== '') result.dailyReserveSk = map['dailyReserveSk'];
  if ('dailyReserveKlasifikasi' in map && map['dailyReserveKlasifikasi']) result.dailyReserveKlasifikasi = map['dailyReserveKlasifikasi'].replace(/^'+/, '').trim();
  if ('dailyReserveWeekdaysOnly' in map && map['dailyReserveWeekdaysOnly'] !== '') result.dailyReserveWeekdaysOnly = map['dailyReserveWeekdaysOnly'];
  if ('dailyReserveSkipHolidays' in map && map['dailyReserveSkipHolidays'] !== '') result.dailyReserveSkipHolidays = map['dailyReserveSkipHolidays'];
  if ('dailyReserveCustomHolidays' in map) result.dailyReserveCustomHolidays = map['dailyReserveCustomHolidays'];
  if ('lastDailyReserveDate' in map) result.lastDailyReserveDate = map['lastDailyReserveDate'];

  if (map['logoDataUrl']) {
    if (map['logoDataUrl'].startsWith('CHUNKED:')) {
      const count = parseInt(map['logoDataUrl'].split(':')[1], 10) || 0;
      let fullLogo = '';
      for (let c = 0; c < count; c++) {
        fullLogo += (map['logoDataUrl_chunk_' + c] || '');
      }
      result.logoDataUrl = fullLogo;
    } else {
      result.logoDataUrl = map['logoDataUrl'];
    }
  }

  return result;
}

function readKlasifikasiList(ss) {
  const sheet = ss.getSheetByName('Klasifikasi_Surat');
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const rawHuruf = String(data[i][1] != null ? data[i][1] : '').replace(/^'+/, '').trim();
    let rawAngka = data[i][2];
    let cleanAngka = '';

    if (rawAngka instanceof Date) {
      // Jika Google Sheets terlanjur memformat input seperti 01.01 atau 01/01 menjadi objek Tanggal
      const d = String(rawAngka.getDate()).padStart(2, '0');
      const m = String(rawAngka.getMonth() + 1).padStart(2, '0');
      cleanAngka = `${d}.${m}`;
    } else {
      cleanAngka = String(rawAngka != null ? rawAngka : '').replace(/^'+/, '').trim();
    }

    list.push({
      id: String(data[i][0]),
      kodeHuruf: rawHuruf,
      kodeAngka: cleanAngka,
      keterangan: String(data[i][3] != null ? data[i][3] : '').trim()
    });
  }
  return list;
}

function readTransaksiList(ss) {
  const sheet = ss.getSheetByName('Transaksi_Nomor');
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    let tgl = data[i][7];
    if (tgl instanceof Date) {
      tgl = Utilities.formatDate(tgl, APP_TIMEZONE, 'yyyy-MM-dd');
    }
    const cleanKode = String(data[i][4] != null ? data[i][4] : '').replace(/^'+/, '').trim();
    const jenisStr = String(data[i][3]);
    const itemObj = {
      id: String(data[i][0]),
      nomorLengkap: String(data[i][1]),
      nomorUrut: Number(data[i][2]),
      jenis: jenisStr,
      kodeKlasifikasi: cleanKode,
      perihal: String(data[i][5]),
      tujuan: String(data[i][6]),
      tanggal: String(tgl),
      pemohon: String(data[i][8]),
      status: String(data[i][9]),
      peran: String(data[i][11] != null ? data[i][11] : '').trim(),
      fileUrl: String(data[i][12] != null ? data[i][12] : '').trim(),
      fileName: String(data[i][13] != null ? data[i][13] : '').trim()
    };
    if (jenisStr === 'SERTIFIKAT') {
      const certDetail = parseCertDetailJson(data[i][14]);
      itemObj.certTemplate = certDetail.template;
      itemObj.certDetail = certDetail;
    }
    list.push(itemObj);
  }
  return list;
}

// --- HELPER DAFTAR OPERATOR ---

function readOperatorList(ss) {
  const sheet = ss.getSheetByName('Daftar_Operator');
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const nama = String(data[i][1] != null ? data[i][1] : '').trim();
    if (!nama) continue;
    list.push({
      id: String(data[i][0]),
      nama: nama,
      unit: String(data[i][2] != null ? data[i][2] : '').trim(),
      status: String(data[i][3] != null ? data[i][3] : 'Aktif').trim()
    });
  }
  return list;
}

// --- HELPER MANAJEMEN AKUN USER & ROLE (SUPER ADMIN) ---

function readUsersList(ss) {
  const sheet = ss.getSheetByName('Users');
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const cols = Math.min(7, sheet.getLastColumn());
  const data = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
  const list = [];
  for (let i = 0; i < data.length; i++) {
    const username = String(data[i][1] != null ? data[i][1] : '').trim();
    const nama = String(data[i][3] != null ? data[i][3] : '').trim();
    if (!username && !nama) continue;
    const rawRole = String(data[i][4] != null ? data[i][4] : 'Operator').trim();
    const role = (rawRole === 'Super Admin' || rawRole === 'Admin' || rawRole === 'Operator') ? rawRole : 'Operator';
    list.push({
      id: String(data[i][0]),
      username: username,
      nama: nama,
      role: role,
      status: String(data[i][5] != null ? data[i][5] : 'Aktif').trim() || 'Aktif',
      unit: cols >= 7 ? String(data[i][6] != null ? data[i][6] : '').trim() : ''
    });
  }
  return list;
}

function findOperatorRowForUser(opSheet, userId, fallbackNama) {
  if (!opSheet) return -1;
  const lastRow = opSheet.getLastRow();
  if (lastRow < 2) return -1;

  const targetId = String(userId || '').trim();
  const strippedId = targetId.replace(/^USR-/, '');
  const targetNama = String(fallbackNama || '').trim().toLowerCase();
  const rows = opSheet.getRange(2, 1, lastRow - 1, 2).getValues();

  for (let i = 0; i < rows.length; i++) {
    const rowId = String(rows[i][0] || '').trim();
    const rowNama = String(rows[i][1] || '').trim().toLowerCase();
    if (
      (targetId && rowId === targetId) ||
      (strippedId && rowId === strippedId) ||
      (targetNama && rowNama === targetNama)
    ) {
      return i + 2;
    }
  }
  return -1;
}

function saveUserAccount(item) {
  if (item.actorRole && item.actorRole !== 'Super Admin') {
    return { success: false, message: 'Akses ditolak: hanya Super Admin yang dapat menambah akun.' };
  }
  const ss = ensureDatabaseReady();
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const sheet = ss.getSheetByName('Users');
    ensureSheetMinColumns(sheet, 7);

    const cleanNama = String(item.nama || '').trim();
    const cleanUnit = String(item.unit || '').trim();
    const cleanUsername = String(item.username || '').trim().toLowerCase().replace(/\s+/g, '');
    const cleanPassword = String(item.password || '').trim() || 'sipena2026';
    const rawRole = String(item.role || 'Operator').trim();
    const cleanRole = (rawRole === 'Super Admin' || rawRole === 'Admin' || rawRole === 'Operator') ? rawRole : 'Operator';
    const cleanStatus = String(item.status || 'Aktif').trim() || 'Aktif';

    if (!cleanNama || !cleanUsername) {
      return { success: false, message: 'Nama lengkap dan username wajib diisi.' };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const existingUsers = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
      for (let i = 0; i < existingUsers.length; i++) {
        if (String(existingUsers[i][0] || '').trim().toLowerCase() === cleanUsername) {
          return { success: false, message: 'Username "' + cleanUsername + '" sudah digunakan.' };
        }
      }
    }

    const newId = String(item.id || ('USR-' + new Date().getTime()));
    sheet.getRange(lastRow + 1, 1, 1, 7).setValues([[
      newId,
      cleanUsername,
      cleanPassword,
      cleanNama,
      cleanRole,
      cleanStatus,
      cleanUnit
    ]]);

    // Sinkronkan ke Daftar_Operator agar daftar autocomplete tetap terisi
    const opSheet = ss.getSheetByName('Daftar_Operator');
    if (opSheet) {
      opSheet.getRange(opSheet.getLastRow() + 1, 1, 1, 4).setValues([[newId, cleanNama, cleanUnit, cleanStatus]]);
    }

    return {
      success: true,
      item: {
        id: newId,
        username: cleanUsername,
        nama: cleanNama,
        unit: cleanUnit,
        role: cleanRole,
        status: cleanStatus
      }
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function updateUserAccount(item) {
  try {
    if (item.actorRole && item.actorRole !== 'Super Admin') {
      return { success: false, message: 'Akses ditolak: hanya Super Admin yang dapat mengubah akun/role.' };
    }
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Users');
    ensureSheetMinColumns(sheet, 7);

    const rowNum = findRowIndexById(sheet, item.id);
    if (rowNum === -1) {
      return { success: false, message: 'Data akun user tidak ditemukan.' };
    }

    const existingRow = sheet.getRange(rowNum, 1, 1, 7).getValues()[0];
    const cleanNama = String(item.nama || existingRow[3] || '').trim();
    const cleanUnit = String(item.unit !== undefined ? item.unit : (existingRow[6] || '')).trim();
    const cleanUsername = String(item.username || existingRow[1] || '').trim().toLowerCase().replace(/\s+/g, '');
    const rawRole = String(item.role || existingRow[4] || 'Operator').trim();
    const cleanRole = (rawRole === 'Super Admin' || rawRole === 'Admin' || rawRole === 'Operator') ? rawRole : 'Operator';
    const cleanStatus = String(item.status || existingRow[5] || 'Aktif').trim() || 'Aktif';
    const newPassword = String(item.password || '').trim();
    const finalPassword = newPassword ? newPassword : String(existingRow[2] || 'sipena2026');

    if (!cleanNama || !cleanUsername) {
      return { success: false, message: 'Nama lengkap dan username tidak boleh kosong.' };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const existingUsers = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (let i = 0; i < existingUsers.length; i++) {
        if (String(existingUsers[i][0]) !== String(item.id) &&
            String(existingUsers[i][1] || '').trim().toLowerCase() === cleanUsername) {
          return { success: false, message: 'Username "' + cleanUsername + '" sudah digunakan akun lain.' };
        }
      }
    }

    sheet.getRange(rowNum, 2, 1, 6).setValues([[
      cleanUsername,
      finalPassword,
      cleanNama,
      cleanRole,
      cleanStatus,
      cleanUnit
    ]]);

    // Sinkronkan ke Daftar_Operator jika baris dengan ID / stripped ID / nama lama ada
    const opSheet = ss.getSheetByName('Daftar_Operator');
    if (opSheet) {
      const opRow = findOperatorRowForUser(opSheet, item.id, existingRow[3]);
      if (opRow !== -1) {
        opSheet.getRange(opRow, 2, 1, 3).setValues([[cleanNama, cleanUnit, cleanStatus]]);
      }
    }

    return {
      success: true,
      item: {
        id: String(item.id),
        username: cleanUsername,
        nama: cleanNama,
        unit: cleanUnit,
        role: cleanRole,
        status: cleanStatus
      }
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function deleteUserAccountById(id, actorRole) {
  try {
    if (actorRole && actorRole !== 'Super Admin') {
      return { success: false, message: 'Akses ditolak: hanya Super Admin yang dapat menghapus akun.' };
    }
    if (String(id) === 'USR-01') {
      return { success: false, message: 'Akun Super Admin utama tidak dapat dihapus.' };
    }
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Users');
    const rowNum = findRowIndexById(sheet, id);
    let oldNama = '';
    if (rowNum !== -1) {
      oldNama = String(sheet.getRange(rowNum, 4).getValue() || '').trim();
      sheet.deleteRow(rowNum);
    }
    const opSheet = ss.getSheetByName('Daftar_Operator');
    if (opSheet) {
      const opRow = findOperatorRowForUser(opSheet, id, oldNama);
      if (opRow !== -1) opSheet.deleteRow(opRow);
    }
    return { success: true, id: String(id) };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function saveOperator(item) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Daftar_Operator');

    const cleanNama = String(item.nama || '').trim();
    const cleanUnit = String(item.unit || '').trim();
    if (!cleanNama) {
      return { success: false, message: 'Nama operator tidak boleh kosong.' };
    }

    const opId = String(item.id || ('OP-' + new Date().getTime()));
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, 4).setValues([[opId, cleanNama, cleanUnit, 'Aktif']]);
    return {
      success: true,
      item: { id: opId, nama: cleanNama, unit: cleanUnit, status: 'Aktif' }
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function updateOperator(item) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Daftar_Operator');
    const rowNum = findRowIndexById(sheet, item.id);
    if (rowNum === -1) {
      return { success: false, message: 'Data operator tidak ditemukan.' };
    }

    const cleanNama = String(item.nama || '').trim();
    const cleanUnit = String(item.unit || '').trim();
    if (!cleanNama) {
      return { success: false, message: 'Nama operator tidak boleh kosong.' };
    }

    sheet.getRange(rowNum, 2, 1, 2).setValues([[cleanNama, cleanUnit]]);
    return {
      success: true,
      item: { id: String(item.id), nama: cleanNama, unit: cleanUnit, status: 'Aktif' }
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function deleteOperatorById(id) {
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Daftar_Operator');
    const rowNum = findRowIndexById(sheet, id);
    if (rowNum !== -1) {
      sheet.deleteRow(rowNum);
    }
    return { success: true, id: String(id) };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

// --- HELPER ARSIP DOKUMEN GOOGLE DRIVE ---

function getOrCreateArchiveFolder(ss, yearStr) {
  const targetYear = String(yearStr || new Date().getFullYear());
  const cache = CacheService.getScriptCache();
  const cacheKey = 'SIPENA_ARCHIVE_SUB_' + targetYear;
  if (cache) {
    const cachedSubId = cache.get(cacheKey);
    if (cachedSubId) {
      try {
        const cachedFolder = DriveApp.getFolderById(cachedSubId);
        if (cachedFolder && !cachedFolder.isTrashed()) {
          return cachedFolder;
        }
      } catch (err) {
        // Lanjut cari/buat ulang jika cache usang
      }
    }
  }

  const settings = readSystemSettings(ss);
  let rootFolder = null;
  const configuredId = extractGoogleDriveId(settings.docArchiveFolderId);

  if (configuredId) {
    try {
      const candidate = DriveApp.getFolderById(configuredId);
      if (candidate && !candidate.isTrashed()) {
        rootFolder = candidate;
      }
    } catch (err) {
      rootFolder = null;
    }
  }

  if (!rootFolder) {
    const matches = DriveApp.getFoldersByName('SIPENA_Arsip_Dokumen');
    while (matches.hasNext()) {
      const f = matches.next();
      if (!f.isTrashed()) {
        rootFolder = f;
        break;
      }
    }
    if (!rootFolder) {
      rootFolder = DriveApp.createFolder('SIPENA_Arsip_Dokumen');
    }

    // Simpan ID folder agar dipakai langsung pada upload berikutnya
    const settingsSheet = ss.getSheetByName('Pengaturan_Sistem');
    if (settingsSheet) {
      const sData = settingsSheet.getDataRange().getValues();
      let foundRow = false;
      for (let i = 1; i < sData.length; i++) {
        if (String(sData[i][0]) === 'docArchiveFolderId') {
          settingsSheet.getRange(i + 1, 2).setValue(rootFolder.getId());
          foundRow = true;
          break;
        }
      }
      if (!foundRow) {
        settingsSheet.appendRow(['docArchiveFolderId', rootFolder.getId()]);
      }
    }
  }

  let yearFolder = null;
  const subMatches = rootFolder.getFoldersByName(targetYear);
  while (subMatches.hasNext()) {
    const sf = subMatches.next();
    if (!sf.isTrashed()) {
      yearFolder = sf;
      break;
    }
  }
  if (!yearFolder) {
    yearFolder = rootFolder.createFolder(targetYear);
  }
  if (cache) {
    try { cache.put(cacheKey, yearFolder.getId(), 21600); } catch (e) {}
  }
  return yearFolder;
}

/**
 * Fungsi khusus untuk membuat/memverifikasi folder Google Drive SIPENA_Arsip_Dokumen
 * Jalankan sekali di Apps Script Editor jika folder belum muncul untuk melihat log/error secara langsung.
 */
function setupArchiveFolder() {
  ensureDatabaseReady();
  const ss = getDbSpreadsheet();
  const yearFolder = getOrCreateArchiveFolder(ss, new Date().getFullYear());
  const parents = yearFolder.getParents();
  const rootUrl = parents.hasNext() ? parents.next().getUrl() : yearFolder.getUrl();
  Logger.log('Folder Induk SIPENA_Arsip_Dokumen: ' + rootUrl);
  Logger.log('Subfolder Tahun Berjalan: ' + yearFolder.getUrl());
  return 'Folder Drive siap: ' + rootUrl;
}

function saveArchiveFileToDrive(ss, archiveFile, meta) {
  if (!archiveFile || !archiveFile.base64) {
    throw new Error('Data file arsip tidak valid.');
  }

  const rawBytes = Utilities.base64Decode(archiveFile.base64);
  if (rawBytes.length > 6 * 1024 * 1024) {
    throw new Error('Ukuran file arsip melebihi batas maksimal 6 MB.');
  }

  const mime = String(archiveFile.mimeType || 'application/pdf').toLowerCase();
  let ext = 'pdf';
  if (mime.indexOf('jpeg') !== -1 || mime.indexOf('jpg') !== -1) {
    ext = 'jpg';
  } else if (mime.indexOf('png') !== -1) {
    ext = 'png';
  }

  const paddedNo = String(meta.nomorUrut || 0).padStart(3, '0');
  const jenis = String(meta.jenis || 'DOKUMEN').toUpperCase();
  const safeKode = String(meta.kodeKlasifikasi || 'UM').replace(/[^a-zA-Z0-9._-]/g, '');
  const slugPerihal = String(meta.perihal || 'Dokumen')
    .replace(/[^a-zA-Z0-9\s_-]/g, '')
    .trim()
    .replace(/\s+/g, '_')
    .substring(0, 35) || 'Dokumen';

  const fileName = `${paddedNo}_${jenis}_${safeKode}_${slugPerihal}.${ext}`;
  const blob = Utilities.newBlob(rawBytes, archiveFile.mimeType || 'application/pdf', fileName);
  const yearFolder = getOrCreateArchiveFolder(ss, meta.year);
  const savedFile = yearFolder.createFile(blob);
  savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    id: savedFile.getId(),
    url: savedFile.getUrl(),
    name: savedFile.getName()
  };
}

function uploadDocumentArchive(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Transaksi_Nomor');
    const targetRow = findRowIndexById(sheet, payload.id);
    if (targetRow === -1) {
      return { success: false, message: 'Data dokumen tidak ditemukan.' };
    }

    const row = sheet.getRange(targetRow, 1, 1, 6).getValues()[0];
    const nomorStr = String(row[1] || '');
    const parts = nomorStr.split('/');
    const yearStr = parts.length >= 5 ? parts[parts.length - 1] : String(new Date().getFullYear());
    const rec = {
      nomorUrut: Number(row[2]) || 0,
      jenis: String(row[3] || ''),
      kodeKlasifikasi: String(row[4] != null ? row[4] : '').replace(/^'+/, '').trim(),
      perihal: String(row[5] || ''),
      year: yearStr
    };

    const saved = saveArchiveFileToDrive(ss, payload.archiveFile, rec);

    try {
      sheet.getRange(targetRow, 13, 1, 2).setValues([[saved.url, saved.name]]);
    } catch (writeErr) {
      ensureSheetMinColumns(sheet, 14);
      sheet.getRange(targetRow, 13, 1, 2).setValues([[saved.url, saved.name]]);
    }

    return {
      success: true,
      id: String(payload.id),
      fileUrl: saved.url,
      fileName: saved.name
    };
  } catch (e) {
    return { success: false, message: 'Gagal mengunggah arsip: ' + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper internal membuat slot Nomor Kosong ('Kosong') secara atomik di Transaksi_Nomor & Log_*
 */
function createReservedNumberSlots(ss, opts) {
  const jenis = String((opts && opts.jenis) || 'SURAT').toUpperCase();
  if (jenis !== 'SURAT' && jenis !== 'SK' && jenis !== 'SERTIFIKAT') {
    throw new Error('Jenis dokumen tidak valid untuk nomor kosong.');
  }

  const jumlah = Math.min(50, Math.max(1, parseInt(opts && opts.jumlah, 10) || 1));
  const tanggal = String((opts && opts.tanggal) || Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM-dd')).trim();
  const tahun = parseInt(tanggal.slice(0, 4), 10) || new Date().getFullYear();
  const kodeKlas = String((opts && opts.kodeKlasifikasi) || 'UM.01').replace(/^'+/, '').trim() || 'UM.01';
  const safeKodeKlas = "'" + kodeKlas;
  const pemohon = String((opts && opts.pemohon) || 'Admin (Cadangan)').trim() || 'Admin (Cadangan)';
  const perihal = `[Nomor Kosong - Cadangan ${tanggal}]`;
  const tujuan = '-';

  const masterSheet = ss.getSheetByName('Transaksi_Nomor');
  const logSheet = ss.getSheetByName(getLogSheetName(jenis));
  const lastRow = masterSheet.getLastRow();
  let maxUrut = 0;

  if (lastRow > 1) {
    const numRows = lastRow - 1;
    const rowsData = masterSheet.getRange(2, 2, numRows, 3).getValues();
    const yearSuffix = '/' + tahun;
    for (let i = 0; i < rowsData.length; i++) {
      const rowNomor = String(rowsData[i][0] || '');
      const rowUrut = Number(rowsData[i][1]) || 0;
      const rowJenis = String(rowsData[i][2] || '').toUpperCase();
      if (rowJenis === jenis && rowNomor.endsWith(yearSuffix) && rowUrut > maxUrut) {
        maxUrut = rowUrut;
      }
    }
  }

  const startUrut = maxUrut + 1;
  const baseTime = new Date().getTime();
  const timestamp = Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const masterRows = [];
  const logRows = [];
  const createdRecords = [];

  for (let k = 0; k < jumlah; k++) {
    const currentUrut = startUrut + k;
    const paddedNo = String(currentUrut).padStart(3, '0');
    const nomorLengkap = `${paddedNo}/DST/UN21.6/${kodeKlas}/${tahun}`;
    const idTransaksi = `TRX-${baseTime}-R-${jenis}-${k}`;

    masterRows.push([
      idTransaksi,
      nomorLengkap,
      currentUrut,
      jenis,
      safeKodeKlas,
      perihal,
      tujuan,
      tanggal,
      pemohon,
      'Kosong',
      timestamp,
      '',
      '',
      '',
      ''
    ]);

    logRows.push([
      "'" + paddedNo,
      nomorLengkap,
      safeKodeKlas,
      perihal,
      tujuan,
      tanggal,
      pemohon,
      'Kosong'
    ]);

    createdRecords.push({
      id: idTransaksi,
      nomorLengkap: nomorLengkap,
      nomorUrut: currentUrut,
      jenis: jenis,
      kodeKlasifikasi: kodeKlas,
      perihal: perihal,
      tujuan: tujuan,
      tanggal: tanggal,
      pemohon: pemohon,
      peran: '',
      status: 'Kosong',
      timestamp: timestamp,
      fileUrl: '',
      fileName: ''
    });
  }

  const targetStartRow = masterSheet.getLastRow() + 1;
  try {
    masterSheet.getRange(targetStartRow, 1, masterRows.length, 15).setValues(masterRows);
  } catch (writeErr) {
    ensureSheetMinColumns(masterSheet, 15);
    masterSheet.getRange(targetStartRow, 1, masterRows.length, 15).setValues(masterRows);
  }

  if (logSheet) {
    const logStartRow = logSheet.getLastRow() + 1;
    logSheet.getRange(logStartRow, 1, logRows.length, 8).setValues(logRows);
  }

  return createdRecords;
}

/**
 * Mem-parse daftar tanggal libur / cuti bersama dari Pengaturan Admin.
 * Format tiap baris: YYYY-MM-DD atau YYYY-MM-DD | Keterangan
 */
function parseCustomHolidayMap(rawText) {
  const map = {};
  const text = String(rawText || '').trim();
  if (!text) return map;

  const lines = text.split(/[\r\n,;]+/);
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!line) continue;
    const match = line.match(/^(\d{4}-\d{2}-\d{2})(?:\s*[|\-:]\s*(.*))?$/);
    if (match) {
      const dateStr = match[1];
      const note = (match[2] || '').trim();
      map[dateStr] = note || 'Cuti Bersama / Libur Instansi';
    }
  }
  return map;
}

/**
 * Mengecek apakah tanggal tertentu (YYYY-MM-DD WIB) merupakan hari libur:
 * 1. Daftar Cuti Bersama / Libur Instansi (cepat, tanpa RPC eksternal)
 * 2. Kalender Nasional Indonesia via Google CalendarApp (mengabaikan observance/peringatan non-libur)
 */
function getIndonesiaHolidayForDate(dateStr, settings) {
  const customRaw = (settings && settings.dailyReserveCustomHolidays) || '';
  const customMap = parseCustomHolidayMap(customRaw);
  if (customMap[dateStr]) {
    return {
      isHoliday: true,
      source: 'Cuti Bersama / Daftar Admin',
      name: customMap[dateStr],
      calendarAccessible: true
    };
  }

  try {
    let cal = null;
    for (let i = 0; i < ID_HOLIDAY_CALENDAR_IDS.length; i++) {
      const candidate = CalendarApp.getCalendarById(ID_HOLIDAY_CALENDAR_IDS[i]);
      if (candidate) {
        cal = candidate;
        break;
      }
    }

    if (!cal) {
      return {
        isHoliday: false,
        source: '',
        name: '',
        calendarAccessible: false,
        calendarError: 'Kalender Hari Libur Indonesia tidak ditemukan atau belum di-subscribe pada akun Google.'
      };
    }

    const startWib = new Date(dateStr + 'T00:00:00+07:00');
    const endWib = new Date(dateStr + 'T23:59:59+07:00');
    const events = cal.getEvents(startWib, endWib);

    for (let j = 0; j < events.length; j++) {
      const ev = events[j];
      const desc = String(ev.getDescription() || '').toLowerCase();
      if (desc.indexOf('observance') !== -1 || desc.indexOf('peringatan') !== -1) {
        continue;
      }

      if (ev.isAllDayEvent()) {
        const evStartStr = Utilities.formatDate(ev.getAllDayStartDate(), APP_TIMEZONE, 'yyyy-MM-dd');
        const evEndStr = Utilities.formatDate(ev.getAllDayEndDate(), APP_TIMEZONE, 'yyyy-MM-dd');
        const inRange = (evStartStr === evEndStr)
          ? (evStartStr === dateStr)
          : (evStartStr <= dateStr && dateStr < evEndStr);
        if (!inRange) continue;
      }

      return {
        isHoliday: true,
        source: 'Kalender Nasional Indonesia',
        name: String(ev.getTitle() || '').trim() || 'Hari Libur Nasional',
        calendarAccessible: true
      };
    }

    return {
      isHoliday: false,
      source: '',
      name: '',
      calendarAccessible: true
    };
  } catch (err) {
    return {
      isHoliday: false,
      source: '',
      name: '',
      calendarAccessible: false,
      calendarError: err.toString()
    };
  }
}

/**
 * Endpoint Admin Panel: Uji status hari libur (Kalender Nasional + Daftar Cuti Bersama) untuk tanggal tertentu
 */
function checkHolidayStatus(payload) {
  try {
    const ss = ensureDatabaseReady();
    const settings = readSystemSettings(ss);
    const dateStr = (payload && payload.dateStr && /^\d{4}-\d{2}-\d{2}$/.test(String(payload.dateStr).trim()))
      ? String(payload.dateStr).trim()
      : Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM-dd');

    const effectiveSettings = Object.assign({}, settings);
    if (payload && payload.customHolidays !== undefined) {
      effectiveSettings.dailyReserveCustomHolidays = String(payload.customHolidays || '');
    }

    const midday = new Date(dateStr + 'T12:00:00+07:00');
    const dayOfWeek = Number(Utilities.formatDate(midday, APP_TIMEZONE, 'u'));
    const isWeekend = (dayOfWeek === 6 || dayOfWeek === 7);
    const holidayInfo = getIndonesiaHolidayForDate(dateStr, effectiveSettings);

    return Object.assign({
      success: true,
      dateStr: dateStr,
      isWeekend: isWeekend
    }, holidayInfo);
  } catch (e) {
    return { success: false, message: 'Gagal memeriksa status tanggal libur: ' + e.toString() };
  }
}

/**
 * Fungsi terjadwal harian (Senin - Jumat, lewati tanggal merah) untuk membuat Nomor Kosong otomatis (SURAT & SK saja)
 */
function generateDailyReservedNumbers() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = ensureDatabaseReady();
    const settings = readSystemSettings(ss);

    const now = new Date();
    const dayOfWeek = Number(Utilities.formatDate(now, APP_TIMEZONE, 'u')); // 1=Senin .. 7=Minggu
    const weekdaysOnly = settings.dailyReserveWeekdaysOnly !== 'false';
    if (weekdaysOnly && (dayOfWeek === 6 || dayOfWeek === 7)) {
      return { success: true, skipped: true, reason: 'Akhir pekan (Senin-Jumat saja)' };
    }

    const todayStr = Utilities.formatDate(now, APP_TIMEZONE, 'yyyy-MM-dd');
    const skipHolidays = settings.dailyReserveSkipHolidays !== 'false';
    if (skipHolidays) {
      const holidayInfo = getIndonesiaHolidayForDate(todayStr, settings);
      if (holidayInfo.isHoliday) {
        return {
          success: true,
          skipped: true,
          reason: 'Hari libur (' + holidayInfo.source + '): ' + holidayInfo.name,
          date: todayStr
        };
      }
    }

    if (settings.lastDailyReserveDate === todayStr) {
      return { success: true, skipped: true, reason: 'Nomor kosong hari ini sudah dibuat' };
    }

    const rawSurat = settings.dailyReserveSurat !== '' ? parseInt(settings.dailyReserveSurat, 10) : 1;
    const rawSk = settings.dailyReserveSk !== '' ? parseInt(settings.dailyReserveSk, 10) : 1;
    const suratCount = isNaN(rawSurat) ? 1 : Math.max(0, Math.min(20, rawSurat));
    const skCount = isNaN(rawSk) ? 1 : Math.max(0, Math.min(20, rawSk));
    const kodeKlas = settings.dailyReserveKlasifikasi || 'UM.01';

    const created = [];
    if (suratCount > 0) {
      created.push.apply(created, createReservedNumberSlots(ss, {
        jenis: 'SURAT',
        jumlah: suratCount,
        tanggal: todayStr,
        kodeKlasifikasi: kodeKlas,
        pemohon: 'Sistem (Otomatis Harian)'
      }));
    }
    if (skCount > 0) {
      created.push.apply(created, createReservedNumberSlots(ss, {
        jenis: 'SK',
        jumlah: skCount,
        tanggal: todayStr,
        kodeKlasifikasi: kodeKlas,
        pemohon: 'Sistem (Otomatis Harian)'
      }));
    }

    saveSystemSettings({ lastDailyReserveDate: todayStr });
    return { success: true, createdCount: created.length, date: todayStr, items: created };
  } catch (e) {
    return { success: false, message: 'Gagal membuat nomor kosong harian: ' + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Jalankan fungsi ini SEKALI di Apps Script Editor (atau via Admin Panel) untuk memasang trigger otomatis jam 06:00-07:00 WIB
 */
function setupDailyReserveTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'generateDailyReservedNumbers') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('generateDailyReservedNumbers')
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .inTimezone(APP_TIMEZONE)
    .create();
  return { success: true, message: 'Trigger otomatis Nomor Kosong Harian (pukul 06:00-07:00 WIB) berhasil dipasang!' };
}

function installDailyReserveTrigger() {
  try {
    return setupDailyReserveTrigger();
  } catch (e) {
    return { success: false, message: 'Gagal memasang trigger: ' + e.toString() };
  }
}

/**
 * Endpoint Admin Panel: Buat Nomor Kosong Manual untuk tanggal tertentu
 */
function createManualReservedNumbers(payload) {
  const lock = LockService.getScriptLock();
  try {
    if (payload && payload.actorRole && payload.actorRole !== 'Admin' && payload.actorRole !== 'Super Admin') {
      return { success: false, message: 'Akses ditolak: hanya Admin atau Super Admin yang dapat membuat nomor kosong.' };
    }
    lock.waitLock(15000);
    const ss = ensureDatabaseReady();
    const items = createReservedNumberSlots(ss, {
      jenis: payload.jenis || 'SURAT',
      jumlah: payload.jumlah || 1,
      tanggal: payload.tanggal || Utilities.formatDate(new Date(), APP_TIMEZONE, 'yyyy-MM-dd'),
      kodeKlasifikasi: payload.kodeKlasifikasi || 'UM.01',
      pemohon: payload.pemohon || 'Admin (Cadangan)'
    });
    return { success: true, items: items };
  } catch (e) {
    return { success: false, message: 'Gagal membuat nomor kosong manual: ' + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Endpoint Admin Panel: Klaim / Pakai Nomor Kosong ('Kosong' -> 'Aktif')
 */
function claimReservedNumber(payload) {
  const lock = LockService.getScriptLock();
  try {
    if (payload && payload.actorRole && payload.actorRole !== 'Admin' && payload.actorRole !== 'Super Admin') {
      return { success: false, message: 'Akses ditolak: hanya Admin atau Super Admin yang dapat menggunakan nomor kosong.' };
    }
    lock.waitLock(15000);
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Transaksi_Nomor');
    const targetRow = findRowIndexById(sheet, payload.id);
    if (targetRow === -1) {
      return { success: false, message: 'Data nomor kosong tidak ditemukan.' };
    }

    const row = sheet.getRange(targetRow, 1, 1, 14).getValues()[0];
    const currentStatus = String(row[9] || '');
    if (currentStatus !== 'Kosong') {
      return { success: false, message: 'Nomor ini sudah dipakai atau dibatalkan.' };
    }

    const oldNomor = String(row[1] || '');
    const nomorUrut = Number(row[2]) || 1;
    const jenis = String(row[3] || 'SURAT').toUpperCase();
    const oldKode = String(row[4] != null ? row[4] : '').replace(/^'+/, '').trim() || 'UM.01';
    const oldTanggal = row[7] instanceof Date
      ? Utilities.formatDate(row[7], APP_TIMEZONE, 'yyyy-MM-dd')
      : String(row[7] || '');

    const newKode = String(payload.kodeKlasifikasi || oldKode).replace(/^'+/, '').trim() || oldKode;
    const newPerihal = String(payload.perihal || '').trim();
    const newTujuan = String(payload.tujuan || '-').trim() || '-';
    const newPemohon = String(payload.pemohon || '').trim();
    const newTanggal = String(payload.tanggal || oldTanggal).trim() || oldTanggal;

    if (!newPerihal || !newPemohon) {
      return { success: false, message: 'Perihal dan Pembuat Surat / Pemohon wajib diisi.' };
    }

    const parts = oldNomor.split('/');
    const yearStr = parts.length >= 5 ? parts[parts.length - 1] : (newTanggal.slice(0, 4) || String(new Date().getFullYear()));
    const paddedNo = String(nomorUrut).padStart(3, '0');
    const newNomor = newKode !== oldKode
      ? `${paddedNo}/DST/UN21.6/${newKode}/${yearStr}`
      : oldNomor;
    const safeKode = "'" + newKode;

    let fileUrl = String(row[12] || '');
    let fileName = String(row[13] || '');
    if (payload.archiveFile && payload.archiveFile.base64) {
      const saved = saveArchiveFileToDrive(ss, payload.archiveFile, {
        nomorUrut: nomorUrut,
        jenis: jenis,
        kodeKlasifikasi: newKode,
        perihal: newPerihal,
        year: yearStr
      });
      fileUrl = saved.url;
      fileName = saved.name;
    }

    sheet.getRange(targetRow, 2).setValue(newNomor);
    sheet.getRange(targetRow, 5, 1, 6).setValues([[
      safeKode,
      newPerihal,
      newTujuan,
      newTanggal,
      newPemohon,
      'Aktif'
    ]]);
    try {
      sheet.getRange(targetRow, 13, 1, 2).setValues([[fileUrl, fileName]]);
    } catch (writeErr) {
      ensureSheetMinColumns(sheet, 14);
      sheet.getRange(targetRow, 13, 1, 2).setValues([[fileUrl, fileName]]);
    }

    const logSheet = ss.getSheetByName(getLogSheetName(jenis));
    if (logSheet) {
      const logLastRow = logSheet.getLastRow();
      if (logLastRow > 1) {
        const logNomors = logSheet.getRange(2, 2, logLastRow - 1, 1).getValues();
        for (let r = 0; r < logNomors.length; r++) {
          if (String(logNomors[r][0]) === oldNomor) {
            logSheet.getRange(r + 2, 2, 1, 7).setValues([[
              newNomor,
              safeKode,
              newPerihal,
              newTujuan,
              newTanggal,
              newPemohon,
              'Aktif'
            ]]);
            break;
          }
        }
      }
    }

    return {
      success: true,
      item: {
        id: String(row[0]),
        nomorLengkap: newNomor,
        nomorUrut: nomorUrut,
        jenis: jenis,
        kodeKlasifikasi: newKode,
        perihal: newPerihal,
        tujuan: newTujuan,
        tanggal: newTanggal,
        pemohon: newPemohon,
        status: 'Aktif',
        fileUrl: fileUrl,
        fileName: fileName
      }
    };
  } catch (e) {
    return { success: false, message: 'Gagal memakai nomor kosong: ' + e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Ekstrak ID file/folder Google Drive atau Google Slides dari URL maupun ID mentah
 */
function extractGoogleDriveId(input) {
  const raw = String(input || '').trim();
  if (!raw) return '';
  const matchD = raw.match(/\/d\/([a-zA-Z0-9_-]{20,})/);
  if (matchD) return matchD[1];
  const matchFolders = raw.match(/\/folders\/([a-zA-Z0-9_-]{20,})/);
  if (matchFolders) return matchFolders[1];
  const matchQuery = raw.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
  if (matchQuery) return matchQuery[1];
  const matchRaw = raw.match(/^([a-zA-Z0-9_-]{20,})$/);
  if (matchRaw) return matchRaw[1];
  return raw;
}

/**
 * Mem-parse metadata JSON Detail_Sertifikat (kolom O) dengan aman.
 */
function parseCertDetailJson(raw) {
  const fallback = { template: 'PENGHARGAAN', nim: '', mataKuliah: '', jp: '', materi: '' };
  if (raw == null || raw === '') return fallback;
  try {
    const obj = typeof raw === 'string' ? JSON.parse(raw) : raw;
    if (!obj || typeof obj !== 'object') return fallback;
    const tpl = String(obj.template || 'PENGHARGAAN').toUpperCase() === 'ASPRAK' ? 'ASPRAK' : 'PENGHARGAAN';
    return {
      template: tpl,
      nim: String(obj.nim || '').trim(),
      mataKuliah: String(obj.mataKuliah || '').trim(),
      jp: String(obj.jp || '').replace(/\s*jp\s*$/i, '').trim(),
      materi: String(obj.materi || '').trim()
    };
  } catch (e) {
    return fallback;
  }
}

/**
 * Memformat daftar materi praktikum per baris; otomatis memberi nomor urut jika belum bernomor.
 */
function formatMateriPraktikum(rawText) {
  const lines = String(rawText || '')
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  if (lines.length === 0) return '';
  return lines.map((line, idx) => {
    if (/^\d+[\.\)]\s*/.test(line)) {
      return line;
    }
    return `${idx + 1}. ${line}`;
  }).join('\n');
}

/**
 * Memformat tanggal YYYY-MM-DD ke format Indonesia: "03 November 2026"
 */
function formatTanggalIndonesia(dateStr) {
  if (!dateStr) return '';
  const bulan = [
    'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
  ];
  const str = String(dateStr).trim();
  const match = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (match) {
    const year = match[1];
    const monthIdx = parseInt(match[2], 10) - 1;
    const day = String(parseInt(match[3], 10)).padStart(2, '0');
    if (monthIdx >= 0 && monthIdx < 12) {
      return `${day} ${bulan[monthIdx]} ${year}`;
    }
  }
  const d = new Date(str);
  if (!isNaN(d.getTime())) {
    const dayPad = String(d.getDate()).padStart(2, '0');
    return `${dayPad} ${bulan[d.getMonth()]} ${d.getFullYear()}`;
  }
  return str;
}

function collectPlaceholdersFromElement(el, foundSet) {
  const type = el.getPageElementType();
  const regex = /\{\{[A-Z0-9_]+\}\}/gi;
  if (type === SlidesApp.PageElementType.SHAPE) {
    const text = el.asShape().getText().asString();
    const matches = text.match(regex);
    if (matches) matches.forEach((m) => foundSet.add(m.toUpperCase()));
  } else if (type === SlidesApp.PageElementType.TABLE) {
    const table = el.asTable();
    for (let r = 0; r < table.getNumRows(); r++) {
      for (let c = 0; c < table.getNumColumns(); c++) {
        const text = table.getCell(r, c).getText().asString();
        const matches = text.match(regex);
        if (matches) matches.forEach((m) => foundSet.add(m.toUpperCase()));
      }
    }
  } else if (type === SlidesApp.PageElementType.GROUP) {
    const children = el.asGroup().getChildren();
    children.forEach((child) => collectPlaceholdersFromElement(child, foundSet));
  }
}

/**
 * Menguji akses dan mendeteksi placeholder pada template Google Slides
 */
function testCertificateTemplate(slideIdOrUrl) {
  try {
    ensureDatabaseReady();
    const slideId = extractGoogleDriveId(slideIdOrUrl);
    if (!slideId) {
      return { success: false, message: 'Masukkan URL atau ID Google Slides template terlebih dahulu.' };
    }

    const pres = SlidesApp.openById(slideId);
    const slides = pres.getSlides();
    if (!slides || slides.length === 0) {
      return { success: false, message: 'File Google Slides tidak memiliki halaman slide.' };
    }

    const foundSet = new Set();
    slides[0].getPageElements().forEach((el) => collectPlaceholdersFromElement(el, foundSet));

    return {
      success: true,
      slideId: slideId,
      title: pres.getName(),
      slideCount: slides.length,
      foundPlaceholders: Array.from(foundSet)
    };
  } catch (e) {
    return {
      success: false,
      message: 'Gagal mengakses Google Slides template. Pastikan URL/ID benar dan script memiliki izin akses: ' + e.toString()
    };
  }
}

/**
 * Generate Sertifikat PDF otomatis dari template Google Slides (single atau bulk)
 */
function generateCertificatePdf(payload) {
  let tempCopy = null;
  try {
    ensureDatabaseReady();
    const ss = getDbSpreadsheet();
    const settings = readSystemSettings(ss);

    const rawIds = Array.isArray(payload && payload.recordIds)
      ? payload.recordIds
      : (payload && payload.id ? [payload.id] : []);

    if (rawIds.length === 0) {
      return { success: false, message: 'Tidak ada data sertifikat yang dipilih.' };
    }

    const allTransaksi = readTransaksiList(ss);
    const trxMap = {};
    allTransaksi.forEach((t) => {
      trxMap[String(t.id)] = t;
    });

    const records = rawIds
      .map((id) => trxMap[String(id)])
      .filter((rec) => rec && rec.jenis === 'SERTIFIKAT' && rec.status !== 'Batal');

    if (records.length === 0) {
      return { success: false, message: 'Data sertifikat aktif tidak ditemukan.' };
    }

    const templateSet = {};
    records.forEach((rec) => {
      const tpl = ((rec.certDetail && rec.certDetail.template) || rec.certTemplate || 'PENGHARGAAN').toUpperCase() === 'ASPRAK'
        ? 'ASPRAK'
        : 'PENGHARGAAN';
      templateSet[tpl] = true;
    });
    const templates = Object.keys(templateSet);
    if (templates.length > 1) {
      return {
        success: false,
        message: 'Tidak dapat menggabungkan Sertifikat Penghargaan dan Asisten Praktikum dalam 1 PDF karena orientasi template berbeda.'
      };
    }

    const isAsprak = templates[0] === 'ASPRAK';
    const templateId = isAsprak
      ? extractGoogleDriveId(settings.certTemplateAsprakSlideId)
      : extractGoogleDriveId(settings.certTemplateSlideId);

    if (!templateId) {
      return {
        success: false,
        message: isAsprak
          ? 'Template Google Slides Asisten Praktikum (Portrait) belum diatur. Silakan atur di Pengaturan -> Template Sertifikat.'
          : 'Template Google Slides Sertifikat Penghargaan (Landscape) belum diatur. Silakan atur di Pengaturan -> Template Sertifikat.'
      };
    }

    const templateFile = DriveApp.getFileById(templateId);
    tempCopy = templateFile.makeCopy('TMP_SIPENA_CERT_' + new Date().getTime());

    const pres = SlidesApp.openById(tempCopy.getId());
    const initialSlides = pres.getSlides();
    if (!initialSlides || initialSlides.length === 0) {
      throw new Error('Template Google Slides tidak memiliki slide.');
    }

    const baseSlide = initialSlides[0];
    for (let i = 1; i < records.length; i++) {
      baseSlide.duplicate();
    }

    const allSlides = pres.getSlides();
    for (let i = 0; i < records.length; i++) {
      const rec = records[i];
      const slide = allSlides[i];
      const tglIndo = formatTanggalIndonesia(rec.tanggal);
      const namaKegiatan = String(rec.perihal || '').trim();
      const namaPenerima = String(rec.tujuan || '').trim();
      const peran = String(rec.peran || '').trim();
      const nomor = String(rec.nomorLengkap || '').trim();
      const detail = rec.certDetail || parseCertDetailJson('');
      const matkul = String(detail.mataKuliah || namaKegiatan.replace(/^Asisten Praktikum\s*-\s*/i, '')).trim();
      const jpVal = String(detail.jp || '').trim();
      const totalJpText = jpVal ? (jpVal + ' JP') : '';
      const nimVal = String(detail.nim || '').trim();
      const materiVal = String(detail.materi || '').trim();

      slide.replaceAllText('{{NOMOR}}', nomor, false);
      slide.replaceAllText('{{KEGIATAN}}', namaKegiatan, false);
      slide.replaceAllText('{{NAMA_KEGIATAN}}', namaKegiatan, false);
      slide.replaceAllText('{{TANGGAL}}', tglIndo, false);
      slide.replaceAllText('{{PENERIMA}}', namaPenerima, false);
      slide.replaceAllText('{{NAMA_PENERIMA}}', namaPenerima, false);
      slide.replaceAllText('{{NAMA}}', namaPenerima, false);
      slide.replaceAllText('{{PERAN}}', peran || (isAsprak ? 'Asisten Praktikum' : ''), false);
      slide.replaceAllText('{{NIM}}', nimVal, false);
      slide.replaceAllText('{{MATA_KULIAH}}', matkul, false);
      slide.replaceAllText('{{MATKUL}}', matkul, false);
      slide.replaceAllText('{{JP}}', jpVal, false);
      slide.replaceAllText('{{TOTAL_JP}}', totalJpText, false);
      slide.replaceAllText('{{MATERI_PRAKTIKUM}}', materiVal, false);
      slide.replaceAllText('{{MATERI}}', materiVal, false);
    }

    pres.saveAndClose();

    const firstRec = records[0];
    const lastRec = records[records.length - 1];
    const slugKegiatan = String(firstRec.perihal || 'Sertifikat')
      .replace(/[^a-zA-Z0-9\s_-]/g, '')
      .trim()
      .replace(/\s+/g, '_')
      .substring(0, 40) || 'Sertifikat';
    const firstPad = String(firstRec.nomorUrut).padStart(3, '0');
    const lastPad = String(lastRec.nomorUrut).padStart(3, '0');
    const fileName = records.length === 1
      ? `Sertifikat_${firstPad}_${slugKegiatan}.pdf`
      : `Sertifikat_${firstPad}-${lastPad}_${slugKegiatan}.pdf`;

    const pdfBlob = DriveApp.getFileById(tempCopy.getId()).getAs(MimeType.PDF).setName(fileName);
    const bytes = pdfBlob.getBytes();

    // Opsional: Simpan arsip permanen jika folder Drive diatur
    let archiveUrl = '';
    const outputFolderId = extractGoogleDriveId(settings.certOutputFolderId);
    if (outputFolderId) {
      try {
        const folder = DriveApp.getFolderById(outputFolderId);
        const savedFile = folder.createFile(pdfBlob);
        archiveUrl = savedFile.getUrl();
      } catch (folderErr) {
        // Jangan gagalkan unduhan user jika folder arsip bermasalah
      }
    }

    const MAX_BASE64_BYTES = 7 * 1024 * 1024;
    if (bytes.length <= MAX_BASE64_BYTES) {
      return {
        success: true,
        mode: 'base64',
        fileName: fileName,
        mimeType: 'application/pdf',
        base64: Utilities.base64Encode(bytes),
        totalPages: records.length,
        archiveUrl: archiveUrl
      };
    }

    // Fallback jika file PDF > 7MB (mis. bulk 50 halaman beresolusi tinggi)
    let fallbackFile;
    if (outputFolderId) {
      try {
        fallbackFile = DriveApp.getFolderById(outputFolderId).createFile(pdfBlob);
      } catch (e) {
        fallbackFile = DriveApp.createFile(pdfBlob);
      }
    } else {
      fallbackFile = DriveApp.createFile(pdfBlob);
    }
    fallbackFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileId = fallbackFile.getId();

    return {
      success: true,
      mode: 'url',
      fileName: fileName,
      downloadUrl: `https://drive.google.com/uc?export=download&id=${fileId}`,
      viewUrl: fallbackFile.getUrl(),
      totalPages: records.length
    };
  } catch (e) {
    return { success: false, message: 'Gagal membuat PDF sertifikat: ' + e.toString() };
  } finally {
    if (tempCopy) {
      try {
        tempCopy.setTrashed(true);
      } catch (cleanupErr) {
        // Abaikan error cleanup file sementara
      }
    }
  }
}

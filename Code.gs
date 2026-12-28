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
        result = verifyAdminLogin(payload.username, payload.password);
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
  if (cache && cache.get('SIPENA_DB_READY_V3') === '1') {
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
  }
  if (cache) {
    try { cache.put('SIPENA_DB_READY_V3', '1', 21600); } catch (e) {}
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

  // 1. Sheet Users (Akun Admin)
  let sheetUsers = ss.getSheetByName('Users');
  if (!sheetUsers) {
    sheetUsers = ss.insertSheet('Users');
    sheetUsers.appendRow(['ID_User', 'Username', 'Password', 'Nama_Lengkap', 'Role', 'Status']);
    sheetUsers.getRange('A1:F1').setFontWeight('bold').setBackground('#EFEDF8');
    // Akun Admin Default
    sheetUsers.appendRow(['USR-01', 'admin', 'admin2026', 'Administrator Utama', 'Admin', 'Aktif']);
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
      'File_Arsip_Name'
    ]);
    sheetTransaksi.getRange('A1:N1').setFontWeight('bold').setBackground('#EFEDF8');
    sheetTransaksi.getRange('A:N').setNumberFormat('@');
  } else {
    ensureSheetMinColumns(sheetTransaksi, 14);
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
    }
    sheetTransaksi.getRange('A:N').setNumberFormat('@');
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

  // Tandai database siap di cache selama 6 jam
  try {
    CacheService.getScriptCache().put('SIPENA_DB_READY_V3', '1', 21600);
  } catch (e) {}

  return 'Setup Database Berhasil!';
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

    return {
      success: true,
      settings: settings,
      klasifikasi: klasifikasi,
      transaksi: transaksi,
      operators: operators
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Verifikasi Login Khusus Admin Panel
 */
function verifyAdminLogin(username, password) {
  try {
    ensureDatabaseReady();
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName('Users');
    if (!sheet) return { success: false, message: 'Tabel Users belum dibuat.' };

    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      const rowUser = String(data[i][1]).trim();
      const rowPass = String(data[i][2]).trim();
      const rowNama = String(data[i][3]).trim();
      const rowRole = String(data[i][4]).trim();
      const rowStatus = String(data[i][5]).trim();

      if (rowUser === username && rowPass === password && rowRole === 'Admin' && rowStatus === 'Aktif') {
        return { success: true, nama: rowNama };
      }
    }
    return { success: false, message: 'Username atau password admin tidak valid.' };
  } catch (e) {
    return { success: false, message: e.toString() };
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

    const currentYear = new Date().getFullYear();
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
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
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

    for (let k = 0; k < jumlah; k++) {
      const currentUrut = startUrut + k;
      const paddedNo = String(currentUrut).padStart(3, '0');
      const nomorLengkap = `${paddedNo}/DST/UN21.6/${kodeKlas}/${currentYear}`;
      const idTransaksi = `TRX-${baseTime}-${k}`;
      const fileUrlItem = (k === 0 && uploadedArchive) ? uploadedArchive.url : '';
      const fileNameItem = (k === 0 && uploadedArchive) ? uploadedArchive.name : '';

      let tujuanItem = String(payload.tujuan || '').trim();
      let perihalItem = String(payload.perihal || '').trim();
      if (rawTujuanList.length > 0) {
        const rawLine = rawTujuanList.length === 1
          ? String(rawTujuanList[0] || '').trim()
          : String(rawTujuanList[k] || '').trim();
        if (rawLine) {
          const pipeIdx = rawLine.indexOf('|');
          if (pipeIdx !== -1) {
            const customTujuan = rawLine.slice(0, pipeIdx).trim();
            const customPerihal = rawLine.slice(pipeIdx + 1).trim();
            if (customTujuan) tujuanItem = customTujuan;
            if (customPerihal) perihalItem = customPerihal;
          } else {
            tujuanItem = rawLine;
          }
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
        peran,
        fileUrlItem,
        fileNameItem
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

      createdRecords.push({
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
        peran: peran,
        fileUrl: fileUrlItem,
        fileName: fileNameItem
      });
    }

    // Batch Write ke Master Transaksi (1 panggilan RPC; fallback expand kolom hanya bila gagal)
    try {
      sheet.getRange(lastRow + 1, 1, masterRows.length, 14).setValues(masterRows);
    } catch (writeErr) {
      ensureSheetMinColumns(sheet, 14);
      sheet.getRange(lastRow + 1, 1, masterRows.length, 14).setValues(masterRows);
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

    const row = sheet.getRange(targetRow, 1, 1, 14).getValues()[0];
    const oldNomor = String(row[1]);
    const oldUrut = Number(row[2]) || 0;
    const oldJenis = String(row[3]);
    const oldStatus = String(row[9]);
    const oldTimestamp = row[10];
    const oldPeran = String(row[11] != null ? row[11] : '').trim();
    const oldFileUrl = String(row[12] != null ? row[12] : '').trim();
    const oldFileName = String(row[13] != null ? row[13] : '').trim();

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
      oldFileName
    ];
    try {
      sheet.getRange(targetRow, 1, 1, 14).setValues([updatedRow]);
    } catch (writeErr) {
      ensureSheetMinColumns(sheet, 14);
      sheet.getRange(targetRow, 1, 1, 14).setValues([updatedRow]);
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

    return {
      success: true,
      record: {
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
      }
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
    if (settingsObj.certOutputFolderId !== undefined) {
      dataToSave.certOutputFolderId = extractGoogleDriveId(settingsObj.certOutputFolderId);
    }
    if (settingsObj.docArchiveFolderId !== undefined) {
      dataToSave.docArchiveFolderId = extractGoogleDriveId(settingsObj.docArchiveFolderId);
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
    certOutputFolderId: '',
    docArchiveFolderId: ''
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
  if ('certOutputFolderId' in map) result.certOutputFolderId = map['certOutputFolderId'];
  if ('docArchiveFolderId' in map) result.docArchiveFolderId = map['docArchiveFolderId'];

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
      tgl = Utilities.formatDate(tgl, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
    const cleanKode = String(data[i][4] != null ? data[i][4] : '').replace(/^'+/, '').trim();
    list.push({
      id: String(data[i][0]),
      nomorLengkap: String(data[i][1]),
      nomorUrut: Number(data[i][2]),
      jenis: String(data[i][3]),
      kodeKlasifikasi: cleanKode,
      perihal: String(data[i][5]),
      tujuan: String(data[i][6]),
      tanggal: String(tgl),
      pemohon: String(data[i][8]),
      status: String(data[i][9]),
      peran: String(data[i][11] != null ? data[i][11] : '').trim(),
      fileUrl: String(data[i][12] != null ? data[i][12] : '').trim(),
      fileName: String(data[i][13] != null ? data[i][13] : '').trim()
    });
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
 * Memformat tanggal YYYY-MM-DD ke format Indonesia: "6 Desember 2026"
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
    const day = parseInt(match[3], 10);
    if (monthIdx >= 0 && monthIdx < 12) {
      return `${day} ${bulan[monthIdx]} ${year}`;
    }
  }
  const d = new Date(str);
  if (!isNaN(d.getTime())) {
    return `${d.getDate()} ${bulan[d.getMonth()]} ${d.getFullYear()}`;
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
    const templateId = extractGoogleDriveId(settings.certTemplateSlideId);

    if (!templateId) {
      return {
        success: false,
        message: 'Template Google Slides sertifikat belum diatur. Silakan atur di Admin Panel -> Logo & Pengaturan.'
      };
    }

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

      slide.replaceAllText('{{NOMOR}}', nomor, false);
      slide.replaceAllText('{{KEGIATAN}}', namaKegiatan, false);
      slide.replaceAllText('{{NAMA_KEGIATAN}}', namaKegiatan, false);
      slide.replaceAllText('{{TANGGAL}}', tglIndo, false);
      slide.replaceAllText('{{PENERIMA}}', namaPenerima, false);
      slide.replaceAllText('{{NAMA_PENERIMA}}', namaPenerima, false);
      slide.replaceAllText('{{NAMA}}', namaPenerima, false);
      slide.replaceAllText('{{PERAN}}', peran, false);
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

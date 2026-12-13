/**
 * ============================================================================
 * LIFEMANAGE - PERSONAL & FAMILY MANAGEMENT PLATFORM
 * Backend Google Apps Script (Family Hub + Kalender Mandiri + Auto-Rollover)
 * ============================================================================
 */

const APP_CONFIG = {
  SPREADSHEET_PROP_KEY: 'LIFEMANAGE_DB_ID',
  SHEETS: {
    USERS: 'Users',
    KEWAJIBAN: 'Kewajiban',
    KENDARAAN: 'Kendaraan',
    DOKUMEN: 'Dokumen',
    KELUARGA: 'Keluarga',
    KALENDER: 'KalenderCatatan'
  }
};

/**
 * Entry point Web App
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('LifeManage — Personal & Family Management Platform')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Mendapatkan atau membuat Spreadsheet Database secara otomatis
 */
function getDbSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;

  const savedId = props.getProperty(APP_CONFIG.SPREADSHEET_PROP_KEY);
  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
    } catch (e) {
      ss = null;
    }
  }

  if (!ss) {
    try {
      ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss) {
        props.setProperty(APP_CONFIG.SPREADSHEET_PROP_KEY, ss.getId());
      }
    } catch (e) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create('LifeManage_Database');
    props.setProperty(APP_CONFIG.SPREADSHEET_PROP_KEY, ss.getId());
  }

  return ss;
}

/**
 * Inisialisasi struktur tabel (Sheet) & memicu otorisasi Google Sheets + Calendar
 */
function initDatabase() {
  const ss = getDbSpreadsheet();

  const schemas = {
    [APP_CONFIG.SHEETS.USERS]: [
      'UserID', 'Username', 'PasswordHash', 'FullName', 'Email', 'AccountType', 'CreatedAt'
    ],
    [APP_CONFIG.SHEETS.KEWAJIBAN]: [
      'ID', 'UserID', 'Nama', 'Kategori', 'Nominal', 'JatuhTempo', 'Status', 'Siklus', 'MetodeBayar', 'Anggota', 'UpdatedAt'
    ],
    [APP_CONFIG.SHEETS.KENDARAAN]: [
      'ID', 'UserID', 'NamaKendaraan', 'PlatNomor', 'PajakSTNK', 'JadwalServis', 'Asuransi', 'EstimasiBiaya', 'Pemilik'
    ],
    [APP_CONFIG.SHEETS.DOKUMEN]: [
      'ID', 'UserID', 'JenisDokumen', 'NomorDokumen', 'Pemilik', 'BerlakuHingga', 'Status'
    ],
    [APP_CONFIG.SHEETS.KELUARGA]: [
      'ID', 'UserID', 'NamaAnggota', 'Peran', 'TanggalLahir', 'NomorWA', 'BudgetBulanan', 'Keterangan'
    ],
    [APP_CONFIG.SHEETS.KALENDER]: [
      'ID', 'UserID', 'Judul', 'KategoriTanggal', 'Tanggal', 'Catatan', 'BerulangTahunan', 'CreatedAt'
    ]
  };

  Object.keys(schemas).forEach(function (sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, schemas[sheetName].length)
        .setValues([schemas[sheetName]])
        .setFontWeight('bold')
        .setBackground('#0f172a')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    } else if (sheet.getLastColumn() < schemas[sheetName].length) {
      sheet.getRange(1, 1, 1, schemas[sheetName].length)
        .setValues([schemas[sheetName]])
        .setFontWeight('bold')
        .setBackground('#0f172a')
        .setFontColor('#ffffff');
    }
  });

  ['Sheet1', 'Lembar1'].forEach(function (defaultName) {
    const defaultSheet = ss.getSheetByName(defaultName);
    if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
      ss.deleteSheet(defaultSheet);
    }
  });

  let calStatus = 'Belum diotorisasi';
  try {
    const cal = CalendarApp.getDefaultCalendar();
    if (cal) calStatus = 'Aktif (' + cal.getName() + ')';
  } catch (e) {
    calStatus = 'Perlu izin Calendar: ' + e.message;
  }

  SpreadsheetApp.flush();
  return 'Database siap! Sheets: ' + ss.getUrl() + ' | Google Calendar: ' + calStatus;
}

/**
 * Cek status koneksi server dari halaman login
 */
function pingServer() {
  try {
    const ss = getDbSpreadsheet();
    let calOk = false;
    try {
      calOk = Boolean(CalendarApp.getDefaultCalendar());
    } catch (e) {
      calOk = false;
    }
    return {
      ok: true,
      dbName: ss.getName(),
      dbUrl: ss.getUrl(),
      calendarReady: calOk
    };
  } catch (err) {
    return {
      ok: false,
      error: err.message
    };
  }
}

/**
 * Helper SHA-256 Hash untuk keamanan password
 */
function hashPassword(password) {
  const rawHash = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(password),
    Utilities.Charset.UTF_8
  );
  return rawHash.map(function (byte) {
    const v = (byte < 0) ? 256 + byte : byte;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}

/**
 * ============================================================================
 * HELPER GOOGLE CALENDAR OTOMATIS & PERHITUNGAN TANGGAL AUTO-ROLLOVER
 * ============================================================================
 */
function syncItemToGoogleCalendar(item) {
  try {
    if (!item || !item.jatuhTempo) return false;
    const parts = String(item.jatuhTempo).split('-');
    if (parts.length !== 3) return false;

    const eventDate = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    if (isNaN(eventDate.getTime())) return false;

    const cal = CalendarApp.getDefaultCalendar();
    const nominalFormatted = 'Rp ' + (Number(item.nominal) || 0).toLocaleString('id-ID');
    const title = '[LifeManage] Jatuh Tempo: ' + item.nama + ' (' + nominalFormatted + ')';
    const description =
      'Pengingat Kewajiban LifeManage\n' +
      '• Layanan/Tagihan: ' + item.nama + '\n' +
      '• Kategori: ' + (item.kategori || '-') + '\n' +
      '• Siklus: ' + (item.siklus || 'Bulanan') + '\n' +
      '• Nominal: ' + nominalFormatted + '\n' +
      '• Metode Bayar: ' + (item.metodeBayar || '-') + '\n' +
      '• Anggota/PIC: ' + (item.anggota || 'Pribadi');

    const event = cal.createAllDayEvent(title, eventDate, { description: description });
    event.addPopupReminder(1440);
    return true;
  } catch (err) {
    Logger.log('Calendar sync warning: ' + err.message);
    return false;
  }
}

function syncNoteToGoogleCalendar(noteItem) {
  try {
    if (!noteItem || !noteItem.tanggal) return false;
    const parts = String(noteItem.tanggal).split('-');
    if (parts.length !== 3) return false;

    const eventDate = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    if (isNaN(eventDate.getTime())) return false;

    const cal = CalendarApp.getDefaultCalendar();
    const title = '[' + (noteItem.kategoriTanggal || 'Catatan') + '] ' + noteItem.judul;
    const description =
      'Catatan Kalender LifeManage\n' +
      '• Kategori: ' + (noteItem.kategoriTanggal || '-') + '\n' +
      '• Catatan: ' + (noteItem.catatan || '-') + '\n' +
      '• Pengulangan: ' + (noteItem.berulangTahunan ? 'Setiap Tahun' : 'Sekali');

    const event = cal.createAllDayEvent(title, eventDate, { description: description });
    event.addPopupReminder(1440);
    return true;
  } catch (err) {
    Logger.log('Calendar note sync warning: ' + err.message);
    return false;
  }
}

function calculateNextDueDate(dateStr, siklus) {
  const parts = String(dateStr || '').split('-');
  const d = (parts.length === 3)
    ? new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]))
    : new Date();

  if (isNaN(d.getTime())) return null;

  if (siklus === 'Harian') {
    d.setDate(d.getDate() + 1);
  } else if (siklus === 'Bulanan') {
    const targetMonth = d.getMonth() + 1;
    const day = d.getDate();
    d.setDate(1);
    d.setMonth(targetMonth);
    const maxDays = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
    d.setDate(Math.min(day, maxDays));
  } else if (siklus === 'Tahunan') {
    const yr = d.getFullYear() + 1;
    const m = d.getMonth();
    const dy = d.getDate();
    const maxD = new Date(yr, m + 1, 0).getDate();
    d.setFullYear(yr, m, Math.min(dy, maxD));
  } else {
    return null;
  }

  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/**
 * ============================================================================
 * AUTENTIKASI: LOGIN & BUAT AKUN BARU
 * ============================================================================
 */
function loginUser(username, password) {
  try {
    initDatabase();
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);
    const data = sheet.getDataRange().getValues();

    const cleanUser = String(username || '').trim().toLowerCase();
    const passHash = hashPassword(password || '');

    if (!cleanUser || !password) {
      return { success: false, message: 'Username dan password wajib diisi.' };
    }

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (String(row[1]).trim().toLowerCase() === cleanUser && String(row[2]).trim() === passHash) {
        const userObj = {
          userId: String(row[0]),
          username: String(row[1]),
          fullName: String(row[3]),
          email: String(row[4]),
          accountType: String(row[5])
        };
        return {
          success: true,
          user: userObj,
          appData: buildDashboardPayload(ss, userObj.userId)
        };
      }
    }

    return {
      success: false,
      message: 'Username tidak ditemukan atau password salah. Silakan klik tab "Buat Akun Baru" jika belum mendaftar.'
    };
  } catch (err) {
    return {
      success: false,
      message: 'Error Server: ' + err.message
    };
  }
}

function registerUser(payload) {
  try {
    if (!payload || typeof payload !== 'object') {
      return { success: false, message: 'Data pendaftaran kosong.' };
    }

    initDatabase();
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.USERS);
    const data = sheet.getDataRange().getValues();

    const username = String(payload.username || '').trim().toLowerCase();
    const password = String(payload.password || '').trim();
    const fullName = String(payload.fullName || '').trim();
    const email = String(payload.email || '').trim();
    const accountType = String(payload.accountType || 'Family Account').trim();

    if (!username || !password || !fullName) {
      return { success: false, message: 'Nama lengkap, username, dan password wajib diisi.' };
    }

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]).trim().toLowerCase() === username) {
        return { success: false, message: 'Username "' + username + '" sudah terdaftar. Silakan langsung login atau pakai username lain.' };
      }
    }

    const newUserId = 'USR-' + new Date().getTime();
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([
      newUserId,
      username,
      hashPassword(password),
      fullName,
      email,
      accountType,
      nowStr
    ]);
    SpreadsheetApp.flush();

    const userObj = {
      userId: newUserId,
      username: username,
      fullName: fullName,
      email: email,
      accountType: accountType
    };

    return {
      success: true,
      user: userObj,
      appData: buildDashboardPayload(ss, newUserId)
    };
  } catch (err) {
    return {
      success: false,
      message: 'Gagal mendaftar ke Sheets: ' + err.message
    };
  }
}

/**
 * ============================================================================
 * AMBIL & KELOLA DATA DASHBOARD + FAMILY + KALENDER MANDIRI
 * ============================================================================
 */
function getDashboardData(userId) {
  try {
    initDatabase();
    const ss = getDbSpreadsheet();
    return {
      success: true,
      appData: buildDashboardPayload(ss, userId)
    };
  } catch (err) {
    return {
      success: false,
      message: err.message
    };
  }
}

function buildDashboardPayload(ss, userId) {
  const readSheetByUser = function (sheetName, mapper) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return [];
    const rows = sheet.getDataRange().getValues();
    const result = [];
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]) === String(userId)) {
        result.push(mapper(rows[i]));
      }
    }
    return result;
  };

  const formatDateStr = function (val) {
    if (!val) return '';
    if (val instanceof Date) {
      return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
    return String(val);
  };

  return {
    kewajiban: readSheetByUser(APP_CONFIG.SHEETS.KEWAJIBAN, function (r) {
      return {
        id: String(r[0]),
        nama: String(r[2]),
        kategori: String(r[3]),
        nominal: Number(r[4]) || 0,
        jatuhTempo: formatDateStr(r[5]),
        status: String(r[6]),
        siklus: String(r[7] || 'Bulanan'),
        metodeBayar: String(r[8] || 'Transfer Bank'),
        anggota: String(r[9] || 'Pribadi')
      };
    }),
    kendaraan: readSheetByUser(APP_CONFIG.SHEETS.KENDARAAN, function (r) {
      return {
        id: String(r[0]),
        namaKendaraan: String(r[2]),
        platNomor: String(r[3]),
        pajakSTNK: formatDateStr(r[4]),
        jadwalServis: formatDateStr(r[5]),
        asuransi: String(r[6]),
        estimasiBiaya: Number(r[7]) || 0,
        pemilik: String(r[8] || 'Pribadi')
      };
    }),
    dokumen: readSheetByUser(APP_CONFIG.SHEETS.DOKUMEN, function (r) {
      return {
        id: String(r[0]),
        jenisDokumen: String(r[2]),
        nomorDokumen: String(r[3]),
        pemilik: String(r[4] || 'Pribadi'),
        berlakuHingga: formatDateStr(r[5]),
        status: String(r[6])
      };
    }),
    keluarga: readSheetByUser(APP_CONFIG.SHEETS.KELUARGA, function (r) {
      // Kompatibel dengan format 5 kolom lama maupun 8 kolom baru
      if (r.length >= 8) {
        return {
          id: String(r[0]),
          namaAnggota: String(r[2]),
          peran: String(r[3]),
          tanggalLahir: formatDateStr(r[4]),
          nomorWA: String(r[5] || ''),
          budgetBulanan: Number(r[6]) || 0,
          keterangan: String(r[7] || '-')
        };
      }
      return {
        id: String(r[0]),
        namaAnggota: String(r[2]),
        peran: String(r[3]),
        tanggalLahir: '',
        nomorWA: '',
        budgetBulanan: 0,
        keterangan: String(r[4] || '-')
      };
    }),
    kalenderCatatan: readSheetByUser(APP_CONFIG.SHEETS.KALENDER, function (r) {
      return {
        id: String(r[0]),
        judul: String(r[2]),
        kategoriTanggal: String(r[3] || 'Catatan Harian'),
        tanggal: formatDateStr(r[4]),
        catatan: String(r[5] || ''),
        berulangTahunan: String(r[6]).toLowerCase() === 'true' || r[6] === true
      };
    }),
    spreadsheetUrl: ss.getUrl()
  };
}

function deleteRowByUserAndId(ss, sheetName, userId, itemId) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === String(itemId) && String(data[i][1]) === String(userId)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  SpreadsheetApp.flush();
}

/**
 * CRUD Kalender Mandiri & Tanggal Biasa / Spesial
 */
function addKalenderCatatan(userId, item) {
  try {
    initDatabase();
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.KALENDER);
    const newId = item.id || ('CAL-' + new Date().getTime());
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    const cleanItem = {
      id: newId,
      judul: String(item.judul || ''),
      kategoriTanggal: String(item.kategoriTanggal || 'Catatan Harian'),
      tanggal: String(item.tanggal || ''),
      catatan: String(item.catatan || ''),
      berulangTahunan: Boolean(item.berulangTahunan)
    };

    sheet.appendRow([
      cleanItem.id,
      String(userId),
      cleanItem.judul,
      cleanItem.kategoriTanggal,
      cleanItem.tanggal,
      cleanItem.catatan,
      cleanItem.berulangTahunan,
      nowStr
    ]);
    SpreadsheetApp.flush();

    let calendarSynced = false;
    if (item.autoCalendar === true && cleanItem.tanggal) {
      calendarSynced = syncNoteToGoogleCalendar(cleanItem);
    }

    return {
      success: true,
      calendarSynced: calendarSynced,
      appData: buildDashboardPayload(ss, userId)
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function deleteKalenderCatatan(userId, itemId) {
  try {
    const ss = getDbSpreadsheet();
    deleteRowByUserAndId(ss, APP_CONFIG.SHEETS.KALENDER, userId, itemId);
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Tambah Kewajiban Baru + Otomatis Catat ke Google Calendar
 */
function addKewajiban(userId, item) {
  try {
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.KEWAJIBAN);
    const newId = item.id || ('KWJ-' + new Date().getTime());
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    const cleanItem = {
      id: newId,
      nama: String(item.nama || ''),
      kategori: String(item.kategori || 'Subscription'),
      nominal: Number(item.nominal) || 0,
      jatuhTempo: String(item.jatuhTempo || ''),
      status: String(item.status || 'Belum Lunas'),
      siklus: String(item.siklus || 'Bulanan'),
      metodeBayar: String(item.metodeBayar || 'Transfer Bank'),
      anggota: String(item.anggota || 'Pribadi')
    };

    sheet.appendRow([
      cleanItem.id,
      String(userId),
      cleanItem.nama,
      cleanItem.kategori,
      cleanItem.nominal,
      cleanItem.jatuhTempo,
      cleanItem.status,
      cleanItem.siklus,
      cleanItem.metodeBayar,
      cleanItem.anggota,
      nowStr
    ]);
    SpreadsheetApp.flush();

    let calendarSynced = false;
    if (item.autoCalendar !== false && cleanItem.jatuhTempo) {
      calendarSynced = syncItemToGoogleCalendar(cleanItem);
    }

    return {
      success: true,
      calendarSynced: calendarSynced,
      appData: buildDashboardPayload(ss, userId)
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Batch Simpan Hasil AI (Kewajiban + Catatan Kalender sekaligus)
 */
function saveAIBatch(userId, kewajibanList, kalenderList) {
  try {
    initDatabase();
    const ss = getDbSpreadsheet();
    const kwjSheet = ss.getSheetByName(APP_CONFIG.SHEETS.KEWAJIBAN);
    const calSheet = ss.getSheetByName(APP_CONFIG.SHEETS.KALENDER);
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    (kewajibanList || []).forEach(function (item, idx) {
      const cleanItem = {
        id: item.id || ('KWJ-' + (new Date().getTime() + idx)),
        nama: String(item.nama || 'Tagihan Baru'),
        kategori: String(item.kategori || 'Tagihan'),
        nominal: Number(item.nominal) || 0,
        jatuhTempo: String(item.jatuhTempo || ''),
        status: 'Belum Lunas',
        siklus: String(item.siklus || 'Bulanan'),
        metodeBayar: String(item.metodeBayar || 'Transfer / E-Wallet'),
        anggota: String(item.anggota || 'Pribadi')
      };
      kwjSheet.appendRow([
        cleanItem.id,
        String(userId),
        cleanItem.nama,
        cleanItem.kategori,
        cleanItem.nominal,
        cleanItem.jatuhTempo,
        cleanItem.status,
        cleanItem.siklus,
        cleanItem.metodeBayar,
        cleanItem.anggota,
        nowStr
      ]);
      if (item.autoCalendar !== false && cleanItem.jatuhTempo) {
        syncItemToGoogleCalendar(cleanItem);
      }
    });

    (kalenderList || []).forEach(function (note, idx) {
      const cleanNote = {
        id: note.id || ('CAL-' + (new Date().getTime() + 100 + idx)),
        judul: String(note.judul || 'Agenda Baru'),
        kategoriTanggal: String(note.kategoriTanggal || 'Catatan Harian'),
        tanggal: String(note.tanggal || ''),
        catatan: String(note.catatan || ''),
        berulangTahunan: Boolean(note.berulangTahunan)
      };
      calSheet.appendRow([
        cleanNote.id,
        String(userId),
        cleanNote.judul,
        cleanNote.kategoriTanggal,
        cleanNote.tanggal,
        cleanNote.catatan,
        cleanNote.berulangTahunan,
        nowStr
      ]);
      if (note.autoCalendar === true && cleanNote.tanggal) {
        syncNoteToGoogleCalendar(cleanNote);
      }
    });

    SpreadsheetApp.flush();
    return {
      success: true,
      appData: buildDashboardPayload(ss, userId)
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function pushSingleItemToCalendar(item) {
  const ok = syncItemToGoogleCalendar(item);
  return { success: ok };
}

function updateKewajibanNominal(userId, itemId, delta) {
  try {
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.KEWAJIBAN);
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(itemId) && String(data[i][1]) === String(userId)) {
        const currentVal = Number(data[i][4]) || 0;
        const updatedVal = Math.max(0, currentVal + Number(delta));
        sheet.getRange(i + 1, 5).setValue(updatedVal);
        break;
      }
    }
    SpreadsheetApp.flush();
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Toggle Status Lunas + AUTO-ROLLOVER OTOMATIS UNTUK SIKLUS HARIAN / BULANAN / TAHUNAN
 */
function toggleStatusKewajiban(userId, itemId) {
  try {
    const ss = getDbSpreadsheet();
    const sheet = ss.getSheetByName(APP_CONFIG.SHEETS.KEWAJIBAN);
    const data = sheet.getDataRange().getValues();

    let rolloverCreated = false;
    let nextDueDateStr = '';
    let calendarSynced = false;

    const formatDateStr = function (val) {
      if (!val) return '';
      if (val instanceof Date) {
        return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      return String(val);
    };

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(itemId) && String(data[i][1]) === String(userId)) {
        const currentStatus = String(data[i][6]);
        const nextStatus = (currentStatus === 'Lunas') ? 'Belum Lunas' : 'Lunas';
        sheet.getRange(i + 1, 7).setValue(nextStatus);

        if (nextStatus === 'Lunas') {
          const nama = String(data[i][2]);
          const kategori = String(data[i][3]);
          const nominal = Number(data[i][4]) || 0;
          const jatuhTempo = formatDateStr(data[i][5]);
          const siklus = String(data[i][7] || 'Bulanan');
          const metodeBayar = String(data[i][8] || 'Transfer Bank');
          const anggota = String(data[i][9] || 'Pribadi');

          const computedNext = calculateNextDueDate(jatuhTempo, siklus);
          if (computedNext) {
            let alreadyExists = false;
            for (let k = 1; k < data.length; k++) {
              if (
                String(data[k][1]) === String(userId) &&
                String(data[k][2]).toLowerCase() === nama.toLowerCase() &&
                formatDateStr(data[k][5]) === computedNext
              ) {
                alreadyExists = true;
                break;
              }
            }

            if (!alreadyExists) {
              const nextId = 'KWJ-' + (new Date().getTime() + 1);
              const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
              sheet.appendRow([
                nextId,
                String(userId),
                nama,
                kategori,
                nominal,
                computedNext,
                'Belum Lunas',
                siklus,
                metodeBayar,
                anggota,
                nowStr
              ]);
              rolloverCreated = true;
              nextDueDateStr = computedNext;

              calendarSynced = syncItemToGoogleCalendar({
                nama: nama,
                kategori: kategori,
                nominal: nominal,
                jatuhTempo: computedNext,
                siklus: siklus,
                metodeBayar: metodeBayar,
                anggota: anggota
              });
            }
          }
        }
        break;
      }
    }

    SpreadsheetApp.flush();
    return {
      success: true,
      rolloverCreated: rolloverCreated,
      nextDueDate: nextDueDateStr,
      calendarSynced: calendarSynced,
      appData: buildDashboardPayload(ss, userId)
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function deleteKewajiban(userId, itemId) {
  try {
    const ss = getDbSpreadsheet();
    deleteRowByUserAndId(ss, APP_CONFIG.SHEETS.KEWAJIBAN, userId, itemId);
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function addKendaraan(userId, item) {
  try {
    initDatabase();
    const ss = getDbSpreadsheet();
    ss.getSheetByName(APP_CONFIG.SHEETS.KENDARAAN).appendRow([
      item.id || ('KND-' + new Date().getTime()),
      String(userId),
      String(item.namaKendaraan || ''),
      String(item.platNomor || ''),
      String(item.pajakSTNK || ''),
      String(item.jadwalServis || ''),
      String(item.asuransi || '-'),
      Number(item.estimasiBiaya) || 0,
      String(item.pemilik || 'Pribadi')
    ]);
    SpreadsheetApp.flush();
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function deleteKendaraan(userId, itemId) {
  try {
    const ss = getDbSpreadsheet();
    deleteRowByUserAndId(ss, APP_CONFIG.SHEETS.KENDARAAN, userId, itemId);
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function addDokumen(userId, item) {
  try {
    const ss = getDbSpreadsheet();
    ss.getSheetByName(APP_CONFIG.SHEETS.DOKUMEN).appendRow([
      item.id || ('DOK-' + new Date().getTime()),
      String(userId),
      String(item.jenisDokumen || ''),
      String(item.nomorDokumen || ''),
      String(item.pemilik || 'Pribadi'),
      String(item.berlakuHingga || ''),
      String(item.status || 'Aktif')
    ]);
    SpreadsheetApp.flush();
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function deleteDokumen(userId, itemId) {
  try {
    const ss = getDbSpreadsheet();
    deleteRowByUserAndId(ss, APP_CONFIG.SHEETS.DOKUMEN, userId, itemId);
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Tambah Anggota Keluarga + Otomatisasi Ulang Tahun ke Kalender Mandiri
 */
function addKeluarga(userId, item) {
  try {
    initDatabase();
    const ss = getDbSpreadsheet();
    const namaAnggota = String(item.namaAnggota || '').trim();
    const peran = String(item.peran || '').trim();
    const tanggalLahir = String(item.tanggalLahir || '').trim();
    const nomorWA = String(item.nomorWA || '').trim();
    const budgetBulanan = Number(item.budgetBulanan) || 0;
    const keterangan = String(item.keterangan || '-').trim();

    ss.getSheetByName(APP_CONFIG.SHEETS.KELUARGA).appendRow([
      item.id || ('KEL-' + new Date().getTime()),
      String(userId),
      namaAnggota,
      peran,
      tanggalLahir,
      nomorWA,
      budgetBulanan,
      keterangan
    ]);

    // Otomatis buat agenda Ulang Tahun tahunan di Kalender Mandiri jika TanggalLahir diisi
    if (tanggalLahir && tanggalLahir.length >= 10) {
      const calSheet = ss.getSheetByName(APP_CONFIG.SHEETS.KALENDER);
      const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      const bdayTitle = 'Ultah ' + namaAnggota + ' (' + peran + ')';
      calSheet.appendRow([
        item.autoBdayId || ('CAL-' + (new Date().getTime() + 5)),
        String(userId),
        bdayTitle,
        'Ulang Tahun',
        tanggalLahir,
        'Otomatis dari profil Family Management',
        true,
        nowStr
      ]);
      if (item.syncBdayGoogleCal === true) {
        syncNoteToGoogleCalendar({
          judul: bdayTitle,
          kategoriTanggal: 'Ulang Tahun',
          tanggal: tanggalLahir,
          catatan: 'Ulang Tahun Anggota Keluarga (' + peran + ')',
          berulangTahunan: true
        });
      }
    }

    SpreadsheetApp.flush();
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function deleteKeluarga(userId, itemId) {
  try {
    const ss = getDbSpreadsheet();
    deleteRowByUserAndId(ss, APP_CONFIG.SHEETS.KELUARGA, userId, itemId);
    return { success: true, appData: buildDashboardPayload(ss, userId) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

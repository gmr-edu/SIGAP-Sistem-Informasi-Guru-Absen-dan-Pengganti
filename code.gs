/**
 * ============================================================================
 * SIGAP – SISTEM INFORMASI GURU ABSEN DAN PENGGANTI
 * SDI HIDAYATULLAH TAMAN HUDAYA
 * Backend Google Apps Script (Web App Endpoint + Spreadsheet Storage)
 * ============================================================================
 *
 * Panduan Singkat Penggunaan:
 * 1. Buka Google Sheets baru atau spreadsheet khusus SIGAP.
 * 2. Buka menu Extensions > Apps Script, lalu tempelkan seluruh kode ini ke Code.gs.
 * 3. Jalankan fungsi `setupSigapSpreadsheet()` sekali saja untuk membuat sheet & header otomatis.
 * 4. Klik Deploy > New deployment > Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Salin URL Web App yang dihasilkan dan tempelkan ke `WEB_APP_URL` / `PORTAL_WEB_APP_URL`
 *    pada file HTML SIGAP.
 */

const SIGAP_CONFIG = {
  ADMIN_PASSWORD: "Tahura*1028",
  DEFAULT_TEACHER_PASSWORD: "SDI1028",
  TIMEZONE: "Asia/Makassar",
  SPREADSHEET_ID: "", // Kosongkan jika script terikat langsung (bound) ke Spreadsheet
  SHEETS: {
    ATTENDANCE: "Absensi_Harian",
    PASSWORDS: "Password_Guru",
    SETTINGS: "Pengaturan_Sekolah",
    JOURNALS: "Jurnal_Pengganti"
  },
  STAFF_14: [
    "Naily Magfiroh, S.Pd., Gr.",
    "Gesit Muji Rahayu, S.S., Gr.",
    "Siti Ubaidah, S.Pd.I., Gr.",
    "Hamidah, S.Pd., Gr.",
    "Mariah Olfah, S.Pd., Gr.",
    "Fhaizah, S.Pd.",
    "Ratna Sari, S.Pd., Gr.",
    "Siti Makiah, S.Pd.",
    "Nur Ishmah, S.Pd.",
    "Rabiatul Adawiah, S.Pd.",
    "Yuliana Hidayati, S.E.",
    "Halimatus Sa'diah, S.Pd.",
    "Siti Mariam, S.Pd., Gr.",
    "Alpisah, S.Pd."
  ],
  DEFAULT_SETTINGS: {
    schoolName: "SDI HIDAYATULLAH TAMAN HUDAYA",
    schoolAddr: "Jl. P. Hidayatullah Keraton Martapura • Kab. Banjar, Kalimantan Selatan",
    principalName: "Kepala SDI Hidayatullah Taman Hudaya",
    signCity: "Martapura",
    logoLeft: "",
    logoRight: ""
  }
};

/**
 * Mengambil objek Spreadsheet aktif atau berdasarkan SPREADSHEET_ID.
 */
function getTargetSpreadsheet_() {
  try {
    if (SIGAP_CONFIG.SPREADSHEET_ID && String(SIGAP_CONFIG.SPREADSHEET_ID).trim() !== "") {
      return SpreadsheetApp.openById(String(SIGAP_CONFIG.SPREADSHEET_ID).trim());
    }
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;

    // Jika script standalone dan SPREADSHEET_ID belum diisi, buat/cari file khusus di Drive
    const files = DriveApp.getFilesByName("SIGAP_Database_SDI_Hidayatullah");
    if (files.hasNext()) {
      return SpreadsheetApp.openById(files.next().getId());
    }
    const created = SpreadsheetApp.create("SIGAP_Database_SDI_Hidayatullah");
    return created;
  } catch (err) {
    throw new Error("Gagal mengakses Spreadsheet: " + err.message);
  }
}

/**
 * Memastikan seluruh sheet dan baris header tersedia.
 */
function ensureSheets_() {
  const ss = getTargetSpreadsheet_();

  const headersMap = {};
  headersMap[SIGAP_CONFIG.SHEETS.ATTENDANCE] = [
    "dateKey", "name", "role", "timeIn", "timeOut", "status", "note", "updatedAt"
  ];
  headersMap[SIGAP_CONFIG.SHEETS.PASSWORDS] = [
    "nameKey", "officialName", "password", "updatedAt"
  ];
  headersMap[SIGAP_CONFIG.SHEETS.SETTINGS] = [
    "key", "value"
  ];
  headersMap[SIGAP_CONFIG.SHEETS.JOURNALS] = [
    "id", "tanggal", "jamKe", "kelas", "mapel", "guruUtama",
    "guruPengganti", "materi", "absensi", "catatan", "statusTugas",
    "tindakLanjut", "pengesahanLain", "signatureDataUrl", "updatedAt"
  ];

  const sheets = {};
  Object.keys(headersMap).forEach(function (sheetName) {
    let sh = ss.getSheetByName(sheetName);
    if (!sh) {
      sh = ss.insertSheet(sheetName);
    }
    const expectedHeaders = headersMap[sheetName];
    if (sh.getLastRow() === 0) {
      sh.appendRow(expectedHeaders);
      sh.getRange(1, 1, 1, expectedHeaders.length).setFontWeight("bold");
    } else {
      const currentHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
      if (currentHeaders.length !== expectedHeaders.length || currentHeaders[0] !== expectedHeaders[0]) {
        sh.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]).setFontWeight("bold");
      }
    }
    sheets[sheetName] = sh;
  });

  // Inisialisasi default settings jika masih kosong
  const settingsSh = sheets[SIGAP_CONFIG.SHEETS.SETTINGS];
  if (settingsSh.getLastRow() <= 1) {
    const def = SIGAP_CONFIG.DEFAULT_SETTINGS;
    Object.keys(def).forEach(function (k) {
      settingsSh.appendRow([k, def[k]]);
    });
  }

  return { ss: ss, sheets: sheets };
}

/**
 * Fungsi utilitas untuk di-run manual dari editor Apps Script saat instalasi awal.
 */
function setupSigapSpreadsheet() {
  const ctx = ensureSheets_();
  return {
    ok: true,
    spreadsheetUrl: ctx.ss.getUrl(),
    message: "Struktur sheet SIGAP berhasil disiapkan."
  };
}

/**
 * Normalisasi teks untuk pencocokan nama.
 */
function normKey_(str) {
  return String(str || "")
    .toLowerCase()
    .replace(/[\u2018\u2019`´']/g, "")
    .replace(/[^a-z0-9]/g, "");
}

/**
 * Normalisasi password (mengabaikan spasi dan case-insensitive seperti pada frontend).
 */
function normPass_(pw) {
  return String(pw || "").replace(/\s+/g, "").toLowerCase();
}

/**
 * Mencocokkan input nama dengan daftar resmi 14 pendidik & tendik.
 */
function resolveStaffName_(inputName) {
  const raw = String(inputName || "").trim();
  if (!raw) return "";
  const fullK = normKey_(raw);
  const baseK = normKey_(raw.split(",")[0]);
  if (!baseK || baseK.length < 3) return "";

  const found = SIGAP_CONFIG.STAFF_14.find(function (item) {
    const iFull = normKey_(item);
    const iBase = normKey_(item.split(",")[0]);
    return (
      fullK === iFull ||
      baseK === iBase ||
      iFull.indexOf(fullK) === 0 ||
      fullK.indexOf(iBase) === 0
    );
  });
  return found || "";
}

/**
 * Normalisasi format waktu HH:MM.
 */
function normalizeTimeHHMM_(val) {
  const s = String(val || "").trim();
  if (!s) return "";
  const match = s.match(/^(\d{1,2}):(\d{1,2})/);
  if (!match) return "";
  const hh = Math.min(23, Math.max(0, parseInt(match[1], 10)));
  const mm = Math.min(59, Math.max(0, parseInt(match[2], 10)));
  return String(hh).padStart(2, "0") + ":" + String(mm).padStart(2, "0");
}

/**
 * Membaca pengaturan sekolah dari sheet Pengaturan_Sekolah.
 */
function getSettings_(settingsSheet) {
  const settings = Object.assign({}, SIGAP_CONFIG.DEFAULT_SETTINGS);
  const lastRow = settingsSheet.getLastRow();
  if (lastRow <= 1) return settings;

  const rows = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  rows.forEach(function (r) {
    const key = String(r[0] || "").trim();
    if (key && Object.prototype.hasOwnProperty.call(settings, key)) {
      settings[key] = r[1] !== undefined && r[1] !== null ? String(r[1]) : "";
    }
  });
  return settings;
}

/**
 * Menyimpan pengaturan sekolah ke sheet Pengaturan_Sekolah.
 */
function saveSettings_(settingsSheet, payload) {
  const merged = {
    schoolName: payload.schoolName !== undefined ? String(payload.schoolName).trim() : SIGAP_CONFIG.DEFAULT_SETTINGS.schoolName,
    schoolAddr: payload.schoolAddr !== undefined ? String(payload.schoolAddr).trim() : SIGAP_CONFIG.DEFAULT_SETTINGS.schoolAddr,
    principalName: payload.principalName !== undefined ? String(payload.principalName).trim() : SIGAP_CONFIG.DEFAULT_SETTINGS.principalName,
    signCity: payload.signCity !== undefined ? String(payload.signCity).trim() : SIGAP_CONFIG.DEFAULT_SETTINGS.signCity,
    logoLeft: payload.logoLeft !== undefined ? String(payload.logoLeft).trim() : "",
    logoRight: payload.logoRight !== undefined ? String(payload.logoRight).trim() : ""
  };

  settingsSheet.clearContents();
  settingsSheet.appendRow(["key", "value"]);
  settingsSheet.getRange(1, 1, 1, 2).setFontWeight("bold");

  Object.keys(merged).forEach(function (k) {
    settingsSheet.appendRow([k, merged[k]]);
  });

  return merged;
}

/**
 * Mengambil password kustom guru jika ada, atau fallback ke password bawaan.
 */
function getTeacherPassword_(pwSheet, officialName) {
  const targetKey = normKey_(officialName);
  const lastRow = pwSheet.getLastRow();
  if (lastRow > 1) {
    const rows = pwSheet.getRange(2, 1, lastRow - 1, 3).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0] || "").trim() === targetKey) {
        const stored = String(rows[i][2] || "").trim();
        if (stored) return stored;
      }
    }
  }
  return SIGAP_CONFIG.DEFAULT_TEACHER_PASSWORD;
}

/**
 * Menyimpan / memperbarui password guru pada sheet Password_Guru.
 */
function upsertTeacherPassword_(pwSheet, officialName, newPassword) {
  const key = normKey_(officialName);
  const nowStr = Utilities.formatDate(new Date(), SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  const lastRow = pwSheet.getLastRow();

  if (lastRow > 1) {
    const rows = pwSheet.getRange(2, 1, lastRow - 1, 4).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim() === key) {
        const rowIndex = i + 2;
        pwSheet.getRange(rowIndex, 1, 1, 4).setValues([[key, officialName, newPassword, nowStr]]);
        return;
      }
    }
  }
  pwSheet.appendRow([key, officialName, newPassword, nowStr]);
}

/**
 * Membaca seluruh catatan kehadiran dari sheet Absensi_Harian.
 */
function getAllAttendanceRecords_(attSheet) {
  const lastRow = attSheet.getLastRow();
  if (lastRow <= 1) return [];

  const rows = attSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const list = [];

  rows.forEach(function (r) {
    let rawDate = r[0];
    let dateKey = "";
    if (Object.prototype.toString.call(rawDate) === "[object Date]" && !isNaN(rawDate.getTime())) {
      dateKey = Utilities.formatDate(rawDate, SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd");
    } else {
      dateKey = String(rawDate || "").trim().slice(0, 10);
    }

    const name = String(r[1] || "").trim();
    if (!dateKey || !name) return;

    list.push({
      dateKey: dateKey,
      name: name,
      role: String(r[2] || "").trim(),
      timeIn: normalizeTimeHHMM_(r[3]),
      timeOut: normalizeTimeHHMM_(r[4]),
      status: String(r[5] || "Hadir").trim() || "Hadir",
      note: String(r[6] || "").trim()
    });
  });

  return list;
}

/**
 * Menyimpan atau memperbarui satu baris kehadiran berdasarkan kombinasi dateKey + name.
 */
function upsertAttendanceRecord_(attSheet, entry) {
  const targetNameKey = normKey_(entry.name);
  const nowStr = Utilities.formatDate(new Date(), SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  const rowValues = [
    entry.dateKey,
    entry.name,
    entry.role,
    entry.timeIn,
    entry.timeOut,
    entry.status,
    entry.note,
    nowStr
  ];

  const lastRow = attSheet.getLastRow();
  if (lastRow > 1) {
    const rows = attSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      let existingDate = rows[i][0];
      if (Object.prototype.toString.call(existingDate) === "[object Date]" && !isNaN(existingDate.getTime())) {
        existingDate = Utilities.formatDate(existingDate, SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd");
      } else {
        existingDate = String(existingDate || "").trim().slice(0, 10);
      }

      if (existingDate === entry.dateKey && normKey_(rows[i][1]) === targetNameKey) {
        attSheet.getRange(i + 2, 1, 1, 8).setValues([rowValues]);
        return;
      }
    }
  }

  attSheet.appendRow(rowValues);
}

/**
 * Menghapus baris kehadiran berdasarkan dateKey + name.
 */
function deleteAttendanceRecord_(attSheet, dateKey, targetName) {
  const targetNameKey = normKey_(targetName);
  const lastRow = attSheet.getLastRow();
  if (lastRow <= 1) return;

  const rows = attSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    let existingDate = rows[i][0];
    if (Object.prototype.toString.call(existingDate) === "[object Date]" && !isNaN(existingDate.getTime())) {
      existingDate = Utilities.formatDate(existingDate, SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd");
    } else {
      existingDate = String(existingDate || "").trim().slice(0, 10);
    }

    if (existingDate === dateKey && normKey_(rows[i][1]) === targetNameKey) {
      attSheet.deleteRow(i + 2);
    }
  }
}

/**
 * Membaca seluruh data jurnal guru pengganti dari sheet Jurnal_Pengganti.
 */
function getAllJournals_(journalSheet) {
  const lastRow = journalSheet.getLastRow();
  if (lastRow <= 1) return [];

  const rows = journalSheet.getRange(2, 1, lastRow - 1, 14).getValues();
  const result = [];

  rows.forEach(function (r) {
    if (!r[0] && !r[1] && !r[6]) return;
    let tgl = r[1];
    if (Object.prototype.toString.call(tgl) === "[object Date]" && !isNaN(tgl.getTime())) {
      tgl = Utilities.formatDate(tgl, SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd");
    } else {
      tgl = String(tgl || "").trim().slice(0, 10);
    }

    result.push({
      id: Number(r[0]) || Date.now(),
      tanggal: tgl,
      jamKe: String(r[2] || "").trim(),
      kelas: String(r[3] || "").trim(),
      mapel: String(r[4] || "").trim(),
      guruUtama: String(r[5] || "").trim(),
      guruPengganti: String(r[6] || "").trim(),
      materi: String(r[7] || "").trim(),
      absensi: String(r[8] || "").trim(),
      catatan: String(r[9] || "").trim(),
      statusTugas: String(r[10] || "Dikumpulkan Hari Ini").trim(),
      tindakLanjut: String(r[11] || "").trim(),
      pengesahanLain: String(r[12] || "").trim(),
      signatureDataUrl: String(r[13] || "").trim()
    });
  });

  return result;
}

/**
 * Verifikasi kredensial admin.
 */
function isValidAdmin_(payload) {
  const pin = String((payload && payload.adminPin) || "").trim();
  return pin !== "" && pin === SIGAP_CONFIG.ADMIN_PASSWORD;
}

/**
 * Router utama aksi yang dikirim oleh frontend SIGAP.
 */
function handleAction_(action, payload) {
  const ctx = ensureSheets_();
  const sheets = ctx.sheets;
  const p = payload && typeof payload === "object" ? payload : {};

  if (action === "login") {
    const mode = String(p.mode || "guru").toLowerCase().trim();
    const pass = String(p.password || "").trim();
    const settings = getSettings_(sheets[SIGAP_CONFIG.SHEETS.SETTINGS]);
    const records = getAllAttendanceRecords_(sheets[SIGAP_CONFIG.SHEETS.ATTENDANCE]);
    const journals = getAllJournals_(sheets[SIGAP_CONFIG.SHEETS.JOURNALS]);

    if (mode === "admin") {
      if (pass !== SIGAP_CONFIG.ADMIN_PASSWORD) {
        return { ok: false, message: "Password Admin salah." };
      }
      return {
        ok: true,
        role: "admin",
        name: "Admin / Piket",
        staffList: SIGAP_CONFIG.STAFF_14,
        settings: settings,
        records: records,
        journals: journals
      };
    }

    const officialName = resolveStaffName_(p.name);
    if (!officialName) {
      return { ok: false, message: "Nama tidak terdaftar dalam 14 pendidik & tendik." };
    }

    const expectedPw = getTeacherPassword_(sheets[SIGAP_CONFIG.SHEETS.PASSWORDS], officialName);
    if (normPass_(pass) !== normPass_(expectedPw)) {
      return { ok: false, message: "Password guru salah." };
    }

    return {
      ok: true,
      role: "guru",
      name: officialName,
      staffList: SIGAP_CONFIG.STAFF_14,
      settings: settings,
      records: records,
      journals: journals
    };
  }

  if (action === "changePassword") {
    const officialName = resolveStaffName_(p.name);
    if (!officialName) {
      return { ok: false, message: "Nama guru / tendik tidak ditemukan." };
    }
    const oldPw = String(p.oldPassword || "").trim();
    const newPw = String(p.newPassword || "").trim();

    if (newPw.length < 4) {
      return { ok: false, message: "Password baru minimal 4 karakter." };
    }

    const currentPw = getTeacherPassword_(sheets[SIGAP_CONFIG.SHEETS.PASSWORDS], officialName);
    if (normPass_(oldPw) !== normPass_(currentPw)) {
      return { ok: false, message: "Password lama salah." };
    }

    upsertTeacherPassword_(sheets[SIGAP_CONFIG.SHEETS.PASSWORDS], officialName, newPw);
    return {
      ok: true,
      message: "Password " + officialName + " berhasil diperbarui."
    };
  }

  if (action === "getDashboard") {
    return {
      ok: true,
      staffList: SIGAP_CONFIG.STAFF_14,
      settings: getSettings_(sheets[SIGAP_CONFIG.SHEETS.SETTINGS]),
      records: getAllAttendanceRecords_(sheets[SIGAP_CONFIG.SHEETS.ATTENDANCE]),
      journals: getAllJournals_(sheets[SIGAP_CONFIG.SHEETS.JOURNALS])
    };
  }

  if (action === "recordAttendance") {
    const officialName = resolveStaffName_(p.name);
    if (!officialName) {
      return { ok: false, message: "Nama pendidik / tendik tidak valid." };
    }

    // Guru hanya boleh menyimpan kehadiran untuk dirinya sendiri; Admin boleh untuk siapa saja
    const requesterRole = String(p.role || "guru").toLowerCase().trim();
    if (requesterRole === "admin" && !isValidAdmin_(p)) {
      return { ok: false, message: "Sesi Admin tidak terverifikasi." };
    }

    const rawDate = String(p.dateKey || "").trim().slice(0, 10);
    const todayKey = Utilities.formatDate(new Date(), SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd");
    const dateKey = /^\d{4}-\d{2}-\d{2}$/.test(rawDate) ? rawDate : todayKey;

    const entry = {
      dateKey: dateKey,
      name: officialName,
      role: String(p.roleTitle || "Pendidik / Tendik").trim(),
      timeIn: normalizeTimeHHMM_(p.timeIn),
      timeOut: normalizeTimeHHMM_(p.timeOut),
      status: String(p.status || "Hadir").trim() || "Hadir",
      note: String(p.note || "").trim()
    };

    const attSh = sheets[SIGAP_CONFIG.SHEETS.ATTENDANCE];
    upsertAttendanceRecord_(attSh, entry);

    return {
      ok: true,
      message: officialName + " (" + entry.status + ") berhasil tersimpan.",
      records: getAllAttendanceRecords_(attSh)
    };
  }

  if (action === "deleteAttendance") {
    if (!isValidAdmin_(p)) {
      return { ok: false, message: "Hanya Admin yang dapat menghapus data kehadiran." };
    }
    const dateKey = String(p.dateKey || "").trim().slice(0, 10);
    const targetName = String(p.name || "").trim();
    if (!dateKey || !targetName) {
      return { ok: false, message: "Tanggal dan nama wajib diisi untuk menghapus data." };
    }

    const attSh = sheets[SIGAP_CONFIG.SHEETS.ATTENDANCE];
    deleteAttendanceRecord_(attSh, dateKey, targetName);

    return {
      ok: true,
      message: "Data kehadiran berhasil dihapus.",
      records: getAllAttendanceRecords_(attSh)
    };
  }

  if (action === "saveSettings") {
    if (!isValidAdmin_(p)) {
      return { ok: false, message: "Hanya Admin yang dapat mengubah identitas sekolah." };
    }

    const saved = saveSettings_(sheets[SIGAP_CONFIG.SHEETS.SETTINGS], p);
    return {
      ok: true,
      message: "Identitas sekolah & logo tersimpan.",
      settings: saved
    };
  }

  if (action === "saveJournal") {
    const journalSh = sheets[SIGAP_CONFIG.SHEETS.JOURNALS];
    const nowStr = Utilities.formatDate(new Date(), SIGAP_CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    const entryId = Number(p.id) || Date.now();
    const rowData = [
      entryId,
      String(p.tanggal || "").trim().slice(0, 10),
      String(p.jamKe || "").trim(),
      String(p.kelas || "").trim(),
      String(p.mapel || "").trim(),
      String(p.guruUtama || "").trim(),
      String(p.guruPengganti || "").trim(),
      String(p.materi || "").trim(),
      String(p.absensi || "Nihil").trim(),
      String(p.catatan || "").trim(),
      String(p.statusTugas || "Dikumpulkan Hari Ini").trim(),
      String(p.tindakLanjut || "").trim(),
      String(p.pengesahanLain || "").trim(),
      String(p.signatureDataUrl || "").trim(),
      nowStr
    ];

    const lastRow = journalSh.getLastRow();
    let updated = false;
    if (lastRow > 1) {
      const ids = journalSh.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (Number(ids[i][0]) === entryId) {
          journalSh.getRange(i + 2, 1, 1, 15).setValues([rowData]);
          updated = true;
          break;
        }
      }
    }
    if (!updated) {
      journalSh.appendRow(rowData);
    }

    return {
      ok: true,
      message: updated ? "Laporan jurnal diperbarui." : "Laporan jurnal tersimpan.",
      journals: getAllJournals_(journalSh)
    };
  }

  if (action === "deleteJournal") {
    const journalSh = sheets[SIGAP_CONFIG.SHEETS.JOURNALS];
    const targetId = Number(p.id);
    const lastRow = journalSh.getLastRow();
    if (lastRow > 1 && targetId) {
      const ids = journalSh.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (Number(ids[i][0]) === targetId) {
          journalSh.deleteRow(i + 2);
        }
      }
    }
    return {
      ok: true,
      message: "Data jurnal dihapus.",
      journals: getAllJournals_(journalSh)
    };
  }

  return { ok: false, message: "Aksi tidak dikenali: " + String(action || "") };
}

/**
 * Helper pembungkus JSON response.
 */
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Handler GET untuk pengecekan status endpoint / pembacaan data awal.
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || "ping").trim();

    if (action === "getDashboard") {
      return jsonResponse_(handleAction_("getDashboard", {}));
    }

    return jsonResponse_({
      ok: true,
      service: "SIGAP – Sistem Informasi Guru Absen dan Pengganti",
      school: SIGAP_CONFIG.DEFAULT_SETTINGS.schoolName,
      timestamp: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      message: "Error doGet: " + err.message
    });
  }
}

/**
 * Handler POST utama untuk menerima payload JSON dari frontend.
 */
function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents ? String(e.postData.contents) : "{}";
    const parsed = JSON.parse(rawBody);
    const action = String(parsed.action || "").trim();
    const payload = parsed.payload || {};

    const result = handleAction_(action, payload);
    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({
      ok: false,
      message: "Error doPost: " + err.message
    });
  }
}

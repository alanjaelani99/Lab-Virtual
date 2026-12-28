/**
 * ============================================================
 * LAB MAYA ADMINISTRASI SISTEM JARINGAN — SMK WIKRAMA BOGOR
 * Backend Google Spreadsheet (Apps Script)
 * ============================================================
 * Cara pakai singkat:
 * 1. Tempel kode ini ke Code.gs, lalu Save.
 * 2. Jalankan fungsi setupSpreadsheet() sekali (untuk buat sheet & beri izin).
 * 3. Deploy -> New deployment -> Web app:
 *    - Execute as     : Me
 *    - Who has access : Anyone
 * 4. Salin URL /exec ke DEFAULT_GAS_URL pada file HTML.
 */

const SHEET_REKAP = "Rekap_Lab_Maya";
const SHEET_AKUN = "Akun_Siswa";
const SHEET_RESET = "Reset_Log";
const SHEET_DASH = "Dashboard";

const HEADERS_REKAP = [
  "timestamp", "nama", "nis", "rombel", "os", "materi",
  "durasi", "predikat", "serial", "waktuMulai", "nilai", "status"
];
const HEADERS_AKUN = [
  "nis", "nama", "rombel", "username", "salt", "hash", "dibuat", "wajib_ganti"
];
const HEADERS_RESET = ["nis", "epoch", "waktu"];

/**
 * OPSIONAL (DISARANKAN):
 * Isi dengan kunci rahasia jika Anda juga mengirim adminKey dari frontend
 * untuk aksi delete_all, delete_nis, reset_password, delete_account, dan ?akun=1.
 * Biarkan "" jika frontend HTML belum diubah agar tetap kompatibel.
 */
const ADMIN_KEY = "BeloGixs81#";

/**
 * Menu praktis di Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Lab Maya Admin")
    .addItem("Setup / Rapikan Struktur Sheet", "setupSpreadsheet")
    .addItem("Perbarui Dashboard", "buildDashboardSheet_")
    .addToUi();
}

/**
 * Jalankan fungsi ini SEKALI dari editor Apps Script untuk membuat
 * seluruh tab, header, format kolom, warna, dan dashboard.
 */
function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const shAkun = ensureSheet_(ss, SHEET_AKUN, HEADERS_AKUN, "#1e3a8a");
  const shRekap = ensureSheet_(ss, SHEET_REKAP, HEADERS_REKAP, "#0f766e");
  const shReset = ensureSheet_(ss, SHEET_RESET, HEADERS_RESET, "#64748b");

  // Format kolom teks agar NIS/serial tidak berubah jadi angka/notasi ilmiah
  shAkun.getRange("A:A").setNumberFormat("@"); // nis
  shRekap.getRange("C:C").setNumberFormat("@"); // nis
  shRekap.getRange("I:I").setNumberFormat("@"); // serial
  shReset.getRange("A:A").setNumberFormat("@"); // nis

  // Format angka untuk nilai
  shRekap.getRange("K2:K").setNumberFormat("0");

  // Lebar kolom agar nyaman dibaca guru
  setColWidths_(shAkun, [110, 210, 110, 130, 180, 220, 150, 95]);
  setColWidths_(shRekap, [145, 200, 105, 100, 90, 220, 80, 80, 175, 145, 70, 105]);
  setColWidths_(shReset, [110, 140, 160]);

  // Filter otomatis di baris header
  if (!shAkun.getFilter()) shAkun.getRange(1, 1, 1, HEADERS_AKUN.length).createFilter();
  if (!shRekap.getFilter()) shRekap.getRange(1, 1, 1, HEADERS_REKAP.length).createFilter();

  // Validasi dropdown & warna status pada sheet Rekap
  applyRekapConditionalFormatting_(shRekap);

  // Buat / perbarui sheet Dashboard
  buildDashboardSheet_();

  // Hapus "Sheet1" kosong default jika masih ada dan tidak terpakai
  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}

/**
 * HTTP GET Endpoint
 * - ?akun=1  -> daftar akun siswa (tanpa salt/hash)
 * - default  -> seluruh rekap nilai + log reset
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};

    if (params.ping) {
      return jsonResponse_({
        ok: true,
        service: "Lab Maya TJKT",
        time: nowFormatted_()
      });
    }

    if (params.akun) {
      if (!isAdminAuthorized_(params.adminKey)) {
        return jsonResponse_({ ok: false, error: "unauthorized" });
      }
      return jsonResponse_({ ok: true, akun: listAkun_() });
    }

    const sh = getRekapSheet_();
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) {
      return jsonResponse_({ ok: true, records: [], resets: readResets_() });
    }

    const rows = sh.getRange(1, 1, lastRow, HEADERS_REKAP.length).getValues();
    const headers = rows[0];
    const records = [];
    for (let i = 1; i < rows.length; i++) {
      const obj = {};
      for (let j = 0; j < headers.length; j++) {
        const val = rows[i][j];
        obj[headers[j]] = (val instanceof Date) ? formatDate_(val) : val;
      }
      records.push(obj);
    }

    return jsonResponse_({ ok: true, records: records, resets: readResets_() });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

/**
 * HTTP POST Endpoint
 * Menggunakan LockService agar aman saat banyak siswa mendaftar/submit bersamaan.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000); // tunggu hingga 15 detik bila ada transaksi bersamaan

    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    const action = String(data.action || "");

    // Aksi manajemen akun siswa
    if (/^(register|login|change_password|reset_password|delete_account)$/.test(action)) {
      return handleAuth_(data);
    }

    const sh = getRekapSheet_();

    // Hapus semua rekap nilai (admin)
    if (action === "delete_all") {
      if (!isAdminAuthorized_(data.adminKey)) {
        return jsonResponse_({ ok: false, error: "unauthorized" });
      }
      const lastRow = sh.getLastRow();
      if (lastRow > 1) {
        sh.deleteRows(2, lastRow - 1);
      }
      logReset_("*");
      return jsonResponse_({ ok: true, cleared: true });
    }

    // Hapus rekap berdasarkan NIS (admin)
    if (action === "delete_nis") {
      if (!isAdminAuthorized_(data.adminKey)) {
        return jsonResponse_({ ok: false, error: "unauthorized" });
      }
      const nisDel = String(data.nis || "").trim();
      const lr = sh.getLastRow();
      if (nisDel && lr > 1) {
        const nisVals = sh.getRange(2, 3, lr - 1, 1).getValues();
        for (let k = nisVals.length - 1; k >= 0; k--) {
          if (String(nisVals[k][0]).trim() === nisDel) {
            sh.deleteRow(k + 2);
          }
        }
      }
      if (nisDel) logReset_(nisDel);
      return jsonResponse_({ ok: true, deletedNis: nisDel });
    }

    // Default: simpan hasil praktikum / Final Test
    const serial = String(data.serial || "").trim();
    if (serial) {
      const existingLastRow = sh.getLastRow();
      if (existingLastRow > 1) {
        const existingSerials = sh.getRange(2, 9, existingLastRow - 1, 1).getValues();
        for (let r = 0; r < existingSerials.length; r++) {
          if (String(existingSerials[r][0]).trim() === serial) {
            return jsonResponse_({ ok: true, duplicate: true, serial: serial });
          }
        }
      }
    }

    const status = (data.lulus === true || data.lulus === "true")
      ? "LULUS"
      : (data.lulus === false || data.lulus === "false")
        ? "MENGULANG"
        : "";

    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 3).setNumberFormat("@"); // nis
    sh.getRange(nextRow, 9).setNumberFormat("@"); // serial
    sh.getRange(nextRow, 1, 1, HEADERS_REKAP.length).setValues([[
      String(data.timestamp || nowFormatted_()),
      String(data.nama || "").trim(),
      String(data.nis || "").trim(),
      String(data.rombel || "").trim(),
      String(data.os || "").trim(),
      String(data.materi || "").trim(),
      String(data.durasi || "").trim(),
      String(data.predikat || "").trim(),
      serial,
      String(data.waktuMulai || "").trim(),
      (data.nilai === undefined || data.nilai === "") ? "" : Number(data.nilai),
      status
    ]]);

    return jsonResponse_({ ok: true, serial: serial });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/**
 * Penanganan Autentikasi & Akun Siswa
 */
function handleAuth_(d) {
  const sh = getAkunSheet_();
  const action = String(d.action || "");
  const user = String(d.username || "").trim().toLowerCase();
  const row = user ? findAkunRow_(sh, user) : 0;

  if (action === "register") {
    const nis = String(d.nis || "").trim();
    const nama = String(d.nama || "").trim().replace(/\s+/g, " ");
    const rombel = String(d.rombel || "").trim();
    const pw = String(d.password || "");

    if (!/^\d{3,20}$/.test(nis)) return jsonResponse_({ ok: false, error: "invalid_nis" });
    if (nama.length < 3 || !rombel || !user) return jsonResponse_({ ok: false, error: "invalid_data" });
    if (pw.length < 6 || !/[A-Za-z]/.test(pw) || !/[0-9]/.test(pw) || !/[^A-Za-z0-9\s]/.test(pw) || /\s/.test(pw)) {
      return jsonResponse_({ ok: false, error: "weak_password" });
    }

    const n = sh.getLastRow();
    if (n > 1) {
      const nisList = sh.getRange(2, 1, n - 1, 1).getValues();
      for (let i = 0; i < nisList.length; i++) {
        if (String(nisList[i][0]).trim() === nis) {
          return jsonResponse_({ ok: false, error: "nis_exists" });
        }
      }
    }
    if (row) return jsonResponse_({ ok: false, error: "username_exists" });

    const salt = Utilities.getUuid().replace(/-/g, "");
    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 1).setNumberFormat("@"); // paksa NIS tetap teks
    sh.getRange(nextRow, 1, 1, HEADERS_AKUN.length).setValues([[
      nis, nama, rombel, user, salt, hashPw_(salt, pw), nowFormatted_(), ""
    ]]);
    return jsonResponse_({ ok: true, username: user });
  }

  if (action === "reset_password" || action === "delete_account") {
    if (!isAdminAuthorized_(d.adminKey)) {
      return jsonResponse_({ ok: false, error: "unauthorized" });
    }
  }

  if (!row) return jsonResponse_({ ok: false, error: "invalid" });
  const r = sh.getRange(row, 1, 1, HEADERS_AKUN.length).getValues()[0];

  if (action === "login") {
    if (hashPw_(String(r[4]), String(d.password || "")) !== String(r[5])) {
      return jsonResponse_({ ok: false, error: "invalid" });
    }
    return jsonResponse_({
      ok: true,
      akun: {
        nis: String(r[0]),
        nama: String(r[1]),
        rombel: String(r[2]),
        username: String(r[3]),
        mustChange: String(r[7]) === "YA"
      }
    });
  }

  if (action === "change_password") {
    if (hashPw_(String(r[4]), String(d.oldPassword || "")) !== String(r[5])) {
      return jsonResponse_({ ok: false, error: "invalid" });
    }
    const newPw = String(d.newPassword || "");
    if (newPw.length < 6) return jsonResponse_({ ok: false, error: "weak_password" });
    const newSalt = Utilities.getUuid().replace(/-/g, "");
    sh.getRange(row, 5, 1, 4).setValues([[newSalt, hashPw_(newSalt, newPw), r[6], ""]]);
    return jsonResponse_({ ok: true });
  }

  if (action === "reset_password") {
    const newSalt = Utilities.getUuid().replace(/-/g, "");
    sh.getRange(row, 5, 1, 4).setValues([[newSalt, hashPw_(newSalt, String(d.newPassword || "")), r[6], "YA"]]);
    return jsonResponse_({ ok: true });
  }

  if (action === "delete_account") {
    sh.deleteRow(row);
    return jsonResponse_({ ok: true });
  }

  return jsonResponse_({ ok: false, error: "unknown" });
}

/**
 * Helper: Sheet Dashboard Ringkasan untuk Guru
 */
function buildDashboardSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_DASH);
  if (!sh) {
    sh = ss.insertSheet(SHEET_DASH, 0);
  }
  sh.clear();

  // Deteksi pemisah argumen rumus otomatis berdasarkan locale Spreadsheet
  const locale = ss.getSpreadsheetLocale() || "en_US";
  const sep = /^(id|de|fr|es|it|nl|pt|ru|pl)/i.test(locale) ? ";" : ",";

  sh.getRange("A1:E1").merge()
    .setValue("DASHBOARD LAB MAYA ADMINISTRASI SISTEM JARINGAN — SMK WIKRAMA BOGOR")
    .setBackground("#0f172a").setFontColor("#38bdf8")
    .setFontWeight("bold").setFontSize(12)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  sh.setRowHeight(1, 38);

  const summary = [
    ["Indikator", "Nilai"],
    ["Total Akun Siswa Terdaftar", `=COUNTA(${SHEET_AKUN}!A2:A)`],
    ["Total Pengiriman Nilai", `=COUNTA(${SHEET_REKAP}!I2:I)`],
    ["Jumlah LULUS", `=COUNTIF(${SHEET_REKAP}!L2:L${sep}"LULUS")`],
    ["Jumlah MENGULANG", `=COUNTIF(${SHEET_REKAP}!L2:L${sep}"MENGULANG")`],
    ["Rata-rata Nilai", `=IFERROR(AVERAGE(${SHEET_REKAP}!K2:K)${sep}0)`],
    ["Nilai Tertinggi", `=IFERROR(MAX(${SHEET_REKAP}!K2:K)${sep}0)`],
    ["Akun Wajib Ganti Password", `=COUNTIF(${SHEET_AKUN}!H2:H${sep}"YA")`]
  ];

  sh.getRange(3, 1, summary.length, 2).setValues(summary);
  sh.getRange("A3:B3").setBackground("#1e3a8a").setFontColor("#ffffff").setFontWeight("bold");
  sh.getRange("A4:B10").setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange("B8").setNumberFormat("0.0");

  const perOs = [
    ["Kelompok Modul", "Total Submit", "LULUS", "Rata-rata"],
    ["LINUX", `=COUNTIF(${SHEET_REKAP}!E2:E${sep}"LINUX")`, `=COUNTIFS(${SHEET_REKAP}!E2:E${sep}"LINUX"${sep}${SHEET_REKAP}!L2:L${sep}"LULUS")`, `=IFERROR(AVERAGEIF(${SHEET_REKAP}!E2:E${sep}"LINUX"${sep}${SHEET_REKAP}!K2:K)${sep}0)`],
    ["WINDOWS", `=COUNTIF(${SHEET_REKAP}!E2:E${sep}"WINDOWS")`, `=COUNTIFS(${SHEET_REKAP}!E2:E${sep}"WINDOWS"${sep}${SHEET_REKAP}!L2:L${sep}"LULUS")`, `=IFERROR(AVERAGEIF(${SHEET_REKAP}!E2:E${sep}"WINDOWS"${sep}${SHEET_REKAP}!K2:K)${sep}0)`],
    ["CISCO", `=COUNTIF(${SHEET_REKAP}!E2:E${sep}"CISCO")`, `=COUNTIFS(${SHEET_REKAP}!E2:E${sep}"CISCO"${sep}${SHEET_REKAP}!L2:L${sep}"LULUS")`, `=IFERROR(AVERAGEIF(${SHEET_REKAP}!E2:E${sep}"CISCO"${sep}${SHEET_REKAP}!K2:K)${sep}0)`],
    ["MIKROTIK", `=COUNTIF(${SHEET_REKAP}!E2:E${sep}"MIKROTIK")`, `=COUNTIFS(${SHEET_REKAP}!E2:E${sep}"MIKROTIK"${sep}${SHEET_REKAP}!L2:L${sep}"LULUS")`, `=IFERROR(AVERAGEIF(${SHEET_REKAP}!E2:E${sep}"MIKROTIK"${sep}${SHEET_REKAP}!K2:K)${sep}0)`]
  ];

  sh.getRange(12, 1, perOs.length, 4).setValues(perOs);
  sh.getRange("A12:D12").setBackground("#0f766e").setFontColor("#ffffff").setFontWeight("bold");
  sh.getRange("A13:D16").setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange("D13:D16").setNumberFormat("0.0");

  sh.getRange("A18").setValue("Diperbarui: " + nowFormatted_()).setFontColor("#64748b").setFontStyle("italic");
  setColWidths_(sh, [240, 110, 110, 110, 110]);
  sh.setFrozenRows(1);
}

/**
 * Helper umum
 */
function ensureSheet_(ss, name, headers, headerColor) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
  } else {
    const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    const diff = headers.some((h, i) => String(current[i]) !== h);
    if (diff) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  sh.getRange(1, 1, 1, headers.length)
    .setBackground(headerColor)
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");
  sh.setFrozenRows(1);
  return sh;
}

function setColWidths_(sh, widths) {
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
}

function applyRekapConditionalFormatting_(sh) {
  const range = sh.getRange("L2:L");
  const rulePass = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("LULUS")
    .setBackground("#dcfce7").setFontColor("#166534").setBold(true)
    .setRanges([range]).build();
  const ruleFail = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("MENGULANG")
    .setBackground("#ffe4e6").setFontColor("#9f1239").setBold(true)
    .setRanges([range]).build();
  sh.setConditionalFormatRules([rulePass, ruleFail]);
}

function getRekapSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ensureSheet_(ss, SHEET_REKAP, HEADERS_REKAP, "#0f766e");
}

function getAkunSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ensureSheet_(ss, SHEET_AKUN, HEADERS_AKUN, "#1e3a8a");
}

function getResetSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ensureSheet_(ss, SHEET_RESET, HEADERS_RESET, "#64748b");
}

function logReset_(nis) {
  getResetSheet_().appendRow([String(nis), Date.now(), nowFormatted_()]);
}

function readResets_() {
  const sh = getResetSheet_();
  const n = sh.getLastRow();
  if (n <= 1) return [];
  const v = sh.getRange(2, 1, n - 1, 2).getValues();
  return v.map(row => ({ nis: String(row[0]), epoch: Number(row[1]) }));
}

function findAkunRow_(sh, username) {
  const n = sh.getLastRow();
  if (n <= 1) return 0;
  const v = sh.getRange(2, 4, n - 1, 1).getValues();
  const target = String(username).trim().toLowerCase();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim().toLowerCase() === target) return i + 2;
  }
  return 0;
}

function listAkun_() {
  const sh = getAkunSheet_();
  const n = sh.getLastRow();
  if (n <= 1) return [];
  const v = sh.getRange(2, 1, n - 1, HEADERS_AKUN.length).getValues();
  return v.map(r => ({
    nis: String(r[0]),
    nama: String(r[1]),
    rombel: String(r[2]),
    username: String(r[3]),
    dibuat: (r[6] instanceof Date) ? formatDate_(r[6]) : String(r[6]),
    wajibGanti: String(r[7]) === "YA"
  }));
}

function hashPw_(salt, pw) {
  const d = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + "|" + pw,
    Utilities.Charset.UTF_8
  );
  let out = "";
  for (let i = 0; i < d.length; i++) {
    out += ("0" + (d[i] & 255).toString(16)).slice(-2);
  }
  return out;
}

function isAdminAuthorized_(key) {
  if (!ADMIN_KEY) return true;
  return String(key || "") === ADMIN_KEY;
}

function formatDate_(dateObj) {
  return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm:ss");
}

function nowFormatted_() {
  return formatDate_(new Date());
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

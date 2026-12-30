function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.akun) {
      return jsonResponse({ ok: true, akun: listAkun() });
    }
    var sheet = getOrCreateSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return jsonResponse({ ok: true, records: [], resets: readResets() });
    }
    var colCount = Math.min(Math.max(12, sheet.getLastColumn()), 13);
    var rows = sheet.getRange(1, 1, lastRow, colCount).getValues();
    var headers = rows[0];
    var records = [];
    for (var i = 1; i < rows.length; i++) {
      var obj = {};
      for (var j = 0; j < headers.length; j++) {
        obj[headers[j]] = rows[i][j];
      }
      records.push(obj);
    }
    return jsonResponse({ ok: true, records: records, resets: readResets() });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    var sheet = getOrCreateSheet();
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var data = JSON.parse(raw);

    if (data && /^(register|login|change_password|reset_password|delete_account)$/.test(String(data.action))) {
      return handleAuth(data);
    }

    if (data && data.action === "delete_all") {
      var lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        sheet.deleteRows(2, lastRow - 1);
      }
      logReset("*");
      return jsonResponse({ ok: true, cleared: true });
    }

    if (data && data.action === "delete_nis") {
      var nisDel = String(data.nis || "");
      var lr = sheet.getLastRow();
      if (nisDel && lr > 1) {
        var nisVals = sheet.getRange(2, 3, lr - 1, 1).getValues();
        for (var k = nisVals.length - 1; k >= 0; k--) {
          if (String(nisVals[k][0]) === nisDel) {
            sheet.deleteRow(k + 2);
          }
        }
      }
      if (nisDel) logReset(nisDel);
      return jsonResponse({ ok: true, deletedNis: nisDel });
    }

    var serial = String(data.serial || "");
    if (serial) {
      var existingLastRow = sheet.getLastRow();
      if (existingLastRow > 1) {
        var existingSerials = sheet.getRange(2, 9, existingLastRow - 1, 1).getValues();
        for (var r = 0; r < existingSerials.length; r++) {
          if (String(existingSerials[r][0]) === serial) {
            return jsonResponse({ ok: true, duplicate: true, serial: serial });
          }
        }
      }
    }

    sheet.appendRow([
      data.timestamp || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm:ss"),
      String(data.nama || ""),
      String(data.nis || ""),
      String(data.rombel || ""),
      String(data.os || ""),
      String(data.materi || ""),
      String(data.durasi || ""),
      String(data.predikat || ""),
      serial,
      String(data.waktuMulai || ""),
      (data.nilai === undefined || data.nilai === "") ? "" : Number(data.nilai),
      (data.lulus === true || data.lulus === "true") ? "LULUS" : (data.lulus === false || data.lulus === "false") ? "MENGULANG" : "",
      (data.epoch === undefined || data.epoch === "") ? Date.now() : Number(data.epoch)
    ]);

    return jsonResponse({ ok: true, serial: serial });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function getOrCreateSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "Rekap_Lab_Maya";
  var sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
  }
  var headers = ["timestamp", "nama", "nis", "rombel", "os", "materi", "durasi", "predikat", "serial", "waktuMulai", "nilai", "status", "epoch"];
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
  } else {
    var currentHeaders = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    var needsHeader = false;
    for (var i = 0; i < headers.length; i++) {
      if (String(currentHeaders[i]) !== headers[i]) {
        needsHeader = true;
        break;
      }
    }
    if (needsHeader) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  return sh;
}

function getResetSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Reset_Log");
  if (!sh) {
    sh = ss.insertSheet("Reset_Log");
    sh.appendRow(["nis", "epoch", "waktu"]);
  }
  return sh;
}

function logReset(nis) {
  getResetSheet().appendRow([String(nis), Date.now(), new Date()]);
}

function readResets() {
  var sh = getResetSheet();
  var n = sh.getLastRow();
  if (n <= 1) return [];
  var v = sh.getRange(2, 1, n - 1, 2).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    out.push({ nis: String(v[i][0]), epoch: Number(v[i][1]) });
  }
  return out;
}

function getAkunSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Akun_Siswa");
  if (!sh) {
    sh = ss.insertSheet("Akun_Siswa");
    sh.appendRow(["nis", "nama", "rombel", "username", "salt", "hash", "dibuat", "wajib_ganti"]);
  }
  return sh;
}

function hashPw_(salt, pw) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + "|" + pw, Utilities.Charset.UTF_8);
  var out = "";
  for (var i = 0; i < d.length; i++) {
    out += ("0" + (d[i] & 255).toString(16)).slice(-2);
  }
  return out;
}

function findAkun_(sh, username) {
  var n = sh.getLastRow();
  if (n <= 1) return 0;
  var v = sh.getRange(2, 4, n - 1, 1).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === String(username).toLowerCase()) return i + 2;
  }
  return 0;
}

function listAkun() {
  var sh = getAkunSheet();
  var n = sh.getLastRow();
  if (n <= 1) return [];
  var v = sh.getRange(2, 1, n - 1, 8).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    out.push({ nis: String(v[i][0]), nama: String(v[i][1]), rombel: String(v[i][2]), username: String(v[i][3]), dibuat: String(v[i][6]), wajibGanti: String(v[i][7]) === "YA" });
  }
  return out;
}

function handleAuth(d) {
  var sh = getAkunSheet();
  var a = d.action;
  var user = String(d.username || "").toLowerCase();
  var row = user ? findAkun_(sh, user) : 0;
  if (a === "register") {
    var n = sh.getLastRow();
    if (n > 1) {
      var nisList = sh.getRange(2, 1, n - 1, 1).getValues();
      for (var i = 0; i < nisList.length; i++) {
        if (String(nisList[i][0]) === String(d.nis)) return jsonResponse({ ok: false, error: "nis_exists" });
      }
    }
    if (row) return jsonResponse({ ok: false, error: "username_exists" });
    var salt = Utilities.getUuid().replace(/-/g, "");
    sh.appendRow([String(d.nis), String(d.nama), String(d.rombel), user, salt, hashPw_(salt, String(d.password)), Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm:ss"), ""]);
    return jsonResponse({ ok: true });
  }
  if (!row) return jsonResponse({ ok: false, error: "invalid" });
  var r = sh.getRange(row, 1, 1, 8).getValues()[0];
  if (a === "login") {
    if (hashPw_(String(r[4]), String(d.password)) !== String(r[5])) return jsonResponse({ ok: false, error: "invalid" });
    return jsonResponse({ ok: true, akun: { nis: String(r[0]), nama: String(r[1]), rombel: String(r[2]), username: String(r[3]), mustChange: String(r[7]) === "YA" } });
  }
  if (a === "change_password") {
    if (hashPw_(String(r[4]), String(d.oldPassword)) !== String(r[5])) return jsonResponse({ ok: false, error: "invalid" });
    var s2 = Utilities.getUuid().replace(/-/g, "");
    sh.getRange(row, 5, 1, 4).setValues([[s2, hashPw_(s2, String(d.newPassword)), r[6], ""]]);
    return jsonResponse({ ok: true });
  }
  if (a === "reset_password") {
    var s3 = Utilities.getUuid().replace(/-/g, "");
    sh.getRange(row, 5, 1, 4).setValues([[s3, hashPw_(s3, String(d.newPassword)), r[6], "YA"]]);
    return jsonResponse({ ok: true });
  }
  if (a === "delete_account") {
    sh.deleteRow(row);
    return jsonResponse({ ok: true });
  }
  return jsonResponse({ ok: false, error: "unknown" });
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== Eco-Vision backend (Google Apps Script) =====
// Sheets used: "Users" and "Diary" (auto-created on first run).

function getSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  // Force text format so leading zeros (phone) and dates/times stay as strings
  sh.getRange("A:A").setNumberFormat("@"); // phone
  if (name === "Diary") {
    sh.getRange("B:B").setNumberFormat("@"); // date
    sh.getRange("E:E").setNumberFormat("@"); // time
  }
  return sh;
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Reads: GET ?action=getDiary&phone=...
function doGet(e) {
  const action = e.parameter.action;

  if (action === "getDiary") {
    const phone = normPhone(e.parameter.phone || "");
    const sh = getSheet("Diary", ["phone", "date", "ten", "level", "time", "createdAt"]);
    const rows = sh.getDataRange().getValues();
    const tz = Session.getScriptTimeZone();
    const items = [];
    for (let i = 1; i < rows.length; i++) {
      if (normPhone(rows[i][0]) === phone) {
        let dateVal = rows[i][1];
        let timeVal = rows[i][4];
        const dateStr = (dateVal instanceof Date) ? Utilities.formatDate(dateVal, tz, "yyyy-MM-dd") : String(dateVal);
        const timeStr = (timeVal instanceof Date) ? Utilities.formatDate(timeVal, tz, "HH:mm") : String(timeVal);
        items.push({ date: dateStr, ten: rows[i][2], level: rows[i][3], time: timeStr });
      }
    }
    items.reverse(); // newest first
    return json({ ok: true, items: items });
  }

  return json({ ok: false, error: "unknown action" });
}

// Write a row as plain text so leading zeros (phone) are kept
function writeRow(sh, rowIndex, values) {
  const range = sh.getRange(rowIndex, 1, 1, values.length);
  range.setNumberFormat("@");
  range.setValues([values.map(String)]);
}

function normPhone(p) {
  return String(p).replace(/[^0-9]/g, ""); // compare by digits only
}

// Writes: POST { action: "login" | "addDiary", ... }
function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const action = data.action;
  const tz = Session.getScriptTimeZone();
  const stamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm");

  if (action === "login") {
    const sh = getSheet("Users", ["phone", "name", "class", "updatedAt"]);
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (normPhone(rows[i][0]) === normPhone(data.phone)) {
        writeRow(sh, i + 1, [data.phone, data.name, data.unit, stamp]);
        return json({ ok: true, updated: true });
      }
    }
    writeRow(sh, sh.getLastRow() + 1, [data.phone, data.name, data.unit, stamp]);
    return json({ ok: true, created: true });
  }

  if (action === "addDiary") {
    const sh = getSheet("Diary", ["phone", "date", "ten", "level", "time", "createdAt"]);
    writeRow(sh, sh.getLastRow() + 1, [data.phone, data.date, data.ten, data.level, data.time, stamp]);
    return json({ ok: true });
  }

  return json({ ok: false, error: "unknown action" });
}

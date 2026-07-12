/**
 * Web app backing the "Daily Expenses <year>" sheet.
 * Columns: A=Date  B=Bank  C=Expenses  D=Item  E=Type  F=Category  G=Weekend  H=Transaction Notes
 *
 * Auth: set a script property called TOKEN (Project Settings > Script Properties)
 * and pass it as ?token=... (GET) or in the JSON body as "token" (POST).
 * Never hardcode the token in this file.
 */

const NUM_COLUMNS = 8;

function getSheet_() {
  const sheetName = "Daily Expenses " + new Date().getFullYear();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) throw new Error("Sheet not found: " + sheetName);
  return sheet;
}

function checkToken_(token) {
  const expected = PropertiesService.getScriptProperties().getProperty("TOKEN");
  if (!expected || token !== expected) {
    throw new Error("Unauthorized");
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getAllRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const data = sheet.getRange(2, 1, lastRow - 1, NUM_COLUMNS).getValues();
  return data
    .filter(row => row[0]) // skip rows with no date
    .map(row => ({
      date: row[0] instanceof Date ? row[0].toISOString() : row[0],
      bank: row[1] || "",
      expenses: row[2] !== "" ? parseFloat(row[2]) : null,
      item: row[3] || "",
      type: row[4] || "",
      category: row[5] || "",
      weekend: row[6] === true || row[6] === "TRUE",
      notes: row[7] || ""
    }));
}

function uniqueByFrequency_(sheet, colIndex) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const data = sheet.getRange(2, colIndex, lastRow - 1, 1).getValues().flat().filter(v => v);
  const freq = {};
  data.forEach(v => { freq[v] = (freq[v] || 0) + 1; });
  return Object.entries(freq)
    .sort(([, a], [, b]) => b - a)
    .map(([v]) => v);
}

function doGet(e) {
  try {
    checkToken_(e.parameter.token);
    const sheet = getSheet_();

    if (e.parameter.getTypes === "true") {
      return jsonOut_(uniqueByFrequency_(sheet, 5)); // Type column
    }
    if (e.parameter.getCategories === "true") {
      return jsonOut_(uniqueByFrequency_(sheet, 6)); // Category (Term) column
    }
    if (e.parameter.getItems === "true") {
      return jsonOut_(uniqueByFrequency_(sheet, 4)); // Item column
    }

    return jsonOut_({ status: "ok", rows: getAllRows_(sheet) });
  } catch (err) {
    return jsonOut_({ status: "error", message: err.message });
  }
}

function isWeekend_(dateValue) {
  const d = new Date(dateValue);
  const day = d.getDay(); // 0=Sun, 6=Sat
  return day === 0 || day === 6;
}

function monthKey_(dateValue) {
  const d = new Date(dateValue);
  return d.getFullYear() * 100 + d.getMonth(); // e.g. July 2026 -> 202606 (month is 0-indexed)
}

/**
 * Normalize any date-ish value (Date object, ISO string, or a stray
 * text/number that didn't parse as a real date) into a YYYY-MM-DD dedup key.
 */
function dateOnlyKey_(dateLike) {
  const d = dateLike instanceof Date ? dateLike : new Date(dateLike);
  if (isNaN(d.getTime())) {
    return String(dateLike); // fallback so dedup never throws on odd data
  }
  return d.toISOString().slice(0, 10);
}

/**
 * The sheet is kept sorted by Date (col A) and has pre-formatted blank rows
 * reserved below the last real entry. Find the row immediately after the
 * LAST row that has a date in col A, scanning the whole sheet (not just
 * getLastRow(), since stray/blank rows elsewhere shouldn't affect this).
 * That target row must itself be blank in both col A and col B, otherwise
 * something unexpected is there and we fall back to a safe append point.
 */
function findInsertionRow_(sheet) {
  const maxRow = sheet.getMaxRows();
  if (maxRow < 2) return 2;

  const colA = sheet.getRange(2, 1, maxRow - 1, 1).getValues();
  const colB = sheet.getRange(2, 2, maxRow - 1, 1).getValues();

  let lastDatedRow = 1; // header row; means "no dated rows found yet"
  for (let i = 0; i < colA.length; i++) {
    if (colA[i][0]) {
      lastDatedRow = i + 2; // convert 0-based offset back to sheet row number
    }
  }

  const targetRow = lastDatedRow + 1;
  const aVal = sheet.getRange(targetRow, 1).getValue();
  const bVal = sheet.getRange(targetRow, 2).getValue();
  if (aVal || bVal) {
    // Target wasn't actually blank (unexpected) - fall back rather than overwrite data.
    return sheet.getLastRow() + 1;
  }
  return targetRow;
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    checkToken_(body.token);

    const sheet = getSheet_();
    const incoming = Array.isArray(body.transactions) ? body.transactions : [body];

    // Build a dedup set from existing rows: Date|Bank|Expenses|Notes
    const existing = getAllRows_(sheet);
    const existingKeys = new Set(
      existing.map(r => [dateOnlyKey_(r.date), r.bank, r.expenses, r.notes].join("|"))
    );

    const rowsToAppend = [];
    let skipped = 0;

    // Sort incoming batch chronologically so it lands in the sheet in date order.
    const sortedIncoming = incoming.slice().sort(
      (a, b) => new Date(a.date) - new Date(b.date)
    );

    sortedIncoming.forEach(txn => {
      const dateKey = dateOnlyKey_(txn.date);
      const key = [dateKey, txn.bank, txn.expenses, txn.notes || ""].join("|");
      if (existingKeys.has(key)) {
        skipped++;
        return;
      }
      existingKeys.add(key); // guard against duplicates within the same batch too

      rowsToAppend.push([
        new Date(txn.date),
        txn.bank || "",
        txn.expenses,
        txn.item || "",
        txn.type || "",
        txn.category || "",
        isWeekend_(txn.date),
        txn.notes || ""
      ]);
    });

    if (rowsToAppend.length > 0) {
      // Leave two blank rows as a visual separator whenever a row's month
      // differs from the previous row's month - both against the existing
      // sheet content and across month boundaries within this same batch.
      let currentRow = findInsertionRow_(sheet);
      const lastDatedRow = currentRow - 1;
      let lastMonth = null;
      if (lastDatedRow >= 2) {
        const lastDateVal = sheet.getRange(lastDatedRow, 1).getValue();
        if (lastDateVal) lastMonth = monthKey_(lastDateVal);
      }

      rowsToAppend.forEach(rowData => {
        const txnMonth = monthKey_(rowData[0]); // rowData[0] is the Date object (col A)
        if (lastMonth !== null && txnMonth !== lastMonth) {
          currentRow += 2; // blank separator rows before the new month
        }
        sheet.getRange(currentRow, 1, 1, NUM_COLUMNS).setValues([rowData]);
        currentRow++;
        lastMonth = txnMonth;
      });
    }

    return jsonOut_({
      status: "ok",
      added: rowsToAppend.length,
      skipped: skipped
    });
  } catch (err) {
    return jsonOut_({ status: "error", message: err.message });
  }
}

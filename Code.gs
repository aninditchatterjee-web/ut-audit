// ============================================================
//  UltraTech Field Audit — Google Apps Script
//  Paste this ENTIRE file into Apps Script, then Deploy.
// ============================================================

const SHEET_MAP = {
  "kalighat": "Kalighat Depot",
  "diamond":  "Diamond Harbour Depot"
};

// Column order must match your Excel exactly (columns A–Z)
const COLUMNS = [
  "sno","taluka","date","name","owner","contact","type",
  "ut","ambuja","acc","shree","dalmia","others",
  "nlb","gsb","acp","painting","hoardstd","hoarding",
  "inshop","inshop_d","pop","pop_d","gifts","gifts_d","remarks"
];

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;

    if (action === "add") {
      return addRow(data.entry);
    } else if (action === "delete") {
      return deleteRow(data.depot, data.id);
    } else if (action === "getAll") {
      return getAllRows();
    }
    return jsonResponse({ status: "error", message: "Unknown action" });
  } catch(err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function doGet(e) {
  // Allow GET for testing / reading all data
  try {
    return getAllRows();
  } catch(err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function addRow(entry) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = SHEET_MAP[entry.depot];
  if (!sheetName) return jsonResponse({ status: "error", message: "Unknown depot: " + entry.depot });

  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return jsonResponse({ status: "error", message: "Sheet not found: " + sheetName });

  // Find first empty row after row 4 (headers in rows 1-4, data starts row 5)
  const lastRow = sheet.getLastRow();
  const newRow = Math.max(lastRow + 1, 5);

  // Build row values in column order
  const brands = entry.brands || {};
  const row = [
    "",                          // A: S.No (formula in sheet)
    entry.taluka    || "",       // B
    entry.date      || "",       // C
    entry.name      || "",       // D
    entry.owner     || "",       // E
    entry.contact   || "",       // F
    entry.type      || "",       // G
    brands.UltraTech || "",      // H
    brands.Ambuja   || "",       // I
    brands.ACC      || "",       // J
    brands.Shree    || "",       // K
    brands.Dalmia   || "",       // L
    brands.Others   || "",       // M
    entry.nlb       || 0,        // N
    entry.gsb       || 0,        // O
    entry.acp       || 0,        // P
    entry.painting  || 0,        // Q
    entry.hoardstd  || 0,        // R
    entry.hoarding  || 0,        // S
    entry.inshop    || 0,        // T
    entry.inshop_d  || "",       // U
    entry.pop       || 0,        // V
    entry.pop_d     || "",       // W
    entry.gifts     || 0,        // X
    entry.gifts_d   || "",       // Y
    entry.remarks   || ""        // Z
  ];

  sheet.getRange(newRow, 1, 1, row.length).setValues([row]);

  // Set S.No formula in col A
  sheet.getRange(newRow, 1).setFormula(`=IF(D${newRow}<>"",COUNTA($D$5:D${newRow}),"")`);

  // Store the sheet row number as the record ID in a hidden column (AA = col 27)
  sheet.getRange(newRow, 27).setValue(entry.id);

  return jsonResponse({ status: "ok", row: newRow, id: entry.id });
}

function deleteRow(depot, id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = SHEET_MAP[depot];
  if (!sheetName) return jsonResponse({ status: "error", message: "Unknown depot" });

  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return jsonResponse({ status: "error", message: "Sheet not found" });

  // Find row by ID stored in col 27
  const data = sheet.getDataRange().getValues();
  for (let i = 4; i < data.length; i++) {
    if (String(data[i][26]) === String(id)) {
      sheet.deleteRow(i + 1);
      return jsonResponse({ status: "ok", deleted: id });
    }
  }
  return jsonResponse({ status: "error", message: "Row not found for id: " + id });
}

function getAllRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const result = { status: "ok", entries: [] };

  Object.entries(SHEET_MAP).forEach(([depotKey, sheetName]) => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const data = sheet.getDataRange().getValues();
    for (let i = 4; i < data.length; i++) {
      const row = data[i];
      if (!row[3]) continue; // skip empty rows (no outlet name)

      result.entries.push({
        id:       String(row[26]) || String(Date.now() + i),
        depot:    depotKey,
        taluka:   row[1],
        date:     row[2] ? Utilities.formatDate(new Date(row[2]), "Asia/Kolkata", "yyyy-MM-dd") : "",
        name:     row[3],
        owner:    row[4],
        contact:  String(row[5]),
        type:     row[6],
        brands: {
          UltraTech: row[7], Ambuja: row[8], ACC: row[9],
          Shree: row[10], Dalmia: row[11], Others: row[12]
        },
        nlb:      row[13], gsb:     row[14], acp:      row[15],
        painting: row[16], hoardstd:row[17], hoarding: row[18],
        inshop:   row[19], inshop_d:row[20],
        pop:      row[21], pop_d:   row[22],
        gifts:    row[23], gifts_d: row[24],
        remarks:  row[25]
      });
    }
  });

  return jsonResponse(result);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

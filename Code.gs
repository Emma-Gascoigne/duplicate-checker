/***************************************
 * RACK TOOLS: SKU DUPLICATE DETECTOR  *
 * Container-bound (menu button)       *
 ***************************************/

const CONFIG = {
  MENU_NAME: "Rack Tools",
  HEADER_SCAN_ROWS: 25,
  DUP_CHECK_HEADER: "Duplicate Check",
  HIGHLIGHT_COLOR: "#da8a8a",
  NOTE_PREFIX: "Duplicate SKU detected.",
  LOG_SHEET_NAME: "Audit Log",
  MAX_ROWS_IN_NOTE: 25
};

/**
 * Adds the menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(CONFIG.MENU_NAME)
    .addItem("Enable Live Duplicate Detection", "enableLiveDuplicateDetection")
    .addItem("Audit Now (Scan All SKU Columns)", "auditAllSkus")
    .addSeparator()
    .addItem("Disable Live Duplicate Detection", "disableLiveDuplicateDetection")
    .addToUi();
}

/**
 * One-time setup: creates an installable onEdit trigger bound to THIS spreadsheet.
 * This is what makes it auto-run on edits.
 */
function enableLiveDuplicateDetection() {
  const ss = SpreadsheetApp.getActive();

  // Remove existing triggers for our handler (avoid duplicates)
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "handleEdit") ScriptApp.deleteTrigger(t);
  });

  // Create installable onEdit trigger for this spreadsheet
  ScriptApp.newTrigger("handleEdit")
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ss.toast("Live duplicate detection ENABLED for this spreadsheet.");
}

/**
 * Removes the installable onEdit trigger.
 */
function disableLiveDuplicateDetection() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "handleEdit") ScriptApp.deleteTrigger(t);
  });

  SpreadsheetApp.getActive().toast("Live duplicate detection DISABLED for this spreadsheet.");
}

/**
 * Installable trigger handler: runs on every edit.
 * Only re-checks the SKU column that was edited (fast).
 */
function handleEdit(e) {
  try {
    if (!e || !e.range) return;

    const range = e.range;
    const sheet = range.getSheet();
    const row = range.getRow();
    const col = range.getColumn();

    const headerRow = findSkuHeaderRowInColumn_(sheet, col);
    if (!headerRow) return;       // not an SKU column
    if (row <= headerRow) return; // ignore header edits

    flagDuplicatesInSkuColumn_(sheet, headerRow, col);
  } catch (err) {
    console.error(err);
  }
}

/**
 * Manual audit: scans ALL SKU columns in the active sheet.
 */
function auditAllSkus() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) {
    ss.toast("Nothing to scan yet.");
    return;
  }

  const scanRows = Math.min(CONFIG.HEADER_SCAN_ROWS, lastRow);
  const headerGrid = sheet.getRange(1, 1, scanRows, lastCol).getDisplayValues();

  const matches = [];
  for (let r = 0; r < headerGrid.length; r++) {
    for (let c = 0; c < headerGrid[0].length; c++) {
      if (isSkuHeader_(headerGrid[r][c])) matches.push({ headerRow: r + 1, col: c + 1 });
    }
  }

  if (matches.length === 0) {
    ss.toast(`No SKU headers found in first ${scanRows} rows.`);
    return;
  }

  matches.forEach(m => flagDuplicatesInSkuColumn_(sheet, m.headerRow, m.col));
  ss.toast(`Audit complete. SKU columns scanned: ${matches.length}`);
}

/* -------------------------
 * Core duplicate logic
 * ------------------------- */

function flagDuplicatesInSkuColumn_(sheet, headerRow, skuCol) {
  const lastRow = sheet.getLastRow();
  if (headerRow + 1 > lastRow) return;

  const dataStartRow = headerRow + 1;
  const numRows = lastRow - headerRow;

  // Use display values so script matches what user sees
  const skuDisplay = sheet.getRange(dataStartRow, skuCol, numRows, 1).getDisplayValues();
  const skuVals = skuDisplay.map(r => normalizeSku_(r[0]));

  // sku -> [rowNumbers]
  const rowsBySku = new Map();
  for (let i = 0; i < skuVals.length; i++) {
    const sku = skuVals[i];
    if (!sku) continue;
    const absRow = dataStartRow + i;
    if (!rowsBySku.has(sku)) rowsBySku.set(sku, []);
    rowsBySku.get(sku).push(absRow);
  }

  const isDupByRowIndex = new Array(numRows).fill(false);
  const noteByRowIndex = new Array(numRows).fill("");
  const dupSkus = []; // for log

  for (const [sku, rows] of rowsBySku.entries()) {
    if (rows.length > 1) {
      dupSkus.push({ sku, count: rows.length, rows });

      const rowList = rows.slice(0, CONFIG.MAX_ROWS_IN_NOTE).join(", ");
      const more = rows.length > CONFIG.MAX_ROWS_IN_NOTE ? ` (+${rows.length - CONFIG.MAX_ROWS_IN_NOTE} more)` : "";
      const noteText =
        `${CONFIG.NOTE_PREFIX}\n` +
        `SKU: ${sku}\n` +
        `Count: ${rows.length}\n` +
        `Rows: ${rowList}${more}`;

      rows.forEach(absRow => {
        const idx = absRow - dataStartRow;
        isDupByRowIndex[idx] = true;
        noteByRowIndex[idx] = noteText;
      });
    }
  }

  // Ensure duplicate check column exists immediately to the right of this SKU column
  const dupCol = ensureDuplicateCheckColumn_(sheet, headerRow, skuCol);

  // Prepare writes
  const checkValues = [];
  const skuBgs = [];
  const checkBgs = [];
  const skuNotes = [];
  const checkNotes = [];

  for (let i = 0; i < numRows; i++) {
    const isDup = isDupByRowIndex[i];
    checkValues.push([isDup ? "duplicate" : ""]);
    skuBgs.push([isDup ? CONFIG.HIGHLIGHT_COLOR : null]);
    checkBgs.push([isDup ? CONFIG.HIGHLIGHT_COLOR : null]);
    skuNotes.push([isDup ? noteByRowIndex[i] : ""]);
    checkNotes.push([isDup ? noteByRowIndex[i] : ""]);
  }

  // Apply
  sheet.getRange(dataStartRow, dupCol, numRows, 1).setValues(checkValues);
  sheet.getRange(dataStartRow, skuCol, numRows, 1).setBackgrounds(skuBgs);
  sheet.getRange(dataStartRow, dupCol, numRows, 1).setBackgrounds(checkBgs);

  sheet.getRange(dataStartRow, skuCol, numRows, 1).setNotes(skuNotes);
  sheet.getRange(dataStartRow, dupCol, numRows, 1).setNotes(checkNotes);

  // Log (de-duped)
  logDuplicates_(sheet, headerRow, skuCol, dupSkus);
}

/* -------------------------
 * Header detection
 * ------------------------- */

function findSkuHeaderRowInColumn_(sheet, col) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return null;

  const scanRows = Math.min(CONFIG.HEADER_SCAN_ROWS, lastRow);
  const colVals = sheet.getRange(1, col, scanRows, 1).getDisplayValues();

  for (let i = 0; i < colVals.length; i++) {
    if (isSkuHeader_(colVals[i][0])) return i + 1;
  }
  return null;
}

function isSkuHeader_(headerText) {
  const n = String(headerText || "")
    .trim()
    .toLowerCase()
    .replace(/['’]/g, "")  // SKU's -> skus
    .replace(/\s+/g, "");  // remove spaces
  return n === "sku" || n === "skus";
}

/* -------------------------
 * SKU normalization
 * ------------------------- */

function normalizeSku_(v) {
  return String(v || "")
    .replace(/\u00A0/g, " ")
    .replace(/[\u200B-\u200D\uFEFF]/g, "")
    .trim();
}

/* -------------------------
 * Duplicate Check column
 * ------------------------- */

function ensureDuplicateCheckColumn_(sheet, headerRow, skuCol) {
  const targetCol = skuCol + 1;
  const headerCell = sheet.getRange(headerRow, targetCol);
  const headerVal = String(headerCell.getDisplayValue() || "").trim();

  if (headerVal.toLowerCase() === CONFIG.DUP_CHECK_HEADER.toLowerCase()) {
    return targetCol;
  }

  sheet.insertColumnAfter(skuCol);
  sheet.getRange(headerRow, skuCol + 1).setValue(CONFIG.DUP_CHECK_HEADER);
  return skuCol + 1;
}

/* -------------------------
 * Audit Log (hidden sheet)
 * ------------------------- */

function logDuplicates_(sheet, headerRow, skuCol, dupSkus) {
  if (!dupSkus || dupSkus.length === 0) return;

  const ss = sheet.getParent();
  const logSheet = getOrCreateLogSheet_(ss);

  const spreadsheetId = ss.getId();
  const tabId = sheet.getSheetId();
  const headerA1 = sheet.getRange(headerRow, skuCol).getA1Notation();
  const sheetName = sheet.getName();

  const props = PropertiesService.getDocumentProperties();
  const rowsToAppend = [];
  const now = new Date();

  for (const d of dupSkus) {
    const rowsHash = d.rows.join(",");
    const key = `duplog|${spreadsheetId}|${tabId}|${headerRow}|${skuCol}|${d.sku}`;
    const signature = `${d.count}|${rowsHash}`;

    const lastSig = props.getProperty(key);
    if (lastSig === signature) continue;

    props.setProperty(key, signature);

    rowsToAppend.push([
      now,
      ss.getName(),
      sheetName,
      headerA1,
      skuCol,
      d.sku,
      d.count,
      rowsHash
    ]);
  }

  if (rowsToAppend.length > 0) {
    logSheet.getRange(logSheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length)
      .setValues(rowsToAppend);
  }
}

function getOrCreateLogSheet_(ss) {
  let sh = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (sh) return sh;

  sh = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
  sh.hideSheet();

  sh.getRange(1, 1, 1, 8).setValues([[
    "Timestamp",
    "Spreadsheet",
    "Sheet",
    "SKU Header Cell",
    "SKU Column #",
    "SKU",
    "Count",
    "Rows"
  ]]);

  return sh;
}
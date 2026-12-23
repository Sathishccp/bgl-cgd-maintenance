const SHEET_NAME = "Sheet1";
const HISTORY_SHEET_NAME = "Verification_History";
const MAINT_SHEET_NAME = "Maintenance_Reports";
const F22_TEMPLATE_NAME = "F-22_Template";
const F30_TEMPLATE_NAME = "F-30_Template";
const PHOTO_FOLDER_NAME = "IPNG_CPNG_Verification_Photos";
const PDF_FOLDER_NAME = "BGL_Maintenance_PDFs";
const HEADER_ROW = 2;

const MAINT_HEADERS = [
  "Sl. No.",
  "Saved / Updated Date",
  "Format Type",
  "Customer / Site Name",
  "Customer ID",
  "Technician / Engg",
  "Site In-Charge / O&M Exec",
  "PDF Link",
  "Report JSON Data"
];

function doGet(e) {
  if (e && e.parameter && e.parameter.bridge === "1") {
    return HtmlService.createHtmlOutputFromFile("Bridge")
      .setTitle("BGL Maintenance Data Bridge")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("BGL O&M Verification & Maintenance")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function handleMaintenanceBridgeRequest(action, payload) {
  const safePayload = payload && typeof payload === "object" ? payload : {};
  switch (String(action || "")) {
    case "searchCustomers": return searchCustomers(safePayload.query || "");
    case "updateMaintenanceCustomerDetails": return updateMaintenanceCustomerDetails(safePayload);
    case "getNextSlNo": return getNextSlNo();
    case "listSavedMaintenanceReports": return listSavedMaintenanceReports(safePayload.query || "");
    case "saveOrUpdateMaintenanceReport": return saveOrUpdateMaintenanceReport(safePayload);
    default: throw new Error("Unsupported maintenance bridge action.");
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("Sheet '" + SHEET_NAME + "' kanipinchaledu!");
  return sheet;
}

function getSheetByNameFlexible_(ss, targetName) {
  let sh = ss.getSheetByName(targetName);
  if (sh) return sh;
  const norm = String(targetName || "").replace(/[-_\s]/g, "").toLowerCase();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const sn = sheets[i].getName().replace(/[-_\s]/g, "").toLowerCase();
    if (sn === norm) return sheets[i];
  }
  return null;
}

function getOrCreateFolder_(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  const folder = DriveApp.createFolder(folderName);
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return folder;
}

function formatSlNo_(num) {
  const n = Number(num);
  if (isNaN(n) || n < 1) return "E03";
  return "E" + (n < 10 ? "0" + n : String(n));
}

function getOrCreateMaintSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(MAINT_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(MAINT_SHEET_NAME);
    sh.getRange(1, 1, 1, MAINT_HEADERS.length).setValues([MAINT_HEADERS]).setFontWeight("bold");
    sh.setFrozenRows(1);
    return sh;
  }

  const firstHeader = String(sh.getRange(1, 1).getDisplayValue() || "").trim();
  if (firstHeader !== "Sl. No.") {
    const lastRow = sh.getLastRow();
    if (lastRow > 1) {
      const oldVals = sh.getRange(2, 1, lastRow - 1, Math.max(sh.getLastColumn(), 8)).getDisplayValues();
      const repaired = oldVals.map((r, idx) => {
        const colA = String(r[0] || "").trim();
        const isOldDateFormat = /^\d{2}-\d{2}-\d{4}/.test(colA);
        if (isOldDateFormat) {
          const savedAt = r[0] || "";
          const fmt = r[1] || "";
          const custName = r[2] || "";
          const custId = r[3] || "";
          const tech = r[4] || "";
          const charge = r[5] || "";
          const colG = String(r[6] || "").trim();
          const colH = String(r[7] || "").trim();
          const pdfUrl = colG.startsWith("http") ? colG : (colH.startsWith("http") ? colH : "");
          const jsonStr = colG.startsWith("{") ? colG : (colH.startsWith("{") ? colH : "{}");
          return [formatSlNo_(3 + idx), savedAt, fmt, custName, custId, tech, charge, pdfUrl, jsonStr];
        }
        const pdfUrl = String(r[7] || "").trim();
        const jsonStr = String(r[8] || r[6] || "{}").trim();
        return [
          r[0] || "", r[1] || "", r[2] || "", r[3] || "",
          r[4] || "", r[5] || "", r[6] || "", pdfUrl, jsonStr
        ];
      });
      sh.clear();
      sh.getRange(1, 1, 1, MAINT_HEADERS.length).setValues([MAINT_HEADERS]).setFontWeight("bold");
      sh.getRange(2, 1, repaired.length, MAINT_HEADERS.length).setValues(repaired);
    } else {
      sh.getRange(1, 1, 1, MAINT_HEADERS.length).setValues([MAINT_HEADERS]).setFontWeight("bold");
    }
    sh.setFrozenRows(1);
  }
  return sh;
}

function getNextMaintSlNo_() {
  const sh = getOrCreateMaintSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return "E03";

  const vals = sh.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  let maxNum = 2;

  for (let i = 0; i < vals.length; i++) {
    const raw = String(vals[i][0] || "")
      .replace(/[\u00A0\s]/g, "")
      .toUpperCase();
    const m = raw.match(/^E[-_]?(\d+)$/);
    if (m) {
      const n = parseInt(m[1], 10);
      if (!isNaN(n) && n > maxNum) maxNum = n;
    }
  }

  return formatSlNo_(maxNum + 1);
}

function getNextSlNo() {
  return getNextMaintSlNo_();
}

function ensureAuditColumns_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0].map(h => h.trim());
  const extraCols = [
    "Fire Extinguisher",
    "Fencing",
    "Warning Board",
    "Do's & Don'ts Board",
    "Site Photo Links",
    "Verification Status",
    "Verified By",
    "Verified Date",
    "Site Remarks"
  ];
  let colIdx = lastCol;

  extraCols.forEach(colName => {
    if (!headers.includes(colName)) {
      colIdx++;
      sheet.getRange(HEADER_ROW, colIdx).setValue(colName).setFontWeight("bold");
    }
  });
}

function getOrCreateHistorySheet_(mainSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hist = ss.getSheetByName(HISTORY_SHEET_NAME);

  const lastCol = mainSheet.getLastColumn();
  const mainHeaders = mainSheet.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0].map(h => h.trim());
  const histHeaders = mainHeaders.concat(["Record Type", "Changed Fields"]);

  if (!hist) {
    hist = ss.insertSheet(HISTORY_SHEET_NAME);
    hist.getRange(1, 1, 1, histHeaders.length).setValues([histHeaders]).setFontWeight("bold");
    hist.setFrozenRows(1);
    return hist;
  }

  const curFirst = String(hist.getRange(1, 1).getDisplayValue() || "").trim();
  if (curFirst === "Verified Date") {
    hist.clear();
    hist.getRange(1, 1, 1, histHeaders.length).setValues([histHeaders]).setFontWeight("bold");
    hist.setFrozenRows(1);
    return hist;
  }

  const curLastCol = Math.max(hist.getLastColumn(), 1);
  const curHeaders = hist.getRange(1, 1, 1, curLastCol).getDisplayValues()[0].map(h => h.trim());
  let appendCol = curLastCol;
  histHeaders.forEach(h => {
    if (!curHeaders.includes(h)) {
      appendCol++;
      hist.getRange(1, appendCol).setValue(h).setFontWeight("bold");
    }
  });
  hist.setFrozenRows(1);
  return hist;
}

function uploadSingleSitePhoto_(photoObj, custId, custName, indexNum) {
  if (!photoObj || !photoObj.base64) return "";
  const folder = getOrCreateFolder_(PHOTO_FOLDER_NAME);
  const bytes = Utilities.base64Decode(photoObj.base64);

  const safeCust = (custId || "Cust") + "_" + (custName || "Site").replace(/[^a-zA-Z0-9_-]/g, "_").slice(0, 20);
  const safeTag = (photoObj.tag || "Photo").replace(/[^a-zA-Z0-9_-]/g, "_");
  const timeStamp = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyyMMdd_HHmmss");
  const ext = (photoObj.name && photoObj.name.includes("."))
    ? photoObj.name.split(".").pop().toLowerCase()
    : "jpg";

  const fileName = safeCust + "_" + safeTag + "_" + (indexNum + 1) + "_" + timeStamp + "." + ext;
  const blob = Utilities.newBlob(bytes, photoObj.mimeType || "image/jpeg", fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function searchCustomers(query) {
  const sheet = getSheet_();
  ensureAuditColumns_(sheet);

  const rangeValues = sheet.getDataRange().getDisplayValues();
  if (rangeValues.length <= HEADER_ROW) return [];
  const formulas = sheet.getDataRange().getFormulas();
  const lockedHeaders = new Set([
    "Fire Extinguisher", "Fencing", "Warning Board", "Do's & Don'ts Board",
    "Site Photo Links", "Verification Status", "Verified By", "Verified Date", "Site Remarks"
  ]);

  const headers = rangeValues[HEADER_ROW - 1].map((h, idx) => ({
    name: h.trim() || ("Column " + (idx + 1)),
    colIndex: idx + 1
  }));

  const q = (query || "").toString().trim().toLowerCase();
  const matches = [];

  for (let r = HEADER_ROW; r < rangeValues.length; r++) {
    const rowVals = rangeValues[r];
    const custName = (rowVals[1] || "").toString().trim();
    const custId = (rowVals[2] || "").toString().trim();
    const contact = (rowVals[7] || "").toString().trim();

    if (!custName && !custId) continue;

    const hay = (custName + " " + custId + " " + contact).toLowerCase();
    if (!q || hay.includes(q)) {
      const fields = headers.map(h => ({
        label: h.name,
        colIndex: h.colIndex,
        value: rowVals[h.colIndex - 1] || "",
        editable: !lockedHeaders.has(h.name) && !String((formulas[r] || [])[h.colIndex - 1] || "").trim()
      }));

      const verIdx = headers.findIndex(x => x.name === "Verification Status");

      matches.push({
        rowNum: r + 1,
        name: custName || "Unnamed Customer",
        customerId: custId,
        contact: contact,
        status: rowVals[10] || "",
        verStatus: verIdx !== -1 ? (rowVals[verIdx] || "") : "",
        fields: fields
      });
    }

    if (matches.length >= 25) break;
  }

  return matches;
}

function updateCustomerRecord(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_();
    ensureAuditColumns_(sheet);
    const histSheet = getOrCreateHistorySheet_(sheet);

    const rowNum = Number(payload.rowNum);
    if (!rowNum || rowNum <= HEADER_ROW) throw new Error("Invalid row number.");

    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0].map(h => h.trim());
    const oldRow = sheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];
    const newRow = oldRow.slice();

    const custName = (oldRow[1] || payload.customerName || "").toString().trim();
    const custId = (oldRow[2] || payload.customerId || "").toString().trim();

    const existingPhotos = (payload.existingPhotoLinks || "").toString().trim();
    const newPhotosList = Array.isArray(payload.photos) ? payload.photos : [];
    const uploadedTaggedUrls = [];

    newPhotosList.forEach((pObj, i) => {
      if (pObj && pObj.base64) {
        const url = uploadSingleSitePhoto_(pObj, custId, custName, i);
        if (url) uploadedTaggedUrls.push((pObj.tag || "Photo") + ": " + url);
      }
    });

    let finalPhotoLinks = existingPhotos;
    if (uploadedTaggedUrls.length > 0) {
      finalPhotoLinks = existingPhotos
        ? (existingPhotos + " | " + uploadedTaggedUrls.join(" | "))
        : uploadedTaggedUrls.join(" | ");
    }

    const updates = payload.updates || [];
    const changedList = [];

    updates.forEach(item => {
      const col = Number(item.colIndex);
      if (col >= 1 && col <= lastCol) {
        const oldVal = (oldRow[col - 1] || "").toString().trim();
        const newVal = (item.value !== undefined && item.value !== null ? String(item.value) : "").trim();
        const label = headers[col - 1] || ("Col " + col);

        sheet.getRange(rowNum, col).setValue(item.value);
        newRow[col - 1] = item.value;
        if (oldVal !== newVal) changedList.push(label);
      }
    });

    const nowStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MM-yyyy HH:mm");

    const setFieldByName = (colName, val) => {
      const idx = headers.indexOf(colName);
      if (idx !== -1) {
        const oldVal = (oldRow[idx] || "").toString().trim();
        const newVal = (val !== undefined && val !== null ? String(val) : "").trim();
        sheet.getRange(rowNum, idx + 1).setValue(val);
        newRow[idx] = val;
        if (oldVal !== newVal) changedList.push(colName);
      }
    };

    const checks = payload.checks || {};
    setFieldByName("Fire Extinguisher", checks.fireExtinguisher ? "Yes" : "No");
    setFieldByName("Fencing", checks.fencing ? "Yes" : "No");
    setFieldByName("Warning Board", checks.warningBoard ? "Yes" : "No");
    setFieldByName("Do's & Don'ts Board", checks.dosDontsBoard ? "Yes" : "No");
    setFieldByName("Site Photo Links", finalPhotoLinks);

    setFieldByName("Verification Status", payload.verificationStatus || "Verified");
    setFieldByName("Verified By", payload.verifiedBy || "");
    setFieldByName("Verified Date", nowStr);
    setFieldByName("Site Remarks", payload.siteRemarks || "");

    const changedSummary = changedList.length > 0 ? changedList.join(", ") : "No changes";
    histSheet.appendRow(oldRow.concat(["OLD", changedSummary]));
    histSheet.appendRow(newRow.concat(["NEW", changedSummary]));

    return {
      success: true,
      message: "Saved! OLD & NEW rows updated.",
      time: nowStr,
      photoLinks: finalPhotoLinks,
      uploadedCount: uploadedTaggedUrls.length,
      changesCount: changedList.length
    };
  } finally {
    lock.releaseLock();
  }
}

function updateMaintenanceCustomerDetails(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_();
    ensureAuditColumns_(sheet);
    const history = getOrCreateHistorySheet_(sheet);
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0].map(h => String(h || "").trim());
    let rowNum = Number(payload.rowNum || 0);
    const expectedId = String(payload.customerId || "").trim();
    const expectedName = String(payload.customerName || "").trim();
    if (!expectedId && !expectedName) throw new Error("A customer ID or name is required to identify the customer row.");
    const rowMatches = candidate => {
      if (candidate <= HEADER_ROW || candidate > sheet.getLastRow()) return false;
      const current = sheet.getRange(candidate, 2, 1, 2).getDisplayValues()[0];
      const idMatches = !expectedId || String(current[1] || "").trim() === expectedId;
      const nameMatches = !expectedName || String(current[0] || "").trim() === expectedName;
      return idMatches && nameMatches;
    };
    if (!rowMatches(rowNum)) {
      const dataRows = sheet.getLastRow() - HEADER_ROW;
      if (dataRows < 1) throw new Error("The customer list is empty. Search for the customer again.");
      const all = sheet.getRange(HEADER_ROW + 1, 2, dataRows, 2).getDisplayValues();
      const matches = [];
      all.forEach((row, i) => {
        const idMatches = !expectedId || String(row[1] || "").trim() === expectedId;
        const nameMatches = !expectedName || String(row[0] || "").trim() === expectedName;
        if (idMatches && nameMatches) matches.push(HEADER_ROW + 1 + i);
      });
      if (matches.length !== 1) throw new Error("Customer row changed or is ambiguous. Search for the customer again before editing.");
      rowNum = matches[0];
    }

    const oldRow = sheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];
    const newRow = oldRow.slice();
    const formulas = sheet.getRange(rowNum, 1, 1, lastCol).getFormulas()[0];
    const lockedHeaders = new Set([
      "Fire Extinguisher", "Fencing", "Warning Board", "Do's & Don'ts Board",
      "Site Photo Links", "Verification Status", "Verified By", "Verified Date", "Site Remarks"
    ]);
    const updates = Array.isArray(payload.updates) ? payload.updates : [];
    const changed = [];
    updates.forEach(item => {
      const col = Number(item && item.colIndex);
      if (!Number.isInteger(col) || col < 1 || col > lastCol) return;
      if (lockedHeaders.has(headers[col - 1]) || String(formulas[col - 1] || "").trim()) return;
      const next = item.value == null ? "" : String(item.value);
      const previous = String(oldRow[col - 1] == null ? "" : oldRow[col - 1]);
      if (previous === next) return;
      sheet.getRange(rowNum, col).setValue(next);
      newRow[col - 1] = next;
      changed.push(headers[col - 1] || ("Column " + col));
    });
    if (!changed.length) return { success: true, rowNum: rowNum, changesCount: 0, message: "No customer fields changed." };

    const changedSummary = changed.join(", ");
    history.appendRow(oldRow.concat(["OLD", changedSummary]));
    history.appendRow(newRow.concat(["NEW", changedSummary]));
    return {
      success: true,
      rowNum: rowNum,
      customerName: String(newRow[1] || ""),
      customerId: String(newRow[2] || ""),
      changesCount: changed.length,
      message: "Customer details updated and logged to Verification_History."
    };
  } finally {
    lock.releaseLock();
  }
}

function safeClearRange_(sheet, startRow, endRow, startCol, endCol) {
  const maxR = sheet.getMaxRows();
  const maxC = sheet.getMaxColumns();
  const sR = Math.max(1, Math.min(startRow, maxR));
  const eR = Math.max(sR, Math.min(endRow, maxR));
  const sC = Math.max(1, Math.min(startCol, maxC));
  const eC = Math.max(sC, Math.min(endCol, maxC));
  sheet.getRange(sR, sC, eR - sR + 1, eC - sC + 1).clearContent();
}

function safeSetCell_(sheet, row, col, val) {
  if (row >= 1 && row <= sheet.getMaxRows() && col >= 1 && col <= sheet.getMaxColumns()) {
    sheet.getRange(row, col).setValue(val);
  }
}

function setMergedSafe_(sheet, row, col, val) {
  if (row < 1 || row > sheet.getMaxRows() || col < 1 || col > sheet.getMaxColumns()) return;
  const rng = sheet.getRange(row, col);
  const merged = rng.getMergedRanges();
  if (merged && merged.length > 0) {
    merged[0].getCell(1, 1).setValue(val);
  } else {
    rng.setValue(val);
  }
}

function updateSlNoInTemplate_(sheet, slNo) {
  const slText = "SL. NO.: " + slNo;
  const maxR = Math.min(sheet.getMaxRows(), 5);
  const maxC = Math.min(sheet.getMaxColumns(), 6);
  let updated = false;

  for (let r = 1; r <= maxR; r++) {
    for (let c = 1; c <= maxC; c++) {
      const cell = sheet.getRange(r, c);
      const raw = String(cell.getDisplayValue() || "").trim();
      const up = raw.toUpperCase();
      if (up.includes("SL. NO") || up.includes("SL NO") || /^E[-_ ]?\d+$/.test(up)) {
        setMergedSafe_(sheet, r, c, slText);
        updated = true;
      }
    }
  }
  if (!updated) {
    setMergedSafe_(sheet, 2, 4, slText);
  }
}

function findHeaderRow_(sheet, searchFrom, searchTo, needle) {
  const maxR = sheet.getMaxRows();
  const sR = Math.max(1, searchFrom);
  const eR = Math.min(searchTo, maxR);
  const n = String(needle || "").toLowerCase();
  for (let r = sR; r <= eR; r++) {
    const rowVals = sheet.getRange(r, 1, 1, Math.min(sheet.getMaxColumns(), 6)).getDisplayValues()[0];
    const joined = rowVals.join(" ").toLowerCase();
    if (joined.includes(n)) return r;
  }
  return -1;
}

function isHeaderRow_(sheet, row) {
  const vals = sheet.getRange(row, 1, 1, 4).getDisplayValues()[0].map(v => String(v || "").trim().toLowerCase());
  const c1 = vals[0];
  const c2 = vals[1];
  const c3 = vals[2];
  const c4 = vals[3];

  if (/^\d+$/.test(c1)) return false;

  return (
    c2 === "assets/equipment's" ||
    c2 === "check point" ||
    c3 === "observations" ||
    c3 === "condition" ||
    c4 === "action taken (if required)" ||
    c4 === "remark"
  );
}

function ensureSectionHeaders_(sheet, headerRow, col3Text, col4Text) {
  if (headerRow < 1 || headerRow > sheet.getMaxRows()) return;
  const c3 = sheet.getRange(headerRow, 3);
  const c4 = sheet.getRange(headerRow, 4);
  if (!String(c3.getDisplayValue() || "").trim()) c3.setValue(col3Text);
  if (!String(c4.getDisplayValue() || "").trim()) c4.setValue(col4Text);
}

function fillSectionBySerial_(sheet, startRow, endRow, rowsData) {
  if (!Array.isArray(rowsData) || rowsData.length === 0) return;
  const maxR = Math.min(endRow, sheet.getMaxRows());
  let idx = 0;

  for (let r = startRow; r <= maxR && idx < rowsData.length; r++) {
    if (isHeaderRow_(sheet, r)) continue;
    const aVal = String(sheet.getRange(r, 1).getDisplayValue() || "").trim();
    const bVal = String(sheet.getRange(r, 2).getDisplayValue() || "").trim();
    if (!aVal && !bVal) continue;

    const item = rowsData[idx] || {};
    safeSetCell_(sheet, r, 3, item.obs || "");
    safeSetCell_(sheet, r, 4, item.act || "");
    idx++;
  }
}

function firstDefinedValue_(obj, keys) {
  if (!obj) return "";
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    if (obj[key] !== undefined && obj[key] !== null) return obj[key];
  }
  return "";
}

function f30SerialNumber_(value) {
  const match = String(value === undefined || value === null ? "" : value)
    .trim()
    .match(/^(?:SN\s*)?0*(\d{1,2})\s*\.?$/i);
  if (!match) return 0;
  const n = Number(match[1]);
  return n >= 1 && n <= 26 ? n : 0;
}

function fillF30Checks_(sheet, checkpointRows, checksData) {
  const list = Array.isArray(checksData) ? checksData : [];
  const bySerial = {};
  list.forEach((item, index) => {
    const explicit = f30SerialNumber_(firstDefinedValue_(item, ["sn", "serial", "serialNo", "serialNumber", "number"]));
    bySerial[explicit || (index + 1)] = item || {};
  });

  // Validate and stage the submitted payload before touching the template cells.
  // This prevents a bad payload from clearing C:D and leaving the template blank.
  const expectedByRow = {};
  checkpointRows.forEach(rowInfo => {
    const item = bySerial[rowInfo.serial] || {};
    let condVal = firstDefinedValue_(item, ["cond", "condition", "obs", "observation", "Condition"]);
    let remVal = firstDefinedValue_(item, ["rem", "remark", "remarks", "act", "action", "Remark"]);
    if (Array.isArray(item)) {
      condVal = item[0] === undefined || item[0] === null ? "" : item[0];
      remVal = item[1] === undefined || item[1] === null ? "" : item[1];
    }
    const checkpointLabel = String(sheet.getRange(rowInfo.row, 2).getDisplayValue() || "").trim();
    const condText = String(condVal === undefined || condVal === null ? "" : condVal).trim();
    const remText = String(remVal === undefined || remVal === null ? "" : remVal).trim();
    if (/^SN\s*\d{1,2}\s*\.?$/i.test(condText) ||
        (checkpointLabel && remText.toLowerCase().indexOf(checkpointLabel.toLowerCase()) === 0)) {
      throw new Error("F-30 form data for checkpoint SN " + rowInfo.serial + " still contains template labels. Check the Index.html condition/remark payload mapping.");
    }
    expectedByRow[rowInfo.row] = { cond: condVal, rem: remVal, serial: rowInfo.serial };
  });

  // Clear only columns C:D on the 26 rows whose column A is checkpoint SN 1-26.
  checkpointRows.forEach(rowInfo => {
    sheet.getRange(rowInfo.row, 3, 1, 2).clearContent();
  });

  checkpointRows.forEach(rowInfo => {
    const expected = expectedByRow[rowInfo.row] || { cond: "", rem: "" };
    const condVal = expected.cond;
    const remVal = expected.rem;
    safeSetCell_(sheet, rowInfo.row, 3, condVal);
    safeSetCell_(sheet, rowInfo.row, 4, remVal);
  });

  SpreadsheetApp.flush();
  const failedSerials = [];
  checkpointRows.forEach(rowInfo => {
    const expected = expectedByRow[rowInfo.row] || { cond: "", rem: "" };
    const actualCond = String(sheet.getRange(rowInfo.row, 3).getDisplayValue() || "").trim();
    const actualRem = String(sheet.getRange(rowInfo.row, 4).getDisplayValue() || "").trim();
    const expectedCond = String(expected.cond === undefined || expected.cond === null ? "" : expected.cond).trim();
    const expectedRem = String(expected.rem === undefined || expected.rem === null ? "" : expected.rem).trim();
    if (actualCond !== expectedCond || actualRem !== expectedRem) failedSerials.push(rowInfo.serial);
  });
  if (failedSerials.length) {
    throw new Error("F-30 checkpoint cells did not retain the submitted values for SN " + failedSerials.join(", ") + ". The PDF was not exported.");
  }
}

function f30DateTimeText_(data) {
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || "Asia/Kolkata";
  let raw = firstDefinedValue_(data, ["dt", "dateTime", "datetime", "reportDateTime", "date"]);
  const timePart = String(firstDefinedValue_(data, ["time", "reportTime"]) || "").trim();
  const now = new Date();

  if (raw instanceof Date && !isNaN(raw.getTime())) {
    return Utilities.formatDate(raw, tz, "dd-MM-yyyy HH:mm");
  }

  let value = String(raw === undefined || raw === null ? "" : raw).trim();
  if (!value || /^today$/i.test(value)) {
    return Utilities.formatDate(now, tz, "dd-MM-yyyy HH:mm");
  }

  // HTML date and datetime-local inputs arrive as ISO-like local strings.
  let match = value.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/);
  if (match) {
    const dateText = match[1] + "-" + match[2] + "-" + match[3];
    const hhmm = match[4] && match[5] ? match[4] + ":" + match[5] : timePart;
    const fullText = hhmm ? dateText + " " + hhmm : dateText + " " + Utilities.formatDate(now, tz, "HH:mm");
    try {
      const parsed = Utilities.parseDate(fullText, tz, "yyyy-MM-dd HH:mm");
      return Utilities.formatDate(parsed, tz, "dd-MM-yyyy HH:mm");
    } catch (e) {
      return value;
    }
  }

  const patterns = ["dd-MM-yyyy HH:mm", "dd/MM/yyyy HH:mm", "yyyy/MM/dd HH:mm", "dd-MM-yyyy", "dd/MM/yyyy"];
  for (let i = 0; i < patterns.length; i++) {
    try {
      const parsed = Utilities.parseDate(value, tz, patterns[i]);
      if (patterns[i].indexOf("HH:mm") === -1) {
        const hhmm = timePart || Utilities.formatDate(now, tz, "HH:mm");
        const dateOnly = Utilities.formatDate(parsed, tz, "yyyy-MM-dd");
        const withTime = Utilities.parseDate(dateOnly + " " + hhmm, tz, "yyyy-MM-dd HH:mm");
        return Utilities.formatDate(withTime, tz, "dd-MM-yyyy HH:mm");
      }
      return Utilities.formatDate(parsed, tz, "dd-MM-yyyy HH:mm");
    } catch (e) {
      // Try the next supported input format.
    }
  }
  const parsedFallback = new Date(value);
  if (!isNaN(parsedFallback.getTime())) return Utilities.formatDate(parsedFallback, tz, "dd-MM-yyyy HH:mm");
  return value;
}

function findF30PressureHeaderRow_(sheet) {
  const endRow = Math.min(sheet.getLastRow(), 20);
  for (let r = 1; r <= endRow; r++) {
    const vals = sheet.getRange(r, 1, 1, 4).getDisplayValues()[0];
    if (/working\s+stream/i.test(String(vals[2] || "")) && /standby\s+stream/i.test(String(vals[3] || ""))) return r;
  }
  return -1;
}

function f30PressureValue_(pressureRow, stream) {
  let value = "";
  if (Array.isArray(pressureRow)) {
    value = pressureRow[stream === "w" ? 0 : 1];
  } else if (pressureRow && typeof pressureRow === "object") {
    value = firstDefinedValue_(pressureRow, stream === "w"
      ? ["workingPressure", "working_pressure", "workPressure", "workingValue", "workingStream", "working", "w", "Working"]
      : ["standbyPressure", "standby_pressure", "standbyValue", "standbyStream", "standby", "s", "Standby"]);
  }
  if (value && typeof value === "object") value = firstDefinedValue_(value, ["value", "pressure", "text"]);
  return value === undefined || value === null ? "" : value;
}

function f30IsComponentLabelOnly_(value) {
  let clean = String(value === undefined || value === null ? "" : value).trim();
  if (!clean) return false;
  clean = clean.replace(/^(?:REGULATOR|CRV|SSV\s*OPSO|SSV\s*UPSO)\s*:\s*/i, "").trim();
  const componentId = /^(?:REGULATOR|CRV|SSV\s*OPSO|SSV\s*UPSO)(?:[- ]\d+)?$/i;
  const componentIdWithMetadata = /^(?:REGULATOR|CRV|SSV\s*OPSO|SSV\s*UPSO)(?:[- ]\d+)?\s*\/\s*.+$/i;
  return componentId.test(clean) || componentIdWithMetadata.test(clean);
}

function sanitizeF30PressureRows_(data) {
  if (!data || typeof data !== "object") return data;
  const pressureLabels = ["REGULATOR", "CRV", "SSV OPSO", "SSV UPSO"];
  const source = Array.isArray(data.ps) ? data.ps : [];
  data.ps = pressureLabels.map(function(label, index) {
    const row = source[index] || {};
    const working = f30PressureValue_(row, "w");
    const standby = f30PressureValue_(row, "s");
    const normalized = row && typeof row === "object" && !Array.isArray(row) ? Object.assign({}, row) : {};
    normalized.lbl = normalized.lbl || label;
    normalized.w = f30IsComponentLabelOnly_(working) ? "" : working;
    normalized.s = f30IsComponentLabelOnly_(standby) ? "" : standby;
    return normalized;
  });
  return data;
}

function f30PressureCell_(label, value) {
  let clean = String(value === undefined || value === null ? "" : value).trim();
  if (clean) {
    const colonAt = clean.indexOf(":");
    if (colonAt !== -1 && clean.slice(0, colonAt).trim().toUpperCase() === label.toUpperCase()) {
      clean = clean.slice(colonAt + 1).trim();
    } else if (clean.toUpperCase().indexOf(label.toUpperCase()) === 0) {
      const remainder = clean.slice(label.length);
      if (/^[\s:]/.test(remainder)) clean = remainder.replace(/^\s*:?\s*/, "");
    }
  }
  return label + (clean ? ": " + clean : "");
}

function fillTemplateSheet_(formatType, slNo, d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (formatType === "F-22") {
    const sh = getSheetByNameFlexible_(ss, F22_TEMPLATE_NAME);
    if (!sh) throw new Error("Sheet '" + F22_TEMPLATE_NAME + "' kanipinchaledu!");

    updateSlNoInTemplate_(sh, slNo);
    safeSetCell_(sh, 5, 1, "NAME: " + (d.name || ""));
    safeSetCell_(sh, 5, 3, "DATE: " + (d.date || ""));
    safeSetCell_(sh, 6, 1, "ADDRESS: " + (d.addr || d.loc || ""));
    safeSetCell_(sh, 6, 3, "SKID MAKE/TYPE: " + (d.skid || ""));
    safeSetCell_(sh, 7, 1, "INDUSTRIAL/COMMERCIAL: " + (d.type || ""));
    safeSetCell_(sh, 7, 3, "FLOW CAPACITY: " + (d.cap || ""));

    const pHdr = findHeaderRow_(sh, 8, 15, "pressure check points");
    const mHdr = findHeaderRow_(sh, 18, 30, "meter check points");
    const sHdr = findHeaderRow_(sh, 30, 44, "seal number");
    const oHdr = findHeaderRow_(sh, 38, 56, "other check points");

    if (pHdr !== -1) ensureSectionHeaders_(sh, pHdr + 1, "OBSERVATIONS", "ACTION TAKEN (If Required)");
    if (mHdr !== -1) ensureSectionHeaders_(sh, mHdr + 1, "OBSERVATIONS", "ACTION TAKEN (If Required)");
    if (sHdr !== -1) ensureSectionHeaders_(sh, sHdr + 1, "OBSERVATIONS", "ACTION TAKEN (If Required)");
    if (oHdr !== -1) ensureSectionHeaders_(sh, oHdr + 1, "OBSERVATIONS", "ACTION TAKEN (If Required)");

    const pStart = pHdr !== -1 ? pHdr + 2 : 10;
    const mStart = mHdr !== -1 ? mHdr + 2 : 23;
    const sStart = sHdr !== -1 ? sHdr + 2 : 35;
    const oStart = oHdr !== -1 ? oHdr + 2 : 42;

    safeClearRange_(sh, pStart, (mHdr !== -1 ? mHdr - 1 : pStart + 11), 3, 4);
    safeClearRange_(sh, mStart, (sHdr !== -1 ? sHdr - 1 : mStart + 10), 3, 4);
    safeClearRange_(sh, sStart, (oHdr !== -1 ? oHdr - 1 : sStart + 5), 3, 4);
    safeClearRange_(sh, oStart, Math.min(sh.getLastRow(), oStart + 15), 3, 4);

    fillSectionBySerial_(sh, pStart, (mHdr !== -1 ? mHdr - 1 : pStart + 14), d.pressure);
    fillSectionBySerial_(sh, mStart, (sHdr !== -1 ? sHdr - 1 : mStart + 14), d.meter);
    fillSectionBySerial_(sh, sStart, (oHdr !== -1 ? oHdr - 1 : sStart + 10), d.seal);
    fillSectionBySerial_(sh, oStart, Math.min(sh.getLastRow(), oStart + 22), d.other);

    const lastRow = sh.getLastRow();
    for (let r = oStart + 10; r <= lastRow; r++) {
      const v = String(sh.getRange(r, 1).getDisplayValue() || "").toLowerCase();
      if (v.includes("other observation")) {
        safeSetCell_(sh, r, 1, "Any Other Observation's: " + (d.otherObs || ""));
      }
      if (v.includes("maintenance tech")) {
        safeSetCell_(sh, r + 1, 1, "Name: " + (d.tname || ""));
        safeSetCell_(sh, r + 1, 3, "Name: " + (d.sname || ""));
        safeSetCell_(sh, r + 2, 1, "Designation: " + (d.tdes || ""));
        safeSetCell_(sh, r + 2, 3, "Designation: " + (d.sdes || ""));
        safeSetCell_(sh, r + 3, 1, "Signature: " + (d.tsig || ""));
        safeSetCell_(sh, r + 3, 3, "Signature: " + (d.ssig || ""));
        break;
      }
    }

    SpreadsheetApp.flush();
    return sh;
  }

  const sh = getSheetByNameFlexible_(ss, F30_TEMPLATE_NAME);
  if (!sh) throw new Error("Sheet '" + F30_TEMPLATE_NAME + "' kanipinchaledu!");

  const pressureHeaderRow = findF30PressureHeaderRow_(sh);
  if (pressureHeaderRow === -1) throw new Error("F-30 pressure header with Working Stream and Standby Stream was not found.");
  const pressureLabels = ["REGULATOR", "CRV", "SSV OPSO", "SSV UPSO"];
  const ps = Array.isArray(d.ps) ? d.ps : [];
  const pressureValues = pressureLabels.map((label, i) => {
    const pressureRow = ps[i] || {};
    const workingValue = f30PressureValue_(pressureRow, "w");
    const standbyValue = f30PressureValue_(pressureRow, "s");
    return {
      workingValue: f30IsComponentLabelOnly_(workingValue) ? "" : workingValue,
      standbyValue: f30IsComponentLabelOnly_(standbyValue) ? "" : standbyValue
    };
  });

  updateSlNoInTemplate_(sh, slNo);

  safeSetCell_(sh, 4, 1, "SITE LOCATION: " + (d.loc || ""));
  safeSetCell_(sh, 4, 3, "PURPOSE OF OPENING THE SKID: " + (d.purp || ""));
  safeSetCell_(sh, 5, 1, "DATE & TIME: " + f30DateTimeText_(d));
  safeSetCell_(sh, 6, 1, "CUSTOMER: " + (d.cust || ""));
  safeSetCell_(sh, 7, 1, "FLOW CAPACITY (SCMH): " + (d.cap || ""));
  safeSetCell_(sh, 8, 1, "WORKING STREAM: " + (d.ws || ""));
  safeSetCell_(sh, 9, 1, "SKID MAKE/NO.: " + (d.skid || ""));
  safeSetCell_(sh, 10, 1, "METER NO.: " + (d.meter || ""));

  for (let i = 0; i < pressureLabels.length; i++) {
    const targetRow = pressureHeaderRow + i + 1;
    safeSetCell_(sh, targetRow, 3, f30PressureCell_(pressureLabels[i], pressureValues[i].workingValue));
    safeSetCell_(sh, targetRow, 4, f30PressureCell_(pressureLabels[i], pressureValues[i].standbyValue));
  }

  const chkHdrRow = findHeaderRow_(sh, 1, Math.min(sh.getLastRow(), 20), "check point");
  if (chkHdrRow === -1) throw new Error("F-30 checkpoint header was not found.");
  ensureSectionHeaders_(sh, chkHdrRow, "CONDITION", "REMARK");
  const lastRow = sh.getLastRow();
  let signRow = -1;
  for (let r = chkHdrRow + 1; r <= lastRow; r++) {
    const rowText = sh.getRange(r, 1, 1, Math.min(4, sh.getMaxColumns())).getDisplayValues()[0].join(" ").toLowerCase();
    if (rowText.includes("maintenance by sign")) {
      signRow = r;
      break;
    }
  }

  const checkEndRow = signRow === -1 ? lastRow : signRow - 1;
  const checkpointRows = [];
  const seenSerials = {};
  for (let r = chkHdrRow + 1; r <= checkEndRow; r++) {
    const serial = f30SerialNumber_(sh.getRange(r, 1).getDisplayValue());
    const checkpointText = String(sh.getRange(r, 2).getDisplayValue() || "").trim();
    if (!serial || !checkpointText) continue;
    if (seenSerials[serial]) throw new Error("F-30 template has duplicate checkpoint SN " + serial + ".");
    checkpointRows.push({ row: r, serial: serial });
    seenSerials[serial] = true;
  }
  const missingSerials = [];
  for (let serial = 1; serial <= 26; serial++) if (!seenSerials[serial]) missingSerials.push(serial);
  if (missingSerials.length) throw new Error("F-30 template is missing checkpoint SN: " + missingSerials.join(", "));
  checkpointRows.sort((a, b) => a.serial - b.serial);
  fillF30Checks_(sh, checkpointRows, d.checks || []);

  if (signRow !== -1) {
    safeSetCell_(sh, signRow, 1, "Maintenance by Sign: " + (d.msig || ""));
    safeSetCell_(sh, signRow, 3, "Verified by Sign (O&M Executive): " + (d.esig || ""));
    safeSetCell_(sh, signRow + 1, 1, "Name: " + (d.mname || ""));
    safeSetCell_(sh, signRow + 1, 3, "Name: " + (d.ename || ""));
    safeSetCell_(sh, signRow + 2, 1, "Date: " + (d.mdate || ""));
    safeSetCell_(sh, signRow + 2, 3, "Date: " + (d.edate || ""));
  }

  SpreadsheetApp.flush();
  return sh;
}

function prepareF30PdfLayout_(sheet, marginInches) {
  const lastCol = Math.max(sheet.getLastColumn(), 4);
  const savedWidths = [];
  for (let c = 1; c <= lastCol; c++) savedWidths.push(sheet.getColumnWidth(c));

  // Google Sheets column widths use pixels; use the printable A4 width in pixels.
  // Columns C and D stay close in width so Working and Standby pressure values
  // have comparable space, while the remark column still has the largest share.
  const printableWidthPx = Math.max(360, (8.27 - 2 * marginInches) * 96);
  const ratios = [0.06, 0.27, 0.28, 0.39];
  for (let c = 1; c <= 4; c++) {
    sheet.setColumnWidth(c, Math.max(42, Math.round(printableWidthPx * ratios[c - 1])));
  }
  SpreadsheetApp.flush();

  return function restore() {
    for (let c = 1; c <= savedWidths.length; c++) sheet.setColumnWidth(c, savedWidths[c - 1]);
    SpreadsheetApp.flush();
  };
}

function prepareSinglePageLayout_(sheet, formatType, marginInches) {
  if (formatType === "F-30") return prepareF30PdfLayout_(sheet, marginInches);

  const lastCol = Math.max(sheet.getLastColumn(), 4);
  const lastRow = Math.max(sheet.getLastRow(), 1);
  let signOffStartRow = lastRow + 1;
  for (let r = 4; r <= lastRow; r++) {
    const rowText = sheet.getRange(r, 1, 1, Math.min(4, lastCol)).getDisplayValues()[0].join(" ").toLowerCase();
    if (rowText.includes("maintenance tech") || rowText.includes("maintenance by sign") || rowText.includes("verified by sign")) {
      signOffStartRow = r;
      break;
    }
  }
  const savedWidths = [];
  const savedHeights = [];

  const bodyStartRow = Math.min(4, lastRow + 1);
  const bodyEndRow = Math.min(lastRow, signOffStartRow - 1);
  const hasBody = bodyEndRow >= bodyStartRow;
  const bodyRange = hasBody
    ? sheet.getRange(bodyStartRow, 1, bodyEndRow - bodyStartRow + 1, lastCol)
    : null;
  const savedBodyFontSizes = bodyRange ? bodyRange.getFontSizes() : [];
  const savedBodyWraps = bodyRange ? bodyRange.getWraps() : [];

  for (let c = 1; c <= lastCol; c++) savedWidths.push(sheet.getColumnWidth(c));
  for (let r = 1; r <= lastRow; r++) savedHeights.push(sheet.getRowHeight(r));

  const printableWidthPt = Math.max(300, (8.27 - 2 * marginInches) * 72);
  const ratios = [0.08, 0.34, 0.24, 0.34];

  for (let c = 1; c <= 4; c++) {
    sheet.setColumnWidth(c, Math.max(40, Math.round(printableWidthPt * ratios[c - 1])));
  }

  // Keep Rows 1-3 and sign-off rows untouched; only scale the body block.
  if (bodyRange) {
    bodyRange.setFontSize(9).setWrap(true);
  }

  const vals = sheet.getRange(1, 1, lastRow, 4).getDisplayValues();
  for (let r = bodyStartRow; r <= bodyEndRow; r++) {
    const rowVals = vals[r - 1] || [];
    const maxLen = Math.max(
      String(rowVals[0] || "").length,
      String(rowVals[1] || "").length,
      String(rowVals[2] || "").length,
      String(rowVals[3] || "").length
    );
    const height = maxLen > 85 ? 24 : (maxLen > 45 ? 18 : 15);
    sheet.setRowHeight(r, height);
  }

  SpreadsheetApp.flush();

  return function restore() {
    for (let c = 1; c <= savedWidths.length; c++) sheet.setColumnWidth(c, savedWidths[c - 1]);
    for (let r = 1; r <= savedHeights.length; r++) sheet.setRowHeight(r, savedHeights[r - 1]);
    if (bodyRange) {
      bodyRange.setFontSizes(savedBodyFontSizes).setWraps(savedBodyWraps);
    }
    SpreadsheetApp.flush();
  };
}

function fetchPdfBlob_(sheet, fileName, marginInches) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const url =
    "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?" +
    "format=pdf&size=A4&portrait=true&fitw=true&fith=true&scale=4" +
    "&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false" +
    "&gid=" + sheet.getSheetId() +
    "&top_margin=" + marginInches +
    "&bottom_margin=" + marginInches +
    "&left_margin=" + marginInches +
    "&right_margin=" + marginInches;

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error("PDF export failed (HTTP " + response.getResponseCode() + ").");
  }

  const folder = getOrCreateFolder_(PDF_FOLDER_NAME);
  const file = folder.createFile(response.getBlob().setName(fileName + ".pdf"));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function exportF22Pdf_(sheet, fileName) {
  const margin = 0.6;
  const restore = prepareSinglePageLayout_(sheet, "F-22", margin);
  try {
    return fetchPdfBlob_(sheet, fileName, margin);
  } finally {
    restore();
  }
}

function exportF30Pdf_(sheet, fileName) {
  const margin = 0.35;
  const restore = prepareSinglePageLayout_(sheet, "F-30", margin);
  try {
    return fetchPdfBlob_(sheet, fileName, margin);
  } finally {
    restore();
  }
}

function exportSheetAsPdf_(sheet, fileName, formatType) {
  return formatType === "F-30"
    ? exportF30Pdf_(sheet, fileName)
    : exportF22Pdf_(sheet, fileName);
}

function listSavedMaintenanceReports(query) {
  const sh = getOrCreateMaintSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];

  const vals = sh.getRange(2, 1, lastRow - 1, MAINT_HEADERS.length).getDisplayValues();
  const q = (query || "").toString().trim().toLowerCase();
  const out = [];

  for (let i = vals.length - 1; i >= 0; i--) {
    const r = vals[i];
    const rowIndex = i + 2;
    const slNo = r[0] || "";
    const savedAt = r[1] || "";
    const fmt = r[2] || "";
    const custName = r[3] || "";
    const custId = r[4] || "";
    const tech = r[5] || "";
    const charge = r[6] || "";
    const pdfUrl = r[7] || "";
    const jsonStr = r[8] || "{}";

    const hay = [slNo, fmt, custName, custId, tech, savedAt].join(" ").toLowerCase();
    if (!q || hay.includes(q)) {
      let parsed = {};
      try { parsed = JSON.parse(jsonStr); } catch (e) { parsed = {}; }
      out.push({
        sheetRow: rowIndex,
        slNo: slNo,
        savedAt: savedAt,
        formatType: fmt,
        customerName: custName,
        customerId: custId,
        techName: tech,
        chargeName: charge,
        pdfUrl: pdfUrl,
        data: parsed
      });
    }
    if (out.length >= 30) break;
  }
  return out;
}

function saveOrUpdateMaintenanceReport(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getOrCreateMaintSheet_();
    const nowStr = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MM-yyyy HH:mm");

    const editRow = Number(payload.editSheetRow || 0);
    const isEdit = editRow >= 2 && editRow <= sh.getLastRow();

    const slNo = isEdit
      ? (String(payload.slNo || sh.getRange(editRow, 1).getDisplayValue() || "").trim() || getNextMaintSlNo_())
      : getNextMaintSlNo_();

    const formatType = payload.formatType || "F-22";
    const custName = payload.customerName || "";
    const custId = payload.customerId || "";
    const techName = payload.techName || "";
    const chargeName = payload.chargeName || "";
    const dataObj = payload.data || {};
    if (formatType === "F-30") sanitizeF30PressureRows_(dataObj);
    const jsonStr = JSON.stringify(dataObj);

    const tplSheet = fillTemplateSheet_(formatType, slNo, dataObj);

    let pdfUrl = isEdit ? (payload.existingPdfUrl || "") : "";
    if (payload.generatePdf) {
      const safeCust = (custName || "Site").replace(/[^a-zA-Z0-9_-]/g, "_").slice(0, 25);
      pdfUrl = exportSheetAsPdf_(tplSheet, "BGL_" + formatType + "_" + slNo + "_" + safeCust, formatType);
    }

    const rowValues = [slNo, nowStr, formatType, custName, custId, techName, chargeName, pdfUrl, jsonStr];

    if (isEdit) {
      sh.getRange(editRow, 1, 1, rowValues.length).setValues([rowValues]);
      return {
        success: true,
        message: "Updated Report Sl. No. " + slNo + "!",
        time: nowStr,
        slNo: slNo,
        sheetRow: editRow,
        pdfUrl: pdfUrl
      };
    } else {
      sh.appendRow(rowValues);
      const newRowNum = sh.getLastRow();
      return {
        success: true,
        message: "Saved New Report Sl. No. " + slNo + "!",
        time: nowStr,
        slNo: slNo,
        sheetRow: newRowNum,
        pdfUrl: pdfUrl
      };
    }
  } finally {
    lock.releaseLock();
  }
}

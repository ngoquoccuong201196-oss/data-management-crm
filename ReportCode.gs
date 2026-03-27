/**
 * HANYOUNG NUX VIETNAM - MEETING REPORT
 * V9.3 STABLE PRODUCTION VERSION
 * Engine: Google Sheets template -> map cells -> export PDF
 *
 * FIXED DEFINITIVELY:
 * - Keep company logo from template (do NOT remove all images)
 * - Insert photos using Drive thumbnail (avoid blob too large error)
 * - All mapped text = Arial 9, normal, left aligned
 * - Keep mapped spreadsheet file in folder "Sheet"
 * - Export PDF to folder "PDF"
 * - Lookup CUSTOMER_ID by shared resolver (Tax -> fallback company/location)
 */

const CONFIG = {
  RESPONSE_SHEET_NAME: 'MEETING RECORD',
  MASTER_SHEET_NAME: 'CUSTOMER',

  MASTER_CUSTOMER_ID_HEADER: 'CUSTOMER_ID',
  MASTER_TAX_CODE_HEADER: 'TAX_CODE',

  CUSTOMER_ID_COLUMN_NAME: 'CUSTOMER_ID',
  LINK_STATUS_COLUMN_NAME: 'LINK_STATUS',
  PDF_URL_COLUMN_NAME: 'REPORT_PDF_URL',
  SHEET_URL_COLUMN_NAME: 'REPORT_SHEET_URL',
  WRITE_SHEET_URL: false,

  LINK_STATUS_LINKED: 'LINKED',
  LINK_STATUS_NO_CUSTOMER: 'MEETING_NO_CUSTOMER',

  BASE_REPORT_FOLDER_ID: '12SztJfYvN2K3d5QA-_Saini91PVaFrsn',
  BASE_REPORT_FOLDER_NAME_IF_EMPTY: 'HYNX_MEETING_REPORTS',
  PDF_SUBFOLDER_NAME: 'PDF',
  SHEET_SUBFOLDER_NAME: 'Sheet',

  REPORT_TEMPLATE_SPREADSHEET_ID: '1pDX2dtYlZjL26I9qGZlTOSh_Tkh3fW1r2v7rJbkmdac',
  REPORT_TEMPLATE_SHEET_NAME: 'REPORT FORM',

  FILE_PREFIX: 'HYNX_MEETING_REPORT',

  // Photo fit size inside template cells
  PHOTO_MAX_WIDTH: 280,
  PHOTO_MAX_HEIGHT: 180,

  // Drive thumbnail retry sizes
  PHOTO_THUMB_SIZES: [1200, 1000, 800, 600, 400, 300, 200],

  // PDF export area = A1:H26
  EXPORT_RANGE: {
    r1: 0,
    c1: 0,
    r2: 26,
    c2: 8
  }
};

/**
 * Trigger entry point
 */
function onMeetingReportSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  if (!sh) throw new Error('Sheet not found: ' + CONFIG.RESPONSE_SHEET_NAME);

  const row = (e && e.range) ? e.range.getRow() : sh.getLastRow();
  if (row < 2) return;

  const headerMap = getHeaderMap_(sh);
  ensureOutputColumns_(sh, headerMap);

  const rowObj = getRowObject_(sh, row);

  try {
    const out = buildMeetingReport_(ss, rowObj);

    sh.getRange(row, headerMap[CONFIG.CUSTOMER_ID_COLUMN_NAME]).setValue(out.customerId || '');
    sh.getRange(row, headerMap[CONFIG.LINK_STATUS_COLUMN_NAME]).setValue(out.linkStatus || '');
    sh.getRange(row, headerMap[CONFIG.PDF_URL_COLUMN_NAME]).setValue(out.pdfUrl || '');

    if (CONFIG.WRITE_SHEET_URL) {
      sh.getRange(row, headerMap[CONFIG.SHEET_URL_COLUMN_NAME]).setValue(out.sheetUrl || '');
    }
  } catch (err) {
    sh.getRange(row, headerMap[CONFIG.LINK_STATUS_COLUMN_NAME]).setValue('ERROR');
    sh.getRange(row, headerMap[CONFIG.PDF_URL_COLUMN_NAME]).setValue(
      'ERROR: ' + (err && err.message ? err.message : String(err))
    );
    throw err;
  }
}

/**
 * Manual backfill
 */
function runBackfillLast3Meetings() {
  runBackfillLastNMeetings(3);
}

function runBackfillLastNMeetings(n) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  if (!sh) throw new Error('Sheet not found: ' + CONFIG.RESPONSE_SHEET_NAME);

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;

  const startRow = Math.max(2, lastRow - n + 1);
  const rows = [];
  for (let r = startRow; r <= lastRow; r++) rows.push(r);

  backfillMeetingReportsByRowNumbers_(rows);
}

function runBackfillSpecific3Rows() {
  backfillMeetingReportsByRowNumbers_([48,49,50]);
}

function backfillMeetingReportsByRowNumbers_(rowNumbers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  if (!sh) throw new Error('Sheet not found: ' + CONFIG.RESPONSE_SHEET_NAME);

  const headerMap = getHeaderMap_(sh);
  ensureOutputColumns_(sh, headerMap);

  const pdfCol = headerMap[CONFIG.PDF_URL_COLUMN_NAME];

  rowNumbers.forEach(function(row) {
    if (row < 2) return;

    const currentPdfValue = String(sh.getRange(row, pdfCol).getValue() || '').trim();
    if (currentPdfValue && !currentPdfValue.startsWith('ERROR')) return;

    try {
      const rowObj = getRowObject_(sh, row);
      const out = buildMeetingReport_(ss, rowObj);

      sh.getRange(row, headerMap[CONFIG.CUSTOMER_ID_COLUMN_NAME]).setValue(out.customerId || '');
      sh.getRange(row, headerMap[CONFIG.LINK_STATUS_COLUMN_NAME]).setValue(out.linkStatus || '');
      sh.getRange(row, headerMap[CONFIG.PDF_URL_COLUMN_NAME]).setValue(out.pdfUrl || '');

      if (CONFIG.WRITE_SHEET_URL) {
        sh.getRange(row, headerMap[CONFIG.SHEET_URL_COLUMN_NAME]).setValue(out.sheetUrl || '');
      }
    } catch (err) {
      sh.getRange(row, headerMap[CONFIG.LINK_STATUS_COLUMN_NAME]).setValue('ERROR');
      sh.getRange(row, headerMap[CONFIG.PDF_URL_COLUMN_NAME]).setValue(
        'ERROR: ' + (err && err.message ? err.message : String(err))
      );
    }
  });
}

function ensureOutputColumns_(sh, headerMap) {
  ensureColumn_(sh, headerMap, CONFIG.CUSTOMER_ID_COLUMN_NAME);
  ensureColumn_(sh, headerMap, CONFIG.LINK_STATUS_COLUMN_NAME);
  ensureColumn_(sh, headerMap, CONFIG.PDF_URL_COLUMN_NAME);
  if (CONFIG.WRITE_SHEET_URL) {
    ensureColumn_(sh, headerMap, CONFIG.SHEET_URL_COLUMN_NAME);
  }
}

function buildMeetingReport_(ss, rowObj) {
  const tz = Session.getScriptTimeZone();
  const now = new Date();

  // ===== Response mapping =====
  const timestamp = pick_(rowObj, ['Dấu thời gian', 'Timestamp', 'Dau thoi gian'], now);
  const meetingDateObj = pick_(rowObj, ['MEETING DATE', 'Meeting Date'], timestamp);
  const meetingDate = asDate_(meetingDateObj, now);
  const reportDate = toDisplayDate_(meetingDateObj, tz);

  const staffPic = safe_(pick_(rowObj, ['PIC', 'Pic', 'Địa chỉ email', 'Email Address']));
  const staffEmail = safe_(pick_(rowObj, ['Địa chỉ email', 'Email Address']));
  const companyName = safe_(pick_(rowObj, ['COMPANY NAME', 'Company Name']));
  const companyType = safe_(pick_(rowObj, ['COMPANY TYPE', 'Company Type']));
  const meetingLocation = safe_(pick_(rowObj, ['MEETING LOCATION', 'Meeting Location']));
  const website = safe_(pick_(rowObj, ['WEBSITE', 'Website']));
  const cellphone = safe_(pick_(rowObj, ['CELLPHONE', 'Cellphone', 'PHONE', 'Phone']));
  const customerEmail = safe_(pick_(rowObj, ['EMAIL', 'Customer Email']));
  const customerAddress = safe_(pick_(rowObj, [
    'CUSTOMERS ADDRESS\n(Địa chỉ cụ thể)',
    'CUSTOMERS ADDRESS (Địa chỉ cụ thể)',
    'CUSTOMERS ADDRESS'
  ]));
  const customerPic = safe_(pick_(rowObj, [
    'P.I.C OF CUSTOMERS\n(Tên người mình gặp)',
    'P.I.C OF CUSTOMERS (Tên người mình gặp)',
    'P.I.C OF CUSTOMERS'
  ]));
  const customerPosition = safe_(pick_(rowObj, ['CUST. POSITION', 'Customer Position', 'POSITION']));
  const taxCode = normalizeTaxCode_(pick_(rowObj, ['TAX_CODE', 'TAX CODE', 'Tax code']));
  const mainProduct = safe_(pick_(rowObj, ['MAIN PRODUCT OF CUSTO', 'MAIN PRODUCT OF CUSTOMERS', 'MAIN PRODUCT']));
  const purposeMeeting = safe_(pick_(rowObj, ['PURPOSE MEETING', 'Purpose Meeting']));
  const resultMeeting = safe_(pick_(rowObj, ['RESULT MEETING', 'Result Meeting']));
  const photoRaw = pick_(rowObj, ['PHOTO', 'Photo', 'PHOTOS']);

  // ===== Lookup =====
  const customerId = lookupCustomerIdForReport_(taxCode, companyName, meetingLocation);
  const linkStatus = customerId ? CONFIG.LINK_STATUS_LINKED : CONFIG.LINK_STATUS_NO_CUSTOMER;

  if (!normText_(staffPic) || !normText_(companyName)) {
    return {
      customerId: customerId,
      linkStatus: 'SKIPPED_MISSING_PIC_OR_COMPANY',
      pdfUrl: '',
      sheetUrl: ''
    };
  }

  // ===== Photos =====
  const photoFileIdsAll = parseDriveFileIds_(photoRaw);
  const photoFileIds = photoFileIdsAll.slice(0, 4);

  // ===== Folder structure =====
  const baseFolder = getOrCreateBaseFolder_();
  const yearStr = Utilities.formatDate(meetingDate, tz, 'yyyy');
  const monthStr = Utilities.formatDate(meetingDate, tz, 'MM');
  const picFolderName = sanitizeFolderName_(staffPic);

  const picRoot = getOrCreateFolderPath_(baseFolder, [yearStr, monthStr, picFolderName]);
  const pdfFolder = getOrCreateChildFolder_(picRoot, CONFIG.PDF_SUBFOLDER_NAME);
  const sheetFolder = getOrCreateChildFolder_(picRoot, CONFIG.SHEET_SUBFOLDER_NAME);

  const safeCompany = sanitizeFileName_(companyName);
  const baseName = [
    CONFIG.FILE_PREFIX,
    reportDate.replace(/\//g, '-'),
    safeCompany,
    Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss')
  ].join(' - ');

  // ===== Copy template spreadsheet =====
  const templateFile = DriveApp.getFileById(CONFIG.REPORT_TEMPLATE_SPREADSHEET_ID);
  const copiedFile = templateFile.makeCopy(baseName, sheetFolder);
  const reportSs = SpreadsheetApp.openById(copiedFile.getId());
  const reportSh = reportSs.getSheetByName(CONFIG.REPORT_TEMPLATE_SHEET_NAME);
  if (!reportSh) throw new Error('Template sheet not found: ' + CONFIG.REPORT_TEMPLATE_SHEET_NAME);

  normalizeCopiedSpreadsheet_(reportSs, reportSh);

  // IMPORTANT:
  // Do NOT remove all images from sheet.
  // Keeping template logo is mandatory.
  clearPhotoAreaImagesOnly_(reportSh);

  // ===== Map cells =====
  reportSh.getRange('C4').setValue(customerId || '');
  reportSh.getRange('C5').setValue(reportDate);
  reportSh.getRange('C6').setValue(staffPic);
  reportSh.getRange('C7').setValue(meetingLocation);

  reportSh.getRange('E7').setValue(website);
  reportSh.getRange('G7').setNumberFormat('@');
  reportSh.getRange('G7').setValue(taxCode);
  reportSh.getRange('E8').setValue(customerPic);
  reportSh.getRange('E9').setValue(cellphone);
  reportSh.getRange('G8').setValue(customerPosition);
  reportSh.getRange('G9').setValue(customerEmail);

  setRangeValue_(reportSh, 'E5:G5', companyName);
  setRangeValue_(reportSh, 'E6:G6', customerAddress);

  setRangeValue_(reportSh, 'C12:G12', staffPic);
  setRangeValue_(reportSh, 'C13:G13', customerPic);

  setRangeValue_(reportSh, 'C16:G16', companyType);
  setRangeValue_(reportSh, 'C17:G17', mainProduct);

  setRangeValue_(reportSh, 'B20:G20', purposeMeeting);
  setRangeValue_(reportSh, 'B22:G22', resultMeeting);

  applyMappedTextFormatting_(reportSh);

  // ===== Insert photos =====
    const photoAnchors = [
    { a1: 'B25:C25', col: 2, row: 25 },
    { a1: 'D25:E25', col: 4, row: 25 },
    { a1: 'F25:G25', col: 6, row: 25 }
  ];

  for (let i = 0; i < photoFileIds.length && i < photoAnchors.length; i++) {
    try {
      insertImageIntoMergedRangeFromDriveThumbnail_(reportSh, photoFileIds[i], photoAnchors[i].a1);
    } catch (imgErr) {
      reportSh.getRange(photoAnchors[i].a1).getCell(1, 1).setValue('PHOTO ERROR');
    }
  }

  SpreadsheetApp.flush();

  // ===== Export PDF =====
  const pdfBlob = exportSheetAsPdf_(reportSs.getId(), reportSh.getSheetId(), baseName + '.pdf');
  const pdfFile = pdfFolder.createFile(pdfBlob);

  return {
    customerId: customerId,
    linkStatus: linkStatus,
    pdfUrl: pdfFile.getUrl(),
    sheetUrl: copiedFile.getUrl()
  };
}

/**
 * Keep report sheet as active sheet.
 */
function normalizeCopiedSpreadsheet_(ss, reportSh) {
  try {
    ss.setActiveSheet(reportSh);
  } catch (_) {}
}

/**
 * Write value safely into merged / unmerged range.
 */
function setRangeValue_(sheet, a1, value) {
  const range = sheet.getRange(a1);
  if (range.isPartOfMerge()) {
    range.getCell(1, 1).setValue(value);
  } else {
    range.setValue(value);
  }
}

/**
 * Force mapped text to:
 * - Arial
 * - Size 9
 * - Normal (not bold)
 * - Left aligned
 * - Vertical middle
 */
function applyMappedTextFormatting_(sheet) {
  const allRanges = [
    'C4', 'C5', 'C6', 'C7',
    'E5:G5', 'E6:G6',
    'E7', 'G7',
    'E8', 'G8',
    'E9', 'G9',
    'C12:G12', 'C13:G13',
    'C16:G16', 'C17:G17',
    'B20:G20', 'B22:G22'
  ];

  sheet.getRangeList(allRanges)
    .setFontFamily('Arial')
    .setFontSize(9)
    .setFontWeight('normal')
    .setHorizontalAlignment('left');

  sheet.getRangeList([
    'C4', 'C5', 'C6', 'C7',
    'E5:G5', 'E6:G6',
    'E7', 'G7',
    'E8', 'G8',
    'E9', 'G9',
    'C12:G12', 'C13:G13',
    'C16:G16', 'C17:G17'
  ]).setVerticalAlignment('middle');

  // Purpose / Result: top-left
  sheet.getRangeList([
    'B20:G20', 'B22:G22'
  ]).setVerticalAlignment('top');

  // Wrap for long content
  sheet.getRangeList([
    'E5:G5', 'E6:G6', 'E7', 'G7',
    'B20:G20', 'B22:G22'
  ]).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

/**
 * Only remove images anchored in photo area rows 24-26.
 * Keeps company logo in header.
 */
function clearPhotoAreaImagesOnly_(sheet) {
  const images = sheet.getImages();
  images.forEach(function(img) {
    try {
      const anchor = img.getAnchorCell();
      if (!anchor) return;

      const row = anchor.getRow();
      const col = anchor.getColumn();

      // Only remove images inside photo block B25:G25
      if (row === 25 && col >= 2 && col <= 7) {
        img.remove();
      }
    } catch (_) {}
  });
}

/**
 * Insert image using Drive thumbnail to avoid original blob too large.
 */
function insertImageIntoMergedRangeFromDriveThumbnail_(sheet, fileId, a1Range) {
  const targetRange = sheet.getRange(a1Range);

  const box = getRangePixelBox_(sheet, targetRange);
  const maxW = Math.min(CONFIG.PHOTO_MAX_WIDTH, Math.max(40, box.width - 2));
  const maxH = Math.min(CONFIG.PHOTO_MAX_HEIGHT, Math.max(40, box.height - 2));

  let lastErr = null;

  for (let i = 0; i < CONFIG.PHOTO_THUMB_SIZES.length; i++) {
    const size = CONFIG.PHOTO_THUMB_SIZES[i];

    try {
      const blob = getDriveThumbnailBlob_(fileId, size);

      // Insert temp image to read actual blob size
      const tmp = sheet.insertImage(blob, box.startCol, box.startRow, 0, 0);
      const origW = tmp.getWidth();
      const origH = tmp.getHeight();
      tmp.remove();

      const scale = Math.min(maxW / origW, maxH / origH, 1);
      const newW = Math.max(1, Math.round(origW * scale));
      const newH = Math.max(1, Math.round(origH * scale));

      const offsetX = Math.max(0, Math.floor((box.width - newW) / 2));
      const offsetY = Math.max(0, Math.floor((box.height - newH) / 2));

      const img = sheet.insertImage(blob, box.startCol, box.startRow, offsetX, offsetY);
      img.setWidth(newW);
      img.setHeight(newH);
      return;
    } catch (err) {
      lastErr = err;
    }
  }

  throw new Error(
    'Photo insert failed for fileId ' + fileId +
    ': ' + (lastErr && lastErr.message ? lastErr.message : lastErr)
  );
}

function getRangePixelBox_(sheet, range) {
  const startRow = range.getRow();
  const startCol = range.getColumn();
  const numRows = range.getNumRows();
  const numCols = range.getNumColumns();

  let width = 0;
  for (let c = startCol; c < startCol + numCols; c++) {
    width += sheet.getColumnWidth(c);
  }

  let height = 0;
  for (let r = startRow; r < startRow + numRows; r++) {
    height += sheet.getRowHeight(r);
  }

  return {
    startRow: startRow,
    startCol: startCol,
    width: width,
    height: height
  };
}

function getDriveThumbnailBlob_(fileId, maxPx) {
  const token = ScriptApp.getOAuthToken();

  const urls = [
    'https://drive.google.com/thumbnail?id=' + encodeURIComponent(fileId) + '&sz=w' + maxPx,
    'https://drive.google.com/uc?export=view&id=' + encodeURIComponent(fileId)
  ];

  for (let i = 0; i < urls.length; i++) {
    const response = UrlFetchApp.fetch(urls[i], {
      headers: { Authorization: 'Bearer ' + token },
      followRedirects: true,
      muteHttpExceptions: true
    });

    if (response.getResponseCode() === 200) {
      const blob = response.getBlob();
      blob.setName('img_' + fileId + '.jpg');
      return blob;
    }
  }

  throw new Error('Thumbnail fetch failed for image ' + fileId);
}

/**
 * Export one sheet as A4 PDF
 */
function exportSheetAsPdf_(spreadsheetId, sheetId, outputName) {
  const rng = CONFIG.EXPORT_RANGE;

  const url =
    'https://docs.google.com/spreadsheets/d/' + spreadsheetId + '/export' +
    '?format=pdf' +
    '&size=A4' +
    '&portrait=true' +
    '&fitw=true' +
    '&scale=2' +
    '&sheetnames=false' +
    '&printtitle=false' +
    '&pagenumbers=false' +
    '&gridlines=false' +
    '&fzr=false' +
    '&attachment=true' +
    '&single=true' +
    '&gid=' + sheetId +
    '&ir=false' +
    '&ic=false' +
    '&r1=' + rng.r1 +
    '&c1=' + rng.c1 +
    '&r2=' + rng.r2 +
    '&c2=' + rng.c2 +
    '&top_margin=0.20' +
    '&bottom_margin=0.20' +
    '&left_margin=0.20' +
    '&right_margin=0.20';

  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  if (code !== 200) {
    throw new Error('PDF export failed. HTTP ' + code + ': ' + response.getContentText());
  }

  return response.getBlob().setName(outputName);
}

function lookupCustomerIdForReport_(taxCode, companyName, location) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.CUSTOMER_SHEET || CONFIG.MASTER_SHEET_NAME);
  if (!sh) return '';

  const hit = resolveCustomerShared_(sh, {
    CUSTOMER_ID: '',
    TAX_CODE: taxCode || '',
    COMPANY_NAME: companyName || '',
    LOCATION: location || ''
  });

  return hit.found ? hit.customerId : '';
}

function ensureColumn_(sh, headerMap, colName) {
  let col = headerMap[colName];
  if (!col) {
    col = sh.getLastColumn() + 1;
    sh.getRange(1, col).setValue(colName);
    headerMap[colName] = col;
  }
  return col;
}

function getHeaderMap_(sh) {
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const map = {};
  headers.forEach((h, idx) => {
    const key = String(h || '').trim();
    if (key) map[key] = idx + 1;
  });
  return map;
}

function getRowObject_(sh, rowNumber) {
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => String(h || '').trim());
  const values = sh.getRange(rowNumber, 1, 1, lastCol).getDisplayValues()[0];
  const obj = {};
  for (let i = 0; i < headers.length; i++) obj[headers[i]] = values[i];
  return obj;
}

function getOrCreateBaseFolder_() {
  if (CONFIG.BASE_REPORT_FOLDER_ID) return DriveApp.getFolderById(CONFIG.BASE_REPORT_FOLDER_ID);

  const folders = DriveApp.getFoldersByName(CONFIG.BASE_REPORT_FOLDER_NAME_IF_EMPTY);
  if (folders.hasNext()) return folders.next();

  return DriveApp.createFolder(CONFIG.BASE_REPORT_FOLDER_NAME_IF_EMPTY);
}

function getOrCreateFolderPath_(rootFolder, parts) {
  let current = rootFolder;
  for (const name of parts) {
    current = getOrCreateChildFolder_(current, name);
  }
  return current;
}

function getOrCreateChildFolder_(parent, name) {
  const safeName = sanitizeFolderName_(name);
  const it = parent.getFoldersByName(safeName);
  if (it.hasNext()) return it.next();
  return parent.createFolder(safeName);
}

function pick_(obj, keys, fallback) {
  for (const k of keys) {
    if (obj && Object.prototype.hasOwnProperty.call(obj, k)) {
      const v = obj[k];
      if (v !== null && v !== undefined && String(v).trim() !== '') return v;
    }
  }
  return fallback;
}

function parseDriveFileIds_(photoCellValue) {
  if (!photoCellValue) return [];

  const tokens = String(photoCellValue)
    .replace(/\n/g, ' ')
    .replace(/,/g, ' ')
    .split(/\s+/)
    .map(s => s.trim())
    .filter(Boolean);

  const ids = [];
  tokens.forEach(token => {
    if (/^[\w-]{20,}$/.test(token)) { ids.push(token); return; }

    let m = token.match(/[?&]id=([\w-]{20,})/);
    if (m && m[1]) { ids.push(m[1]); return; }

    m = token.match(/\/file\/d\/([\w-]{20,})/);
    if (m && m[1]) { ids.push(m[1]); return; }

    m = token.match(/uc\?export=download&(?:amp;)?id=([\w-]{20,})/);
    if (m && m[1]) { ids.push(m[1]); return; }
  });

  return Array.from(new Set(ids));
}

function normalizeTaxCode_(v) {
  if (v === null || v === undefined) return '';
  let s = String(v).trim();
  if (!s) return '';

  s = s.replace(/\s+/g, '');
  s = s.replace(/\.0+$/, '');
  s = s.toUpperCase();

  return s;
}

function normText_(v) {
  return String(v || '').trim();
}

function safe_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return toDisplayDate_(v, Session.getScriptTimeZone());
  }
  return String(v).trim();
}

function asDate_(value, fallback) {
  if (Object.prototype.toString.call(value) === '[object Date]') return value;
  const d = new Date(value);
  if (!isNaN(d.getTime())) return d;
  return fallback;
}

function toDisplayDate_(value, tz) {
  try {
    if (Object.prototype.toString.call(value) === '[object Date]') {
      return Utilities.formatDate(value, tz || Session.getScriptTimeZone(), 'dd/MM/yyyy');
    }
    return String(value);
  } catch (_) {
    return String(value);
  }
}

function sanitizeFileName_(name) {
  return String(name || '').trim().replace(/[\\/:*?"<>|]/g, '_');
}

function sanitizeFolderName_(name) {
  return String(name || '').trim().replace(/[\\/:*?"<>|]/g, '_');
}
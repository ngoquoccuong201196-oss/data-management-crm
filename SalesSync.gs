/**
 * ==========================================
 * SALES SYNC - SAFE VERSION (FINAL)
 * ==========================================
 * Rules:
 * - Read raw from SALE WEEKLY INPUT
 * - Build clean data to SALE CLEAN
 * - Lookup CUSTOMER_ID from CUSTOMER
 * - Create minimal customer only when truly not found
 * - DO NOT update PRIMARY_CONTACT / PRIMARY_EMAIL
 * - DO NOT push to IMPORT_CONTACT_QUEUE
 * - DO NOT overwrite customer contact data from Sales form
 * - PRICE_VND      = PRICE VND
 * - LINE_AMOUNT_VND = AMOUNT VND
 * - AMOUNT_KRW     = AMOUNT KRW
 * - AMOUNT_USD     = AMOUNT USD
 */

const SALES_CFG = {
  RAW_SHEET: 'SALE WEEKLY INPUT',
  CLEAN_SHEET: 'SALE CLEAN',

  PROP_SALE_SEQ_KEY: 'SALE_SEQ_2026',
  SALE_ID_PREFIX: 'SAL-2026-',
  SALE_ID_PAD: 6,

  HEADERS: {
    TIMESTAMP: 'Dấu thời gian',
    EMAIL: 'Địa chỉ email',
    DAY: 'DAY',
    PIC: 'PIC',
    COMPANY_NAME: 'COMPANY NAME',
    COMPANY_TYPE: 'COMPANY TYPE',
    PROVINCE: 'PROVINCE',
    MODEL: 'MODEL',
    PRODUCT_NAME: 'PRODUCT NAME',
    SERIES: 'SERIES',
    QUANTITY: 'QUANTITY',
    PRICE_VND: 'PRICE VND',
    AMOUNT_VND: 'AMOUNT VND',
    AMOUNT_KRW: 'AMOUNT KRW',
    AMOUNT_USD: 'AMOUNT USD',
    MACHINE_TYPE: 'MACHINE TYPE / USE PURPOSE',
    STOCK_LOCATION: 'STOCK LOCATION',
    DEPARTMENT: 'DEPARTMENT',
    STATUS: 'STATUS',
    TAX_CODE: 'TAX CODE'
  },

  CLEAN_HEADERS: [
    'RAW_ROW_NO',
    'FORM_TIMESTAMP',
    'FORM_EMAIL',
    'SALE_DAY',
    'PIC',
    'COMPANY_NAME',
    'COMPANY_TYPE',
    'PROVINCE',
    'TAX_CODE',
    'CUSTOMER_ID',
    'MODEL',
    'PRODUCT_NAME',
    'SERIES',
    'QUANTITY',
    'PRICE_VND',
    'LINE_AMOUNT_VND',
    'AMOUNT_KRW',
    'AMOUNT_USD',
    'MACHINE_TYPE / USE PURPOSE',
    'STOCK_LOCATION',
    'DEPARTMENT',
    'STATUS',
    'SALE_ID',
    'CRM_SYNC_STATUS',
    'CREATED_AT',
    'UPDATED_AT',
    'CREATED_BY'
  ]
};

/**
 * Public setup function
 */
function setupSalesSync() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SALES_CFG.CLEAN_SHEET);
  if (!sh) sh = ss.insertSheet(SALES_CFG.CLEAN_SHEET);

  sh.clearContents();
  sh.getRange(1, 1, 1, SALES_CFG.CLEAN_HEADERS.length).setValues([SALES_CFG.CLEAN_HEADERS]);
  sh.setFrozenRows(1);

  ensureSaleCleanTaxCodeColumnIsText_();
}

/**
 * Main sync
 */
function syncSalesRawToClean() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const ss = SpreadsheetApp.getActive();
    const rawSh = ss.getSheetByName(SALES_CFG.RAW_SHEET);
    const cleanSh = ensureSaleCleanShape_();
    const customerSh = ss.getSheetByName(CFG.CUSTOMER_SHEET);

    if (!rawSh) throw new Error(`Missing sheet: ${SALES_CFG.RAW_SHEET}`);
      if (!customerSh) throw new Error(`Missing sheet: ${CFG.CUSTOMER_SHEET}`);

    ensureCustomerTaxCodeColumnIsText_();
    ensureSaleCleanTaxCodeColumnIsText_();

    const rawDisplay = rawSh.getDataRange().getDisplayValues();
    if (rawDisplay.length < 2) return;

    const headers = rawDisplay[0].map(h => safeStr_(h));

    const iTimestamp = headers.indexOf(SALES_CFG.HEADERS.TIMESTAMP);
    const iEmail = headers.indexOf(SALES_CFG.HEADERS.EMAIL);
    const iDay = headers.indexOf(SALES_CFG.HEADERS.DAY);
    const iPic = headers.indexOf(SALES_CFG.HEADERS.PIC);
    const iCompany = headers.indexOf(SALES_CFG.HEADERS.COMPANY_NAME);
    const iType = headers.indexOf(SALES_CFG.HEADERS.COMPANY_TYPE);
    const iProvince = headers.indexOf(SALES_CFG.HEADERS.PROVINCE);
    const iModel = headers.indexOf(SALES_CFG.HEADERS.MODEL);
    const iProduct = headers.indexOf(SALES_CFG.HEADERS.PRODUCT_NAME);
    const iSeries = headers.indexOf(SALES_CFG.HEADERS.SERIES);
    const iQty = headers.indexOf(SALES_CFG.HEADERS.QUANTITY);
    const iPrice = headers.indexOf(SALES_CFG.HEADERS.PRICE_VND);
    const iAmountVnd = headers.indexOf(SALES_CFG.HEADERS.AMOUNT_VND);
    const iAmountKrw = headers.indexOf(SALES_CFG.HEADERS.AMOUNT_KRW);
    const iAmountUsd = headers.indexOf(SALES_CFG.HEADERS.AMOUNT_USD);
    const iMachine = headers.indexOf(SALES_CFG.HEADERS.MACHINE_TYPE);
    const iStock = headers.indexOf(SALES_CFG.HEADERS.STOCK_LOCATION);
    const iDept = headers.indexOf(SALES_CFG.HEADERS.DEPARTMENT);
    const iStatus = headers.indexOf(SALES_CFG.HEADERS.STATUS);
    const iTax = headers.indexOf(SALES_CFG.HEADERS.TAX_CODE);

    if (iCompany < 0) throw new Error(`Cannot find header: ${SALES_CFG.HEADERS.COMPANY_NAME}`);
    if (iTax < 0) throw new Error(`Cannot find header: ${SALES_CFG.HEADERS.TAX_CODE}`);

    const syncedRawRows = loadSaleCleanRawRowSet_();
    const idx = loadCustomerIndexForSales_(customerSh);
    getOrInitSeq_(idx.maxSeq);

    const out = [];
    const newCustomerRows = [];

    for (let r = 2; r <= rawDisplay.length; r++) {
      if (syncedRawRows.has(String(r))) continue;

      const row = rawDisplay[r - 1];
      const companyName = safeStr_(row[iCompany]);
      if (!norm_(companyName)) continue;

      const rawTax = iTax >= 0 ? safeStr_(row[iTax]) : '';
      const taxExact = canonicalTaxCodeExact_(rawTax);
      const taxLoose = canonicalTaxCodeLoose_(rawTax);
      const companyType = iType >= 0 ? safeStr_(row[iType]) : '';
      const province = iProvince >= 0 ? safeStr_(row[iProvince]) : '';
      const formEmail = iEmail >= 0 ? safeStr_(row[iEmail]) : '';
      const pic = iPic >= 0 ? safeStr_(row[iPic]) : '';

      const companyLocKey = companyLocKeyFromSales_(companyName, province);

      let customerId = '';
      let customerRowIndex = -1;

      // 1) Exact TAX
      if (taxExact && idx.byTaxExact.has(taxExact)) {
        const hit = idx.byTaxExact.get(taxExact);
        customerId = hit.customerId;
        customerRowIndex = hit.rowIndex;
      }
      // 2) Loose TAX - only when unique
      else if (taxLoose && idx.byTaxLoose.has(taxLoose) && idx.byTaxLoose.get(taxLoose).length === 1) {
        const hit = idx.byTaxLoose.get(taxLoose)[0];
        customerId = hit.customerId;
        customerRowIndex = hit.rowIndex;
      }
      // 3) Company + Location
      else if (companyLocKey && idx.byCompanyLoc.has(companyLocKey)) {
        const hit = idx.byCompanyLoc.get(companyLocKey);
        customerId = hit.customerId;
        customerRowIndex = hit.rowIndex;
      }

      // 4) Create new minimal customer only when truly not found
      if (!customerId) {
        customerId = formatCustomerId_(nextSeq_());

        const newRow = buildMinimalCustomerRow_(customerId, {
          COMPANY_NAME: companyName,
          TAX_CODE: taxExact,
          COMPANY_TYPE: companyType,
          LOCATION: province,
          STATUS: 'NEW CUSTOMER',
          CREATED_BY: pic || formEmail,
          SOURCE: 'SALES_FORM_2026'
        });

        newCustomerRows.push(newRow);

        const pendingRowIndex = getLastCustomerDataRow_(customerSh) + newCustomerRows.length;

        if (taxExact) idx.byTaxExact.set(taxExact, { customerId, rowIndex: pendingRowIndex });

        if (taxLoose) {
          const arr = idx.byTaxLoose.get(taxLoose) || [];
          arr.push({ customerId, rowIndex: pendingRowIndex });
          idx.byTaxLoose.set(taxLoose, arr);
        }

        if (companyLocKey) {
          idx.byCompanyLoc.set(companyLocKey, { customerId, rowIndex: pendingRowIndex });
        }
      } else {
        // Existing customer:
        // only fill TAX_CODE if blank, update LAST_UPDATED only
        safeUpdateExistingCustomerForSales_(customerSh, customerRowIndex, {
          TAX_CODE: taxExact,
          LAST_UPDATED: new Date()
        });
      }

      const qty = parseLocaleNumber_(iQty >= 0 ? row[iQty] : '');
      const priceVnd = parseLocaleNumber_(iPrice >= 0 ? row[iPrice] : '');
      const amountVnd = parseLocaleNumber_(iAmountVnd >= 0 ? row[iAmountVnd] : '');
      const amountKrw = parseLocaleNumber_(iAmountKrw >= 0 ? row[iAmountKrw] : '');
      const amountUsd = parseLocaleNumber_(iAmountUsd >= 0 ? row[iAmountUsd] : '');
      const saleId = nextSaleId_();

      out.push([
        r,
        iTimestamp >= 0 ? row[iTimestamp] : '',
        formEmail,
        iDay >= 0 ? row[iDay] : '',
        pic,
        companyName,
        companyType,
        province,
        taxExact,
        customerId,
        iModel >= 0 ? row[iModel] : '',
        iProduct >= 0 ? row[iProduct] : '',
        iSeries >= 0 ? row[iSeries] : '',
        qty,
        priceVnd,
        amountVnd,
        amountKrw,
        amountUsd,
        iMachine >= 0 ? row[iMachine] : '',
        iStock >= 0 ? row[iStock] : '',
        iDept >= 0 ? row[iDept] : '',
        iStatus >= 0 ? row[iStatus] : '',
        saleId,
        'SYNCED',
        new Date(),
        new Date(),
        formEmail
      ]);
    }

    if (newCustomerRows.length) {
      const start = getLastCustomerDataRow_(customerSh) + 1;
      customerSh.getRange(start, 1, newCustomerRows.length, newCustomerRows[0].length).setValues(newCustomerRows);

      const customerHeaders = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
      const iTaxCol = customerHeaders.indexOf('TAX_CODE');
      if (iTaxCol >= 0) {
        customerSh.getRange(start, iTaxCol + 1, newCustomerRows.length, 1).setNumberFormat('@');
      }
    }

    if (out.length) {
      const start = getLastDataRowByColumn_(cleanSh, 1) + 1;
      cleanSh.getRange(start, 1, out.length, out[0].length).setValues(out);
      cleanSh.getRange(start, 9, out.length, 1).setNumberFormat('@');
    }

  } finally {
    lock.releaseLock();
  }
}

/**
 * Build customer indexes specialized for Sales
 * Ignore invalid rows without CUSTOMER_ID
 */
function loadCustomerIndexForSales_(customerSh) {
  const lastRow = customerSh.getLastRow();
  const lastCol = customerSh.getLastColumn();

  if (lastRow < 2) {
    return {
      byTaxExact: new Map(),
      byTaxLoose: new Map(),
      byCompanyLoc: new Map(),
      maxSeq: 0
    };
  }

  const values = customerSh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = values[0].map(h => safeStr_(h));

  const iId = headers.indexOf('CUSTOMER_ID');
  const iCompany = headers.indexOf('COMPANY_NAME');
  const iTax = headers.indexOf('TAX_CODE');
  const iLoc = headers.indexOf('LOCATION');

  const byTaxExact = new Map();
  const byTaxLoose = new Map();
  const byCompanyLoc = new Map();
  let maxSeq = 0;

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const customerId = iId >= 0 ? safeStr_(row[iId]) : '';
    if (!customerId) continue;

    maxSeq = Math.max(maxSeq, parseSeqFromCustomerId_(customerId));

    const company = iCompany >= 0 ? safeStr_(row[iCompany]) : '';
    const tax = iTax >= 0 ? safeStr_(row[iTax]) : '';
    const loc = iLoc >= 0 ? safeStr_(row[iLoc]) : '';

    const taxExact = canonicalTaxCodeExact_(tax);
    const taxLoose = canonicalTaxCodeLoose_(tax);
    const companyLocKey = companyLocKeyFromSales_(company, loc);

    if (taxExact && !byTaxExact.has(taxExact)) {
      byTaxExact.set(taxExact, { customerId, rowIndex: r + 1 });
    }

    if (taxLoose) {
      const arr = byTaxLoose.get(taxLoose) || [];
      arr.push({ customerId, rowIndex: r + 1 });
      byTaxLoose.set(taxLoose, arr);
    }

    if (companyLocKey && !byCompanyLoc.has(companyLocKey)) {
      byCompanyLoc.set(companyLocKey, { customerId, rowIndex: r + 1 });
    }
  }

  return { byTaxExact, byTaxLoose, byCompanyLoc, maxSeq };
}

/**
 * Build minimal new customer row from Sales only
 * CUSTOMER.STATUS:
 * - New from Sales = NEW CUSTOMER
 * Existing customer is NOT overwritten here
 */
function buildMinimalCustomerRow_(customerId, rec) {
  return [
    customerId,
    rec.COMPANY_NAME || '',
    rec.TAX_CODE || '',
    rec.COMPANY_TYPE || '',
    rec.LOCATION || '',
    rec.STATUS || 'NEW CUSTOMER',
    rec.CREATED_BY || '',
    '', // PRIMARY_CONTACT
    '', // PRIMARY_POSITION
    '', // PRIMARY_EMAIL
    rec.SOURCE || 'SALES_FORM_2026',
    new Date()
  ];
}

/**
 * Safe update on existing customer from Sales
 * - only if row has CUSTOMER_ID
 * - DO NOT touch STATUS
 * - DO NOT touch PRIMARY_*
 * - DO NOT touch CREATED_BY
 * - only fill blank TAX_CODE
 * - update LAST_UPDATED only
 */
function safeUpdateExistingCustomerForSales_(customerSh, rowIndex, rec) {
  if (rowIndex < 2) return false;

  const headers = customerSh
    .getRange(1, 1, 1, customerSh.getLastColumn())
    .getDisplayValues()[0]
    .map(safeStr_);

  const iId = headers.indexOf('CUSTOMER_ID');
  const iTax = headers.indexOf('TAX_CODE');
  const iUpd = headers.indexOf('LAST_UPDATED');

  const row = customerSh
    .getRange(rowIndex, 1, 1, headers.length)
    .getDisplayValues()[0];

  const currentCustomerId = iId >= 0 ? safeStr_(row[iId]) : '';
  if (!currentCustomerId) return false;

  const curTax = iTax >= 0 ? canonicalTaxCodeExact_(row[iTax]) : '';
  const newTax = canonicalTaxCodeExact_(rec.TAX_CODE);

  if (iTax >= 0 && !curTax && newTax) {
    customerSh.getRange(rowIndex, iTax + 1).setValue(newTax);
    customerSh.getRange(rowIndex, iTax + 1).setNumberFormat('@');
  }

  if (iUpd >= 0) {
    customerSh.getRange(rowIndex, iUpd + 1).setValue(new Date());
  }

  return true;
}

/**
 * Find last valid customer data row based on CUSTOMER_ID, not getLastRow()
 * Helps avoid row-rác / row trống
 */
function getLastCustomerDataRow_(customerSh) {
  const headers = customerSh
    .getRange(1, 1, 1, customerSh.getLastColumn())
    .getDisplayValues()[0]
    .map(safeStr_);

  const iId = headers.indexOf('CUSTOMER_ID');
  if (iId < 0) return 1;

  const lastRow = customerSh.getLastRow();
  if (lastRow < 2) return 1;

  const ids = customerSh
    .getRange(2, iId + 1, lastRow - 1, 1)
    .getDisplayValues()
    .flat();

  for (let i = ids.length - 1; i >= 0; i--) {
    if (safeStr_(ids[i])) return i + 2;
  }
  return 1;
}

/**
 * TAX exact key:
 * - preserve leading zero
 * - trim spaces
 * - remove .0 suffix
 * - keep letters / hyphen for internal tax-like codes
 */
function canonicalTaxCodeExact_(value) {
  let s = safeStr_(value);
  if (!s) return '';

  s = s.replace(/\s+/g, '');
  s = s.replace(/\.0+$/, '');
  s = s.toUpperCase();

  return s;
}

/**
 * TAX loose key:
 * - digits only
 * - remove leading zero
 * - fallback only
 */
function canonicalTaxCodeLoose_(value) {
  let s = canonicalTaxCodeExact_(value);
  if (!s) return '';

  const digits = s.replace(/\D/g, '');
  if (!digits) return '';

  return digits.replace(/^0+/, '');
}

function companyLocKeyFromSales_(companyName, location) {
  const c = norm_(companyName);
  const l = norm_(location);
  if (c && l) return `CP|${c}|${l}`;
  return c ? `C|${c}` : '';
}

function ensureCustomerTaxCodeColumnIsText_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.CUSTOMER_SHEET);
  if (!sh || sh.getLastRow() < 1) return;

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
  const iTax = headers.indexOf('TAX_CODE');
  if (iTax < 0) return;

  if (sh.getMaxRows() > 1) {
    sh.getRange(2, iTax + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
  }
}

function ensureSaleCleanTaxCodeColumnIsText_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SALES_CFG.CLEAN_SHEET);
  if (!sh || sh.getLastRow() < 1) return;

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
  const iTax = headers.indexOf('TAX_CODE');
  if (iTax < 0) return;

  if (sh.getMaxRows() > 1) {
    sh.getRange(2, iTax + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
  }
}

function loadSaleCleanRawRowSet_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SALES_CFG.CLEAN_SHEET);
  if (!sh || sh.getLastRow() < 2) return new Set();

  const lastDataRow = getLastDataRowByColumn_(sh, 1);
  if (lastDataRow < 2) return new Set();

  const vals = sh.getRange(2, 1, lastDataRow - 1, 1).getDisplayValues().flat();
  return new Set(vals.map(v => safeStr_(v)).filter(Boolean));
}

function getLastDataRowByColumn_(sh, colIndex) {
  if (!sh) return 1;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return 1;

  const vals = sh.getRange(2, colIndex, lastRow - 1, 1).getDisplayValues().flat();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (safeStr_(vals[i])) return i + 2;
  }
  return 1;
}

function compactSaleCleanTrailingRows_() {
  const sh = ensureSaleCleanShape_();
  const maxRows = sh.getMaxRows();
  const lastDataRow = getLastDataRowByColumn_(sh, 1); // col A = RAW_ROW_NO

  if (maxRows > lastDataRow) {
    const deleteCount = maxRows - lastDataRow;
    if (deleteCount > 0) {
      sh.deleteRows(lastDataRow + 1, deleteCount);
    }
  }
}

function repairSaleCleanAndRefresh360() {
  compactSaleCleanTrailingRows_();
  REFRESH_CUSTOMER_360();
}

function nextSaleId_() {
  const props = PropertiesService.getDocumentProperties();
  let seq = Number(props.getProperty(SALES_CFG.PROP_SALE_SEQ_KEY) || '0');
  seq += 1;
  props.setProperty(SALES_CFG.PROP_SALE_SEQ_KEY, String(seq));
  return `${SALES_CFG.SALE_ID_PREFIX}${String(seq).padStart(SALES_CFG.SALE_ID_PAD, '0')}`;
}

/**
 * Parse locale number safely.
 *
 * Supports VN / EU style:
 * - "." = thousand separator
 * - "," = decimal separator
 *
 * Examples:
 * - "1.698.000 đ" -> 1698000
 * - "50.940.000 đ" -> 50940000
 * - "2.681.053" -> 2681053
 * - "2.037,60" -> 2037.60
 * - "100,5" -> 100.5
 * - "1.000,979" -> 1000.979
 *
 * Also tolerates mixed input by applying:
 * 1) strip currency/text/spaces
 * 2) if both "." and "," exist => "." thousands, "," decimals
 * 3) if only "," exists => decimal comma
 * 4) if only "." exists:
 *    - if final group has exactly 3 digits, treat all dots as thousand separators
 *    - otherwise treat last dot as decimal separator
 */
function parseLocaleNumber_(value) {
  if (value === null || value === undefined) return 0;

  let s = String(value).trim();
  if (!s) return 0;

  // remove spaces and currency letters/symbols but keep digits, dot, comma, minus
  s = s.replace(/\s+/g, '');
  s = s.replace(/[^\d.,\-]/g, '');

  if (!s || s === '-' || s === ',' || s === '.') return 0;

  const hasDot = s.includes('.');
  const hasComma = s.includes(',');

  // Both dot and comma => VN/EU style
  if (hasDot && hasComma) {
    s = s.replace(/\./g, ''); // remove thousands dots
    s = s.replace(/,/g, '.'); // decimal comma -> dot
    const n = Number(s);
    return isNaN(n) ? 0 : n;
  }

  // Only comma => decimal comma
  if (!hasDot && hasComma) {
    s = s.replace(/,/g, '.');
    const n = Number(s);
    return isNaN(n) ? 0 : n;
  }

  // Only dot => need heuristics
  if (hasDot && !hasComma) {
    const parts = s.split('.');

    if (parts.length > 1) {
      const last = parts[parts.length - 1];

      // If trailing group is exactly 3 digits => dot is thousand separator
      if (/^\d{3}$/.test(last)) {
        s = parts.join('');
        const n = Number(s);
        return isNaN(n) ? 0 : n;
      }

      // Otherwise treat last dot as decimal separator
      const intPart = parts.slice(0, -1).join('');
      const decPart = last;
      s = `${intPart}.${decPart}`;
      const n = Number(s);
      return isNaN(n) ? 0 : n;
    }
  }

  const n = Number(s);
  return isNaN(n) ? 0 : n;
}
//manual trigger
function onSaleFormSubmit(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;

  try {
    // Case 1: chạy từ trigger Form submit
    if (e && e.range) {
      const sh = e.range.getSheet();
      if (!sh) return;

      // Chỉ xử lý đúng sheet raw sales
      if (sh.getName() !== SALES_CFG.RAW_SHEET) return;

      const rowNo = e.range.getRow();
      if (rowNo < 2) return;

      syncOneSaleRowToClean_(rowNo);
      return;
    }

    // Case 2: chạy manual từ Apps Script
    syncSalesRawToClean();

  } catch (err) {
    console.error('onSaleFormSubmit error:', err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}
//Auto trigger
function installSalesSubmitTrigger() {
  const ss = SpreadsheetApp.getActive();
  const triggers = ScriptApp.getProjectTriggers();

  const existed = triggers.some(t =>
    t.getHandlerFunction() === 'onSaleFormSubmit' &&
    t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT
  );

  if (existed) return;

  ScriptApp.newTrigger('onSaleFormSubmit')
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();
}

function rebuildSaleCleanFromRaw() {
  const cleanSh = ensureSaleCleanShape_();

  // giữ header, xóa data
  if (cleanSh.getLastRow() > 1) {
    cleanSh.getRange(2, 1, cleanSh.getLastRow() - 1, cleanSh.getLastColumn()).clearContent();
  }

  compactSaleCleanTrailingRows_();
  syncSalesRawToClean();
}

///19032026
function ensureSaleCleanShape_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SALES_CFG.CLEAN_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SALES_CFG.CLEAN_SHEET);
  }

  const requiredCols = SALES_CFG.CLEAN_HEADERS.length;
  if (sh.getMaxColumns() < requiredCols) {
    sh.insertColumnsAfter(sh.getMaxColumns(), requiredCols - sh.getMaxColumns());
  }

  const currentHeaders = sh.getRange(1, 1, 1, requiredCols).getDisplayValues()[0].map(safeStr_);
  const mismatch = SALES_CFG.CLEAN_HEADERS.some((h, i) => currentHeaders[i] !== h);
  if (mismatch) {
    sh.clearContents();
    sh.getRange(1, 1, 1, requiredCols).setValues([SALES_CFG.CLEAN_HEADERS]);
    sh.setFrozenRows(1);
  }

  ensureSaleCleanTaxCodeColumnIsText_();
  return sh;
}

function syncOneSaleRowToClean_(rowNo) {
  const ss = SpreadsheetApp.getActive();
  const rawSh = ss.getSheetByName(SALES_CFG.RAW_SHEET);
  const cleanSh = ensureSaleCleanShape_();
  const customerSh = ss.getSheetByName(CFG.CUSTOMER_SHEET);

  if (!rawSh) throw new Error(`Missing sheet: ${SALES_CFG.RAW_SHEET}`);
  if (!customerSh) throw new Error(`Missing sheet: ${CFG.CUSTOMER_SHEET}`);
  if (rowNo < 2 || rowNo > rawSh.getLastRow()) return;

  ensureCustomerTaxCodeColumnIsText_();
  ensureSaleCleanTaxCodeColumnIsText_();

  // Nếu row này đã sync thì bỏ qua
  if (isSaleRawRowSynced_(rowNo)) return;

  const headers = rawSh.getRange(1, 1, 1, rawSh.getLastColumn()).getDisplayValues()[0].map(h => safeStr_(h));
  const row = rawSh.getRange(rowNo, 1, 1, rawSh.getLastColumn()).getDisplayValues()[0];

  const iTimestamp = headers.indexOf(SALES_CFG.HEADERS.TIMESTAMP);
  const iEmail = headers.indexOf(SALES_CFG.HEADERS.EMAIL);
  const iDay = headers.indexOf(SALES_CFG.HEADERS.DAY);
  const iPic = headers.indexOf(SALES_CFG.HEADERS.PIC);
  const iCompany = headers.indexOf(SALES_CFG.HEADERS.COMPANY_NAME);
  const iType = headers.indexOf(SALES_CFG.HEADERS.COMPANY_TYPE);
  const iProvince = headers.indexOf(SALES_CFG.HEADERS.PROVINCE);
  const iModel = headers.indexOf(SALES_CFG.HEADERS.MODEL);
  const iProduct = headers.indexOf(SALES_CFG.HEADERS.PRODUCT_NAME);
  const iSeries = headers.indexOf(SALES_CFG.HEADERS.SERIES);
  const iQty = headers.indexOf(SALES_CFG.HEADERS.QUANTITY);
  const iPrice = headers.indexOf(SALES_CFG.HEADERS.PRICE_VND);
  const iAmountVnd = headers.indexOf(SALES_CFG.HEADERS.AMOUNT_VND);
  const iAmountKrw = headers.indexOf(SALES_CFG.HEADERS.AMOUNT_KRW);
  const iAmountUsd = headers.indexOf(SALES_CFG.HEADERS.AMOUNT_USD);
  const iMachine = headers.indexOf(SALES_CFG.HEADERS.MACHINE_TYPE);
  const iStock = headers.indexOf(SALES_CFG.HEADERS.STOCK_LOCATION);
  const iDept = headers.indexOf(SALES_CFG.HEADERS.DEPARTMENT);
  const iStatus = headers.indexOf(SALES_CFG.HEADERS.STATUS);
  const iTax = headers.indexOf(SALES_CFG.HEADERS.TAX_CODE);

  const companyName = iCompany >= 0 ? safeStr_(row[iCompany]) : '';
  if (!norm_(companyName)) return;

  const rawTax = iTax >= 0 ? safeStr_(row[iTax]) : '';
  const taxExact = canonicalTaxCodeExact_(rawTax);
  const taxLoose = canonicalTaxCodeLoose_(rawTax);
  const companyType = iType >= 0 ? safeStr_(row[iType]) : '';
  const province = iProvince >= 0 ? safeStr_(row[iProvince]) : '';
  const formEmail = iEmail >= 0 ? safeStr_(row[iEmail]) : '';
  const pic = iPic >= 0 ? safeStr_(row[iPic]) : '';

  const companyLocKey = companyLocKeyFromSales_(companyName, province);
  const idx = loadCustomerIndexForSales_(customerSh);
  getOrInitSeq_(idx.maxSeq);

  let customerId = '';
  let customerRowIndex = -1;

  if (taxExact && idx.byTaxExact.has(taxExact)) {
    const hit = idx.byTaxExact.get(taxExact);
    customerId = hit.customerId;
    customerRowIndex = hit.rowIndex;
  } else if (taxLoose && idx.byTaxLoose.has(taxLoose) && idx.byTaxLoose.get(taxLoose).length === 1) {
    const hit = idx.byTaxLoose.get(taxLoose)[0];
    customerId = hit.customerId;
    customerRowIndex = hit.rowIndex;
  } else if (companyLocKey && idx.byCompanyLoc.has(companyLocKey)) {
    const hit = idx.byCompanyLoc.get(companyLocKey);
    customerId = hit.customerId;
    customerRowIndex = hit.rowIndex;
  }

  if (!customerId) {
    customerId = formatCustomerId_(nextSeq_());

    const newRow = buildMinimalCustomerRow_(customerId, {
      COMPANY_NAME: companyName,
      TAX_CODE: taxExact,
      COMPANY_TYPE: companyType,
      LOCATION: province,
      STATUS: 'NEW CUSTOMER',
      CREATED_BY: pic || formEmail,
      SOURCE: 'SALES_FORM_2026'
    });

    const start = getLastCustomerDataRow_(customerSh) + 1;
    customerSh.getRange(start, 1, 1, newRow.length).setValues([newRow]);

    const customerHeaders = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
    const iTaxCol = customerHeaders.indexOf('TAX_CODE');
    if (iTaxCol >= 0) {
      customerSh.getRange(start, iTaxCol + 1).setNumberFormat('@');
    }
  } else {
    safeUpdateExistingCustomerForSales_(customerSh, customerRowIndex, {
      TAX_CODE: taxExact,
      LAST_UPDATED: new Date()
    });
  }

  const qty = parseLocaleNumber_(iQty >= 0 ? row[iQty] : '');
  const priceVnd = parseLocaleNumber_(iPrice >= 0 ? row[iPrice] : '');
  const amountVnd = parseLocaleNumber_(iAmountVnd >= 0 ? row[iAmountVnd] : '');
  const amountKrw = parseLocaleNumber_(iAmountKrw >= 0 ? row[iAmountKrw] : '');
  const amountUsd = parseLocaleNumber_(iAmountUsd >= 0 ? row[iAmountUsd] : '');
  const saleId = nextSaleId_();

  const outRow = [[
    rowNo,
    iTimestamp >= 0 ? row[iTimestamp] : '',
    formEmail,
    iDay >= 0 ? row[iDay] : '',
    pic,
    companyName,
    companyType,
    province,
    taxExact,
    customerId,
    iModel >= 0 ? row[iModel] : '',
    iProduct >= 0 ? row[iProduct] : '',
    iSeries >= 0 ? row[iSeries] : '',
    qty,
    priceVnd,
    amountVnd,
    amountKrw,
    amountUsd,
    iMachine >= 0 ? row[iMachine] : '',
    iStock >= 0 ? row[iStock] : '',
    iDept >= 0 ? row[iDept] : '',
    iStatus >= 0 ? row[iStatus] : '',
    saleId,
    'SYNCED',
    new Date(),
    new Date(),
    formEmail
  ]];

  const start = getLastDataRowByColumn_(cleanSh, 1) + 1;
  cleanSh.getRange(start, 1, 1, outRow[0].length).setValues(outRow);
  cleanSh.getRange(start, 9).setNumberFormat('@');
}

//helper
function isSaleRawRowSynced_(rowNo) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SALES_CFG.CLEAN_SHEET);
  if (!sh || sh.getLastRow() < 2) return false;

  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat();
  return vals.includes(String(rowNo));
}
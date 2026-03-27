function ON_FORM_SUBMIT_INCREMENTAL(e) {
  const sh = e && e.range ? e.range.getSheet() : null;
  if (!sh) return;

  if (sh.getName() !== CFG.MEETING_RESPONSE_SHEET) return;

  const rowNum = e.range.getRow();
  if (rowNum < 2) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;

  try {
    ensureTaxCodeColumnIsText_();
    ensureCustomerTaxCodeColumnIsText_();

    const srcSh = sh;
    const lastCol = srcSh.getLastColumn();
    const headers = srcSh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => (h ?? '').toString().trim());

    const iTax = findHeaderIndex_(headers, [CFG.HEADERS.TAX_CODE], ['tax_code', 'tax code', 'mã số thuế', 'mst']);
    const iCompany = findHeaderIndex_(headers, [CFG.HEADERS.COMPANY_NAME], ['company name', 'tên công ty']);
    const iType = findHeaderIndex_(headers, [CFG.HEADERS.COMPANY_TYPE], ['company type', 'loại công ty']);
    const iLoc = findHeaderIndex_(headers, [CFG.HEADERS.LOCATION], ['province', 'location', 'tỉnh', 'thành phố']);
    const iStatus = findHeaderIndex_(headers, [CFG.HEADERS.STATUS], ['customer type', 'status']);
    const iCreatedBy = findHeaderIndex_(headers, [CFG.HEADERS.CREATED_BY], ['pic', 'created by']);
    const iContact = findHeaderIndex_(headers, [CFG.HEADERS.CONTACT_NAME], ['p.i.c of customers', 'tên người mình gặp', 'contact']);
    const iPos = findHeaderIndex_(headers, [CFG.HEADERS.POSITION], ['custo. position', 'position', 'chức vụ']);
    const iEmailCus = findHeaderIndex_(headers, [CFG.HEADERS.EMAIL_CUSTOMER], ['email']);
    const iPhone = findHeaderIndex_(headers, [CFG.HEADERS.PHONE], ['cellphone', 'phone', 'mobile', 'sdt', 'điện thoại']);

    if (iCompany < 0) throw new Error(`Cannot find header: ${CFG.HEADERS.COMPANY_NAME}`);

    const row = srcSh.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];

    const rec = {
      RAW_ROW: rowNum,
      TAX_CODE: iTax >= 0 ? safeStr_(row[iTax]) : '',
      COMPANY_NAME: safeStr_(row[iCompany]),
      COMPANY_TYPE: iType >= 0 ? safeStr_(row[iType]) : '',
      LOCATION: iLoc >= 0 ? safeStr_(row[iLoc]) : '',
      STATUS: iStatus >= 0 ? safeStr_(row[iStatus]) : '',
      CREATED_BY: iCreatedBy >= 0 ? safeStr_(row[iCreatedBy]) : '',
      CONTACT_NAME: iContact >= 0 ? safeStr_(row[iContact]) : '',
      CONTACT_POSITION: iPos >= 0 ? safeStr_(row[iPos]) : '',
      CONTACT_EMAIL: iEmailCus >= 0 ? safeStr_(row[iEmailCus]) : '',
      CONTACT_PHONE: iPhone >= 0 ? safeStr_(row[iPhone]) : ''
    };

    if (!norm_(rec.COMPANY_NAME)) return;

    const customerSh = getOrCreateCustomerSheet_();
    const queueSh = getOrCreateContactQueueSheet_();

    const hit = resolveCustomerShared_(customerSh, {
      CUSTOMER_ID: '',
      TAX_CODE: rec.TAX_CODE,
      COMPANY_NAME: rec.COMPANY_NAME,
      COMPANY_TYPE: rec.COMPANY_TYPE,
      LOCATION: rec.LOCATION,
      STATUS: rec.STATUS,
      CREATED_BY: rec.CREATED_BY,
      CONTACT_NAME: rec.CONTACT_NAME,
      CONTACT_POSITION: rec.CONTACT_POSITION,
      CONTACT_EMAIL: rec.CONTACT_EMAIL
    });

    let customerId = '';
    let customerRowIndex = -1;

    if (!hit.found) {
      const created = createCustomerFromSharedResolver_(customerSh, {
        TAX_CODE: rec.TAX_CODE,
        COMPANY_NAME: rec.COMPANY_NAME,
        COMPANY_TYPE: rec.COMPANY_TYPE,
        LOCATION: rec.LOCATION,
        STATUS: rec.STATUS,
        CREATED_BY: rec.CREATED_BY,
        CONTACT_NAME: rec.CONTACT_NAME,
        CONTACT_POSITION: rec.CONTACT_POSITION,
        CONTACT_EMAIL: rec.CONTACT_EMAIL
      }, CFG.SOURCE_TAG);

      customerId = created.customerId;
      customerRowIndex = created.rowIndex;
    } else {
      customerId = hit.customerId;
      customerRowIndex = hit.rowIndex;

      safeUpdateExistingCustomerShared_(customerSh, customerRowIndex, {
        TAX_CODE: rec.TAX_CODE,
        COMPANY_NAME: rec.COMPANY_NAME,
        COMPANY_TYPE: rec.COMPANY_TYPE,
        LOCATION: rec.LOCATION,
        STATUS: rec.STATUS,
        CREATED_BY: rec.CREATED_BY
      });
    }

    if (norm_(rec.CONTACT_NAME)) {
      safeUpdatePrimaryContactOnCustomer_(customerSh, customerRowIndex, rec);
      appendContactQueueIfNotDuplicate_(queueSh, customerId, rec);
    }

    if (typeof PROCESS_CONTACT_QUEUE_TO_MASTER === 'function') {
      PROCESS_CONTACT_QUEUE_TO_MASTER();
    }
    if (typeof REFRESH_CUSTOMER_360 === 'function') {
      REFRESH_CUSTOMER_360();
    }
    if (typeof PM_syncPlanAfterMeetingSubmit_ === 'function') {
      PM_syncPlanAfterMeetingSubmit_(e);
    }

  } catch (err) {
    console.error('ON_FORM_SUBMIT_INCREMENTAL error:', err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/** incremental helpers (unchanged headers) */
function getOrCreateCustomerSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.CUSTOMER_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CFG.CUSTOMER_SHEET);
    sh.appendRow([
      "CUSTOMER_ID","COMPANY_NAME","TAX_CODE","COMPANY_TYPE","LOCATION","STATUS","CREATED_BY",
      "PRIMARY_CONTACT","PRIMARY_POSITION","PRIMARY_EMAIL","SOURCE","LAST_UPDATED"
    ]);
  }
  return sh;
}

function getOrCreateContactQueueSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.CONTACT_QUEUE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CFG.CONTACT_QUEUE_SHEET);
    sh.appendRow([
      "CONTACT_IMPORT_ID","CUSTOMER_ID","COMPANY_NAME","CONTACT_NAME","POSITION","EMAIL","PHONE",
      "SOURCE","RAW_REF_ROW","MODE","STATUS","CREATED_AT"
    ]);
  }
  return sh;
}

function loadCustomerIndexForIncremental_(customerSh) {
  const lastRow = customerSh.getLastRow();
  const lastCol = customerSh.getLastColumn();
  if (lastRow < 2) return { byTax: new Map(), byCompanyLoc: new Map(), maxSeq: 0 };

  const values = customerSh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = values[0].map(h => (h ?? "").toString().trim());

  const iId = headers.indexOf("CUSTOMER_ID");
  const iCompany = headers.indexOf("COMPANY_NAME");
  const iTax = headers.indexOf("TAX_CODE");
  const iLoc = headers.indexOf("LOCATION");

  const byTax = new Map();
  const byCompanyLoc = new Map();
  let maxSeq = 0;

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const customerId = safeStr_(row[iId]);
    if (!customerId) continue;

    maxSeq = Math.max(maxSeq, parseSeqFromCustomerId_(customerId));

    const company = safeStr_(row[iCompany]);
    const tax = canonicalTaxCode_(row[iTax]);
    const loc = safeStr_(row[iLoc]);

    const tKey = taxKey_(tax);
    if (tKey) byTax.set(tKey, { customerId, rowIndex: r + 1 });

    const clKey = (norm_(company) && norm_(loc)) ? `CP|${norm_(company)}|${norm_(loc)}` : `C|${norm_(company)}`;
    if (norm_(company)) byCompanyLoc.set(clKey, { customerId, rowIndex: r + 1 });
  }
  return { byTax, byCompanyLoc, maxSeq };
}

function appendNewCustomerRow_(customerSh, customerId, rec) {
  const now = new Date();
  const taxCode = canonicalTaxCode_(rec.TAX_CODE);

  customerSh.appendRow([
    customerId, rec.COMPANY_NAME, taxCode, rec.COMPANY_TYPE, rec.LOCATION, rec.STATUS, rec.CREATED_BY,
    rec.CONTACT_NAME || "", rec.CONTACT_POSITION || "", rec.CONTACT_EMAIL || "",
    CFG.SOURCE_TAG, now
  ]);

  const lastRow = customerSh.getLastRow();
  const headers = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(h => (h ?? "").toString().trim());
  const iTax = headers.indexOf("TAX_CODE");
  if (iTax >= 0) customerSh.getRange(lastRow, iTax + 1).setNumberFormat("@");
  return lastRow;
}

function updateExistingCustomerRow_(customerSh, rowIndex, rec) {
  if (rowIndex < 2) return;

  const headers = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(h => (h ?? "").toString().trim());
  const row = customerSh.getRange(rowIndex, 1, 1, headers.length).getDisplayValues()[0];
  const col = (name) => headers.indexOf(name);

  const iId = col("CUSTOMER_ID");
  const iTax = col("TAX_CODE");
  const iType = col("COMPANY_TYPE");
  const iLoc = col("LOCATION");
  const iStatus = col("STATUS");
  const iBy = col("CREATED_BY");
  const iUpd = col("LAST_UPDATED");

  const currentCustomerId = iId >= 0 ? safeStr_(row[iId]) : "";
  if (!currentCustomerId) return;

  const curTax = iTax >= 0 ? canonicalTaxCode_(row[iTax]) : "";
  const newTax = canonicalTaxCode_(rec.TAX_CODE);

  if (iTax >= 0 && !curTax && newTax) {
    customerSh.getRange(rowIndex, iTax + 1).setValue(newTax);
    customerSh.getRange(rowIndex, iTax + 1).setNumberFormat("@");
  }
  if (iType >= 0 && !norm_(row[iType]) && norm_(rec.COMPANY_TYPE)) customerSh.getRange(rowIndex, iType + 1).setValue(rec.COMPANY_TYPE);
  if (iLoc >= 0 && !norm_(row[iLoc]) && norm_(rec.LOCATION)) customerSh.getRange(rowIndex, iLoc + 1).setValue(rec.LOCATION);
  if (iStatus >= 0 && !norm_(row[iStatus]) && norm_(rec.STATUS)) customerSh.getRange(rowIndex, iStatus + 1).setValue(rec.STATUS);
  if (iBy >= 0 && !norm_(row[iBy]) && norm_(rec.CREATED_BY)) customerSh.getRange(rowIndex, iBy + 1).setValue(rec.CREATED_BY);
  if (iUpd >= 0) customerSh.getRange(rowIndex, iUpd + 1).setValue(new Date());
}

function updatePrimaryOnCustomerRow_(customerSh, rowIndex, rec) {
  const headers = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getValues()[0].map(h => (h ?? "").toString().trim());
  const row = customerSh.getRange(rowIndex, 1, 1, headers.length).getValues()[0];

  const iContact = headers.indexOf("PRIMARY_CONTACT");
  const iPos = headers.indexOf("PRIMARY_POSITION");
  const iEmail = headers.indexOf("PRIMARY_EMAIL");

  const curName = iContact >= 0 ? safeStr_(row[iContact]) : "";
  const curEmail = iEmail >= 0 ? safeStr_(row[iEmail]) : "";

  const newHasEmail = norm_(rec.CONTACT_EMAIL);
  const curHasEmail = norm_(curEmail);

  if (iContact >= 0 && !norm_(curName) && norm_(rec.CONTACT_NAME)) {
    row[iContact] = rec.CONTACT_NAME;
    if (iPos >= 0) row[iPos] = rec.CONTACT_POSITION;
    if (iEmail >= 0) row[iEmail] = rec.CONTACT_EMAIL;
    customerSh.getRange(rowIndex, 1, 1, headers.length).setValues([row]);
    return;
  }

  if (newHasEmail && !curHasEmail) {
    if (iContact >= 0 && norm_(rec.CONTACT_NAME)) row[iContact] = rec.CONTACT_NAME;
    if (iPos >= 0 && norm_(rec.CONTACT_POSITION)) row[iPos] = rec.CONTACT_POSITION;
    if (iEmail >= 0) row[iEmail] = rec.CONTACT_EMAIL;
    customerSh.getRange(rowIndex, 1, 1, headers.length).setValues([row]);
  }
}

/**
 * ✅ Update: write PHONE and dedupe includes phone
 */
function appendContactQueueIfNotDuplicate_(queueSh, customerId, rec) {
  const lastRow = queueSh.getLastRow();
  const start = Math.max(2, lastRow - 500);
  const num = lastRow >= 2 ? (lastRow - start + 1) : 0;

  let isDup = false;
  const keyNew = `${norm_(customerId)}|${norm_(rec.CONTACT_NAME)}|${norm_(rec.CONTACT_EMAIL)}|${norm_(rec.CONTACT_PHONE)}|${norm_(rec.CONTACT_POSITION)}`;

  if (num > 0) {
    const vals = queueSh.getRange(start, 1, num, queueSh.getLastColumn()).getValues();
    for (const r of vals) {
      // columns: [ID, CUSTOMER_ID, COMPANY, CONTACT, POSITION, EMAIL, PHONE, ...]
      const k = `${norm_(r[1])}|${norm_(r[3])}|${norm_(r[5])}|${norm_(r[6])}|${norm_(r[4])}`;
      if (k === keyNew) { isDup = true; break; }
    }
  }
  if (isDup) return;

  queueSh.appendRow([
    uuid_(),
    customerId,
    rec.COMPANY_NAME,
    rec.CONTACT_NAME,
    rec.CONTACT_POSITION,
    rec.CONTACT_EMAIL,
    rec.CONTACT_PHONE || "", // ✅ NEW
    CFG.SOURCE_TAG,
    rec.RAW_ROW,
    "KEEP",
    "NEW",
    new Date()
  ]);
}

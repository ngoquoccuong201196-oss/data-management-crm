/**
 * =========================
 * CONFIG
 * =========================
 */
const CFG = {
  MEETING_RESPONSE_SHEET: "MEETING RECORD",
  SOURCE_SHEET: "MEETING RECORD",
  CUSTOMER_SHEET: "CUSTOMER",
  CONTACT_QUEUE_SHEET: "IMPORT_CONTACT_QUEUE",

  YEAR: "2026",
  ID_PREFIX: "CUS-2026-",
  ID_PAD: 6,
  PROP_SEQ_KEY: "CUSTOMER_SEQ_2026",

  SOURCE_TAG: "MEETING_FORM_2026",

  // Headers (exact as you confirmed)
  HEADERS: {
    TAX_CODE: "TAX_CODE",
    COMPANY_NAME: "COMPANY NAME",
    COMPANY_TYPE: "COMPANY TYPE",
    LOCATION: "PROVINCE",
    STATUS: "CUSTOMER TYPE",
    CREATED_BY: "PIC",
    CONTACT_NAME: "P.I.C OF CUSTOMERS (Tên người mình gặp)",
    POSITION: "CUST. POSITION.",
    EMAIL_CUSTOMER: "EMAIL",
    PHONE: "CELLPHONE" // ✅ NEW
  }
};

/**
 * =========================
 * HELPERS
 * =========================
 */
function norm_(s) {
  return (s ?? "")
    .toString()
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function safeStr_(s) {
  return (s ?? "").toString().trim();
}

function uuid_() {
  return Utilities.getUuid();
}

function formatCustomerId_(seq) {
  return `${CFG.ID_PREFIX}${String(seq).padStart(CFG.ID_PAD, "0")}`;
}

function parseSeqFromCustomerId_(id) {
  const s = (id ?? "").toString().trim();
  const m = s.match(/^CUS-2026-(\d+)$/);
  return m ? Number(m[1]) : 0;
}

function getOrInitSeq_(minSeq) {
  const props = PropertiesService.getDocumentProperties();
  const cur = Number(props.getProperty(CFG.PROP_SEQ_KEY) || "0");
  if (minSeq > cur) props.setProperty(CFG.PROP_SEQ_KEY, String(minSeq));
  return Number(props.getProperty(CFG.PROP_SEQ_KEY) || "0");
}

function nextSeq_() {
  const props = PropertiesService.getDocumentProperties();
  let seq = Number(props.getProperty(CFG.PROP_SEQ_KEY) || "0");
  seq += 1;
  props.setProperty(CFG.PROP_SEQ_KEY, String(seq));
  return seq;
}

/**
 * Header finder: exact -> alias list -> contains
 */
function findHeaderIndex_(headers, candidates, containsPatterns) {
  for (const c of candidates) {
    const idx = headers.indexOf(c);
    if (idx >= 0) return idx;
  }
  const lowerHeaders = headers.map(h => (h ?? "").toString().toLowerCase());
  for (const p of containsPatterns) {
    const pl = p.toLowerCase();
    for (let i = 0; i < lowerHeaders.length; i++) {
      if (lowerHeaders[i].includes(pl)) return i;
    }
  }
  return -1;
}

/**
 * Secondary key for migration (when TAX_CODE newly backfilled):
 * company + location
 */
function companyLocKeyFrom_(o) {
  const company = norm_(o.COMPANY_NAME);
  const loc = norm_(o.LOCATION);
  if (company && loc) return `CP|${company}|${loc}`;
  return `C|${company}`;
}
/////////Hàm chuẩn tax_Code
function canonicalTaxCode_(value) {
  let s = (value ?? "").toString().trim();
  if (!s) return "";

  s = s.replace(/\s+/g, "");
  s = s.replace(/\.0+$/, "");
  s = s.toUpperCase();

  return s;
}

function canonicalTaxLoose_(value) {
  const s = canonicalTaxCode_(value);
  if (!s) return "";
  const digits = s.replace(/\D/g, "");
  if (!digits) return "";
  return digits.replace(/^0+/, "");
}

function ensureCustomerTaxCodeColumnIsText_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.CUSTOMER_SHEET);
  if (!sh || sh.getLastRow() < 1) return;

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
    .map(h => (h ?? "").toString().trim());

  const iTax = headers.indexOf("TAX_CODE");
  if (iTax < 0) return;

  sh.getRange(2, iTax + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat("@");
}
////////
function taxKey_(value) {
  const s = canonicalTaxCode_(value);
  return s ? `TAX|${s}` : "";
}
/**
 * ContactKey (dedupe within queue build)
 * ✅ Update: include PHONE when email missing
 */
function contactKeyFrom_(customerId, o) {
  const name = norm_(o.CONTACT_NAME);
  const email = norm_(o.CONTACT_EMAIL);
  const phone = norm_(o.CONTACT_PHONE);
  const pos = norm_(o.CONTACT_POSITION);

  if (name && email) return `CE|${customerId}|${name}|${email}`;
  if (name && phone) return `CPH|${customerId}|${name}|${phone}`;
  if (name && pos) return `CP|${customerId}|${name}|${pos}`;
  return `C|${customerId}|${name}`;
}

/**
 * =========================
 * SHEET ENSURE (rebuild only)
 * =========================
 */
function ensureCustomerSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.CUSTOMER_SHEET);
  if (!sh) sh = ss.insertSheet(CFG.CUSTOMER_SHEET);

  const headers = [
    "CUSTOMER_ID",
    "COMPANY_NAME",
    "TAX_CODE",
    "COMPANY_TYPE",
    "LOCATION",
    "STATUS",
    "CREATED_BY",
    "PRIMARY_CONTACT",
    "PRIMARY_POSITION",
    "PRIMARY_EMAIL",
    "SOURCE",
    "LAST_UPDATED"
  ];

  sh.clearContents();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}

function ensureContactQueueSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.CONTACT_QUEUE_SHEET);
  if (!sh) sh = ss.insertSheet(CFG.CONTACT_QUEUE_SHEET);

  const headers = [
    "CONTACT_IMPORT_ID",
    "CUSTOMER_ID",
    "COMPANY_NAME",
    "CONTACT_NAME",
    "POSITION",
    "EMAIL",
    "PHONE",
    "SOURCE",
    "RAW_REF_ROW",
    "MODE",
    "STATUS",
    "CREATED_AT"
  ];

  sh.clearContents();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}

/**
 * Load existing CUSTOMER sheet for ID stability.
 */
function loadExistingCustomerIndex_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.CUSTOMER_SHEET);
  if (!sh || sh.getLastRow() < 2) {
    return { byTax: new Map(), byCompanyLoc: new Map(), maxSeq: 0 };
  }

  const values = sh.getDataRange().getDisplayValues();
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
    const id = safeStr_(row[iId]);
    if (!id) continue;

    maxSeq = Math.max(maxSeq, parseSeqFromCustomerId_(id));

    const company = safeStr_(row[iCompany]);
    const tax = canonicalTaxCode_(row[iTax]);
    const loc = safeStr_(row[iLoc]);

    const tKey = taxKey_(tax);
    if (tKey) byTax.set(tKey, id);
    const clKey = norm_(company) && norm_(loc) ? `CP|${norm_(company)}|${norm_(loc)}` : `C|${norm_(company)}`;
    if (norm_(company)) byCompanyLoc.set(clKey, id);
  }

  return { byTax, byCompanyLoc, maxSeq };
}

/**
 * Read source rows (DisplayValues to preserve leading zeros in TAX_CODE).
 * ✅ NEW: read PHONE from CELLPHONE
 */
function readSourceRows_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.SOURCE_SHEET || CFG.MEETING_RESPONSE_SHEET);
  if (!sh) throw new Error(`Missing sheet: ${CFG.SOURCE_SHEET || CFG.MEETING_RESPONSE_SHEET}`);

  const display = sh.getDataRange().getDisplayValues();
  if (display.length < 2) return [];

  const headers = display[0].map(h => (h ?? "").toString().trim());

  const iTax = findHeaderIndex_(headers, [CFG.HEADERS.TAX_CODE], ["tax_code", "tax code", "mã số thuế", "mst"]);
  const iCompany = findHeaderIndex_(headers, [CFG.HEADERS.COMPANY_NAME], ["company name", "tên công ty"]);
  const iType = findHeaderIndex_(headers, [CFG.HEADERS.COMPANY_TYPE], ["company type", "loại công ty"]);
  const iLoc = findHeaderIndex_(headers, [CFG.HEADERS.LOCATION], ["province", "location", "tỉnh", "thành phố"]);
  const iStatus = findHeaderIndex_(headers, [CFG.HEADERS.STATUS], ["customer type", "status"]);
  const iCreatedBy = findHeaderIndex_(headers, [CFG.HEADERS.CREATED_BY], ["pic", "created by"]);
  const iContact = findHeaderIndex_(headers, [CFG.HEADERS.CONTACT_NAME], ["p.i.c of customers", "tên người mình gặp", "contact"]);
  const iPos = findHeaderIndex_(headers, [CFG.HEADERS.POSITION], ["custo. position", "position", "chức vụ"]);
  const iEmailCus = findHeaderIndex_(headers, [CFG.HEADERS.EMAIL_CUSTOMER], ["email"]);
  const iPhone = findHeaderIndex_(headers, [CFG.HEADERS.PHONE], ["cellphone", "phone", "mobile", "sđt", "điện thoại"]); // ✅ NEW

  if (iCompany < 0) throw new Error(`Cannot find header: ${CFG.HEADERS.COMPANY_NAME}`);

  const rows = [];
  for (let r = 1; r < display.length; r++) {
    const row = display[r];

    const obj = {
      RAW_ROW: r + 1,

      TAX_CODE: iTax >= 0 ? canonicalTaxCode_(row[iTax]) : "",
      COMPANY_NAME: safeStr_(row[iCompany]),
      COMPANY_TYPE: iType >= 0 ? safeStr_(row[iType]) : "",
      LOCATION: iLoc >= 0 ? safeStr_(row[iLoc]) : "",
      STATUS: iStatus >= 0 ? safeStr_(row[iStatus]) : "",
      CREATED_BY: iCreatedBy >= 0 ? safeStr_(row[iCreatedBy]) : "",

      CONTACT_NAME: iContact >= 0 ? safeStr_(row[iContact]) : "",
      CONTACT_POSITION: iPos >= 0 ? safeStr_(row[iPos]) : "",
      CONTACT_EMAIL: iEmailCus >= 0 ? safeStr_(row[iEmailCus]) : "",
      CONTACT_PHONE: iPhone >= 0 ? safeStr_(row[iPhone]) : "" // ✅ NEW
    };

    if (!norm_(obj.COMPANY_NAME)) continue;
    rows.push(obj);
  }

  return rows;
}

function updatePrimaryContact_(cust, row) {
  const hasEmail = !!norm_(row.CONTACT_EMAIL);
  const curHasEmail = !!norm_(cust.PRIMARY_EMAIL);

  if (!norm_(cust.PRIMARY_CONTACT) && norm_(row.CONTACT_NAME)) {
    cust.PRIMARY_CONTACT = row.CONTACT_NAME;
    cust.PRIMARY_POSITION = row.CONTACT_POSITION;
    cust.PRIMARY_EMAIL = row.CONTACT_EMAIL;
    return;
  }
  if (hasEmail && !curHasEmail) {
    cust.PRIMARY_CONTACT = row.CONTACT_NAME || cust.PRIMARY_CONTACT;
    cust.PRIMARY_POSITION = row.CONTACT_POSITION || cust.PRIMARY_POSITION;
    cust.PRIMARY_EMAIL = row.CONTACT_EMAIL;
    return;
  }
  if (hasEmail && curHasEmail) {
    cust.PRIMARY_CONTACT = row.CONTACT_NAME || cust.PRIMARY_CONTACT;
    cust.PRIMARY_POSITION = row.CONTACT_POSITION || cust.PRIMARY_POSITION;
    cust.PRIMARY_EMAIL = row.CONTACT_EMAIL || cust.PRIMARY_EMAIL;
  }
}

// Protect Tax_code
function ensureTaxCodeColumnIsText_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.SOURCE_SHEET || CFG.MEETING_RESPONSE_SHEET);
  if (!sh) return;

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => (h ?? "").toString().trim());
  const iTax = headers.indexOf(CFG.HEADERS.TAX_CODE);
  if (iTax < 0) return;

  // Set entire TAX_CODE column to Plain text
  const col = iTax + 1;
  sh.getRange(2, col, Math.max(1, sh.getLastRow() - 1), 1).setNumberFormat("@");
}
/**
 * =========================
 * MAIN REBUILD (V2)
 * =========================
 */
function BUILD_FROM_FORM_TO_CUSTOMER_AND_CONTACT_QUEUE_V2() {
  ensureTaxCodeColumnIsText_();
  const existing = loadExistingCustomerIndex_();
  getOrInitSeq_(existing.maxSeq);

  const rows = readSourceRows_();

  const customerSheet = ensureCustomerSheet_();
  const contactQueueSheet = ensureContactQueueSheet_();

  const customerById = new Map();
  const customerKeyToId = new Map();
  const contactSeen = new Set();

  for (const row of rows) {
    const taxKey = taxKey_(row.TAX_CODE);
    const clKey = companyLocKeyFrom_(row);

    let customerId = "";
    if (taxKey && existing.byTax.has(taxKey)) customerId = existing.byTax.get(taxKey);
    else if (existing.byCompanyLoc.has(clKey)) customerId = existing.byCompanyLoc.get(clKey);
    else if (taxKey && customerKeyToId.has(taxKey)) customerId = customerKeyToId.get(taxKey);
    else if (customerKeyToId.has(clKey)) customerId = customerKeyToId.get(clKey);

    if (!customerId) customerId = formatCustomerId_(nextSeq_());

    if (taxKey) customerKeyToId.set(taxKey, customerId);
    if (clKey) customerKeyToId.set(clKey, customerId);

    if (!customerById.has(customerId)) {
      customerById.set(customerId, {
        CUSTOMER_ID: customerId,
        COMPANY_NAME: row.COMPANY_NAME,
        TAX_CODE: row.TAX_CODE,
        COMPANY_TYPE: row.COMPANY_TYPE,
        LOCATION: row.LOCATION,
        STATUS: row.STATUS,
        CREATED_BY: row.CREATED_BY,
        PRIMARY_CONTACT: "",
        PRIMARY_POSITION: "",
        PRIMARY_EMAIL: "",
        SOURCE: CFG.SOURCE_TAG,
        LAST_UPDATED: new Date()
      });
    } else {
      const cust = customerById.get(customerId);
      if (!norm_(cust.TAX_CODE) && norm_(row.TAX_CODE)) cust.TAX_CODE = row.TAX_CODE;
      if (!norm_(cust.COMPANY_TYPE) && norm_(row.COMPANY_TYPE)) cust.COMPANY_TYPE = row.COMPANY_TYPE;
      if (!norm_(cust.LOCATION) && norm_(row.LOCATION)) cust.LOCATION = row.LOCATION;
      if (!norm_(cust.STATUS) && norm_(row.STATUS)) cust.STATUS = row.STATUS;
      if (!norm_(cust.CREATED_BY) && norm_(row.CREATED_BY)) cust.CREATED_BY = row.CREATED_BY;
      cust.LAST_UPDATED = new Date();
    }

    if (norm_(row.CONTACT_NAME)) {
      const cust = customerById.get(customerId);
      updatePrimaryContact_(cust, row);

      const cKey = contactKeyFrom_(customerId, row);
      if (!contactSeen.has(cKey)) {
        contactSeen.add(cKey);

        contactQueueSheet.appendRow([
          uuid_(),
          customerId,
          row.COMPANY_NAME,
          row.CONTACT_NAME,
          row.CONTACT_POSITION,
          row.CONTACT_EMAIL,
          row.CONTACT_PHONE || "", // ✅ NEW
          CFG.SOURCE_TAG,
          row.RAW_ROW,
          "KEEP",
          "NEW",
          new Date()
        ]);
      }
    }
  }

  const out = [];
  for (const cust of customerById.values()) {
    out.push([
      cust.CUSTOMER_ID,
      cust.COMPANY_NAME,
      cust.TAX_CODE,
      cust.COMPANY_TYPE,
      cust.LOCATION,
      cust.STATUS,
      cust.CREATED_BY,
      cust.PRIMARY_CONTACT,
      cust.PRIMARY_POSITION,
      cust.PRIMARY_EMAIL,
      cust.SOURCE,
      cust.LAST_UPDATED
    ]);
  }

  out.sort((a, b) => parseSeqFromCustomerId_(a[0]) - parseSeqFromCustomerId_(b[0]));
  if (out.length) customerSheet.getRange(2, 1, out.length, out[0].length).setValues(out);
}

const CUSTOMER_360_CFG = {
  SHEET_360: "CUSTOMER_360",
  SHEET_LOOKUP: "CUSTOMER_LOOKUP",
  SALES_SHEET: "SALE CLEAN",
  CONTACT_SHEET: "CONTACT",
  CUSTOMER_SHEET: "CUSTOMER",
  MEETING_SHEET: "MEETING RECORD"
};

function ensureCustomer360Sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CUSTOMER_360_CFG.SHEET_360);
  if (!sh) sh = ss.insertSheet(CUSTOMER_360_CFG.SHEET_360);

  sh.clearContents();
  sh.getRange(1, 1, 1, 24).setValues([[
    "CUSTOMER_ID",
    "COMPANY_NAME",
    "TAX_CODE",
    "COMPANY_TYPE",
    "LOCATION",
    "STATUS",
    "OWNER_PIC",
    "PRIMARY_CONTACT",
    "PRIMARY_POSITION",
    "PRIMARY_EMAIL",
    "PRIMARY_PHONE",
    "CONTACT_COUNT",
    "CONTACT_LIST",
    "TOTAL_ORDERS",
    "TOTAL_QTY",
    "TOTAL_SALES_VND",
    "LAST_SALE_DATE",
    "LAST_SALES_PIC",
    "TOTAL_MEETINGS",
    "LAST_MEETING_DATE",
    "LAST_MEETING_PIC",
    "LAST_MEETING_RESULT",
    "SOURCE",
    "LAST_UPDATED"
  ]]);

  sh.setFrozenRows(1);
  sh.getRange("C:C").setNumberFormat("@");
  return sh;
}

function idxByNames_(headers, names) {
  const normalized = headers.map(h => safeStr_(h).toUpperCase());
  for (let i = 0; i < names.length; i++) {
    const idx = normalized.indexOf(safeStr_(names[i]).toUpperCase());
    if (idx >= 0) return idx;
  }
  return -1;
}

function parseNumberSafe_(value) {
  if (value === null || value === undefined) return 0;
  let s = String(value).trim();
  if (!s) return 0;
  s = s.replace(/\s/g, "");
  s = s.replace(/,/g, "");
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}

function buildContactMapV4_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("CONTACT");
  const map = new Map();
  if (!sh || sh.getLastRow() < 2) return map;

  const vals = sh.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iCustomerId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iName = idxByNames_(headers, ["CONTACT_NAME"]);
  const iPos = idxByNames_(headers, ["POSITION"]);
  const iEmail = idxByNames_(headers, ["EMAIL"]);
  const iPhone = idxByNames_(headers, ["PHONE"]);
  const iPrimary = idxByNames_(headers, ["IS_PRIMARY"]);

  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const customerId = iCustomerId >= 0 ? safeStr_(row[iCustomerId]) : "";
    if (!customerId) continue;

    const arr = map.get(customerId) || [];
    arr.push({
      name: iName >= 0 ? safeStr_(row[iName]) : "",
      position: iPos >= 0 ? safeStr_(row[iPos]) : "",
      email: iEmail >= 0 ? safeStr_(row[iEmail]) : "",
      phone: iPhone >= 0 ? safeStr_(row[iPhone]) : "",
      isPrimary: (iPrimary >= 0 ? safeStr_(row[iPrimary]) : "").toUpperCase() === "YES" ? "YES" : "NO"
    });
    map.set(customerId, arr);
  }

  return map;
}

function buildSalesMapV4_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("SALE CLEAN");
  const map = new Map();
  if (!sh || sh.getLastRow() < 2) return map;

  const vals = sh.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iCustomerId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iSaleId = idxByNames_(headers, ["SALE_ID"]);
  const iQty = idxByNames_(headers, ["QUANTITY", "QTY"]);
  const iAmount = idxByNames_(headers, ["LINE_AMOUNT_VND", "AMOUNT VND", "AMOUNT_VND"]);
  const iPrice = idxByNames_(headers, ["PRICE_VND", "PRICE VND"]);
  const iDate = idxByNames_(headers, ["SALE_DAY", "SALE_DATE"]);
  const iPic = idxByNames_(headers, ["PIC"]);

  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const customerId = iCustomerId >= 0 ? safeStr_(row[iCustomerId]) : "";
    if (!customerId) continue;

    const saleId = iSaleId >= 0 ? safeStr_(row[iSaleId]) : "";
    const qty = iQty >= 0 ? parseNumberSafe_(row[iQty]) : 0;
    let amount = iAmount >= 0 ? parseNumberSafe_(row[iAmount]) : 0;
    const price = iPrice >= 0 ? parseNumberSafe_(row[iPrice]) : 0;
    if (!amount && qty && price) amount = qty * price;

    const cur = map.get(customerId) || {
      saleIds: new Set(),
      totalQty: 0,
      totalAmount: 0,
      lastSaleDate: "",
      lastSalesPic: ""
    };

    if (saleId) cur.saleIds.add(saleId);
    cur.totalQty += qty;
    cur.totalAmount += amount;

    const saleDate = iDate >= 0 ? safeStr_(row[iDate]) : "";
    const pic = iPic >= 0 ? safeStr_(row[iPic]) : "";
    if (saleDate) cur.lastSaleDate = saleDate;
    if (pic) cur.lastSalesPic = pic;

    map.set(customerId, cur);
  }

  return map;
}

function buildMeetingMapV4_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("MEETING RECORD");
  const map = new Map();
  if (!sh || sh.getLastRow() < 2) return map;

  const vals = sh.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iCustomerId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iTax = idxByNames_(headers, ["TAX_CODE"]);
  const iCompany = idxByNames_(headers, ["COMPANY NAME", "COMPANY_NAME"]);
  const iDate = idxByNames_(headers, ["MEETING DATE", "MEETING_DATE", "DATE"]);
  const iPic = idxByNames_(headers, ["PIC"]);
  const iResult = idxByNames_(headers, ["RESULT MEETING", "RESULT_MEETING", "RESULT"]);

  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const customerId = iCustomerId >= 0 ? safeStr_(row[iCustomerId]) : "";
    const taxCode = iTax >= 0 ? safeStr_(row[iTax]) : "";
    const companyName = iCompany >= 0 ? safeStr_(row[iCompany]) : "";

    const key = customerId || canonicalTaxCodeExactShared_(taxCode) || norm_(companyName);
    if (!key) continue;

    const cur = map.get(key) || {
      totalMeetings: 0,
      lastMeetingDate: "",
      lastMeetingPic: "",
      lastMeetingResult: ""
    };

    cur.totalMeetings += 1;

    const d = iDate >= 0 ? safeStr_(row[iDate]) : "";
    const p = iPic >= 0 ? safeStr_(row[iPic]) : "";
    const res = iResult >= 0 ? safeStr_(row[iResult]) : "";

    if (d) cur.lastMeetingDate = d;
    if (p) cur.lastMeetingPic = p;
    if (res) cur.lastMeetingResult = res;

    map.set(key, cur);
  }

  return map;
}

function REFRESH_CUSTOMER_360() {
  const ss = SpreadsheetApp.getActive();
  const customerSh = ss.getSheetByName("CUSTOMER");
  const outSh = ensureCustomer360Sheet_();
  if (!customerSh || customerSh.getLastRow() < 2) return 0;

  const contactMap = buildContactMapV4_();
  const salesMap = buildSalesMapV4_();
  const meetingMap = buildMeetingMapV4_();

  const vals = customerSh.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iCompany = idxByNames_(headers, ["COMPANY_NAME"]);
  const iTax = idxByNames_(headers, ["TAX_CODE"]);
  const iType = idxByNames_(headers, ["COMPANY_TYPE"]);
  const iLoc = idxByNames_(headers, ["LOCATION"]);
  const iStatus = idxByNames_(headers, ["STATUS"]);
  const iOwner = idxByNames_(headers, ["OWNER_PIC", "CREATED_BY"]);
  const iPrimaryContact = idxByNames_(headers, ["PRIMARY_CONTACT"]);
  const iPrimaryPosition = idxByNames_(headers, ["PRIMARY_POSITION"]);
  const iPrimaryEmail = idxByNames_(headers, ["PRIMARY_EMAIL"]);
  const iPrimaryPhone = idxByNames_(headers, ["PRIMARY_PHONE"]);
  const iSource = idxByNames_(headers, ["SOURCE"]);
  const iUpdated = idxByNames_(headers, ["LAST_UPDATED", "UPDATED_AT"]);

  const out = [];

  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const customerId = iId >= 0 ? safeStr_(row[iId]) : "";
    if (!customerId) continue;

    const companyName = iCompany >= 0 ? safeStr_(row[iCompany]) : "";
    const taxCode = iTax >= 0 ? safeStr_(row[iTax]) : "";
    const contacts = contactMap.get(customerId) || [];
    const primary = contacts.find(c => c.isPrimary === "YES") || contacts[0] || null;

    const sales = salesMap.get(customerId) || {
      saleIds: new Set(),
      totalQty: 0,
      totalAmount: 0,
      lastSaleDate: "",
      lastSalesPic: ""
    };

    const meetingKey = customerId || canonicalTaxCodeExactShared_(taxCode) || norm_(companyName);
    const meetings = meetingMap.get(meetingKey) || {
      totalMeetings: 0,
      lastMeetingDate: "",
      lastMeetingPic: "",
      lastMeetingResult: ""
    };

    const primaryContact = (iPrimaryContact >= 0 ? safeStr_(row[iPrimaryContact]) : "") || (primary ? primary.name : "");
    const primaryPosition = (iPrimaryPosition >= 0 ? safeStr_(row[iPrimaryPosition]) : "") || (primary ? primary.position : "");
    const primaryEmail = (iPrimaryEmail >= 0 ? safeStr_(row[iPrimaryEmail]) : "") || (primary ? primary.email : "");
    const primaryPhone = (iPrimaryPhone >= 0 ? safeStr_(row[iPrimaryPhone]) : "") || (primary ? primary.phone : "");

    const contactList = contacts.length
      ? contacts.map(c => [c.name, c.position, c.phone, c.email].filter(Boolean).join(" | ")).join("\n")
      : "0";

    out.push([
      customerId,
      companyName,
      taxCode,
      iType >= 0 ? safeStr_(row[iType]) : "",
      iLoc >= 0 ? safeStr_(row[iLoc]) : "",
      iStatus >= 0 ? safeStr_(row[iStatus]) : "",
      iOwner >= 0 ? safeStr_(row[iOwner]) : "",
      primaryContact,
      primaryPosition,
      primaryEmail,
      primaryPhone,
      contacts.length,
      contactList,
      sales.saleIds.size,
      sales.totalQty,
      sales.totalAmount,
      sales.lastSaleDate,
      sales.lastSalesPic,
      meetings.totalMeetings,
      meetings.lastMeetingDate,
      meetings.lastMeetingPic,
      meetings.lastMeetingResult,
      iSource >= 0 ? safeStr_(row[iSource]) : "",
      iUpdated >= 0 ? safeStr_(row[iUpdated]) : ""
    ]);
  }

  if (out.length) {
    outSh.getRange(2, 1, out.length, out[0].length).setValues(out);
    outSh.getRange(2, 3, out.length, 1).setNumberFormat("@");
  }

  return out.length;
}
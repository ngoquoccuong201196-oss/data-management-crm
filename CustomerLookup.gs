function INIT_SETUP_V4() {
  ensureCustomer360Sheet_();
  ensureCustomerLookupSheet_();
  REFRESH_CUSTOMER_360();
}

function ensureCustomerLookupSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName("CUSTOMER_LOOKUP");
  if (!sh) sh = ss.insertSheet("CUSTOMER_LOOKUP");

  sh.clearContents();

  // Input block
  sh.getRange("A1:B4").setValues([
    ["INPUT FIELD", "VALUE"],
    ["CUSTOMER_ID", ""],
    ["TAX_CODE", ""],
    ["COMPANY_NAME", ""]
  ]);

  // Profile block
  sh.getRange("D1:E11").setValues([
    ["CUSTOMER PROFILE", ""],
    ["CUSTOMER_ID", ""],
    ["COMPANY_NAME", ""],
    ["TAX_CODE", ""],
    ["COMPANY_TYPE", ""],
    ["LOCATION", ""],
    ["STATUS", ""],
    ["OWNER_PIC", ""],
    ["PRIMARY_CONTACT", ""],
    ["PRIMARY_EMAIL", ""],
    ["PRIMARY_PHONE", ""]
  ]);

  // Contacts table
  sh.getRange("D13:H13").setValues([[
    "CONTACT_NAME", "POSITION", "EMAIL", "PHONE", "IS_PRIMARY"
  ]]);

  // Sales table
  sh.getRange("J13:O13").setValues([[
    "SALE_ID", "SALE_DATE", "PIC", "PRODUCT", "QTY", "LINE_AMOUNT_VND"
  ]]);

  // Meetings table
  sh.getRange("Q13:U13").setValues([[
    "MEETING_DATE", "PIC", "PURPOSE", "RESULT", "NOTE"
  ]]);

  sh.setFrozenRows(1);
  sh.getRange("B2:B4").setNumberFormat("@");
  sh.getRange("E2:E4").setNumberFormat("@");

  return sh;
}

function CLEAR_CUSTOMER_LOOKUP() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("CUSTOMER_LOOKUP");
  if (!sh) return;

  sh.getRange("B2:B4").clearContent();
  clearLookupOutputBlocks_();
}

function clearLookupOutputBlocks_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("CUSTOMER_LOOKUP");
  if (!sh) return;

  sh.getRange("D1:E11").clearContent();
  sh.getRange("D13:H300").clearContent();
  sh.getRange("J13:O300").clearContent();
  sh.getRange("Q13:U300").clearContent();

  sh.getRange("D1:E11").setValues([
    ["CUSTOMER PROFILE", ""],
    ["CUSTOMER_ID", ""],
    ["COMPANY_NAME", ""],
    ["TAX_CODE", ""],
    ["COMPANY_TYPE", ""],
    ["LOCATION", ""],
    ["STATUS", ""],
    ["OWNER_PIC", ""],
    ["PRIMARY_CONTACT", ""],
    ["PRIMARY_EMAIL", ""],
    ["PRIMARY_PHONE", ""]
  ]);

  sh.getRange("D13:H13").setValues([[
    "CONTACT_NAME", "POSITION", "EMAIL", "PHONE", "IS_PRIMARY"
  ]]);

  sh.getRange("J13:O13").setValues([[
    "SALE_ID", "SALE_DATE", "PIC", "PRODUCT", "QTY", "LINE_AMOUNT_VND"
  ]]);

  sh.getRange("Q13:U13").setValues([[
    "MEETING_DATE", "PIC", "PURPOSE", "RESULT", "NOTE"
  ]]);

  sh.getRange("E4").setNumberFormat("@");
}

function SEARCH_CUSTOMER_PROFILE() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("CUSTOMER_LOOKUP");
  if (!sh) throw new Error("Missing CUSTOMER_LOOKUP");

  REFRESH_CUSTOMER_360();
  clearLookupOutputBlocks_();

  const inputCustomerId = safeStr_(sh.getRange("B2").getDisplayValue());
  const inputTax = safeStr_(sh.getRange("B3").getDisplayValue());
  const inputCompany = safeStr_(sh.getRange("B4").getDisplayValue());

  const c360 = ss.getSheetByName("CUSTOMER_360");
  if (!c360 || c360.getLastRow() < 2) {
    sh.getRange("E2").setValue("NOT_FOUND");
    return false;
  }

  const vals = c360.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iCompany = idxByNames_(headers, ["COMPANY_NAME"]);
  const iTax = idxByNames_(headers, ["TAX_CODE"]);
  const iType = idxByNames_(headers, ["COMPANY_TYPE"]);
  const iLoc = idxByNames_(headers, ["LOCATION"]);
  const iStatus = idxByNames_(headers, ["STATUS"]);
  const iOwner = idxByNames_(headers, ["OWNER_PIC"]);
  const iPrimaryContact = idxByNames_(headers, ["PRIMARY_CONTACT"]);
  const iPrimaryEmail = idxByNames_(headers, ["PRIMARY_EMAIL"]);
  const iPrimaryPhone = idxByNames_(headers, ["PRIMARY_PHONE"]);

  let hit = null;

  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const cid = iId >= 0 ? safeStr_(row[iId]) : "";
    const tax = iTax >= 0 ? safeStr_(row[iTax]) : "";
    const company = iCompany >= 0 ? safeStr_(row[iCompany]) : "";

    if (inputCustomerId && cid === inputCustomerId) {
      hit = row;
      break;
    }
    if (inputTax && canonicalTaxCodeExactShared_(tax) === canonicalTaxCodeExactShared_(inputTax)) {
      hit = row;
      break;
    }
    if (inputCompany && norm_(company) === norm_(inputCompany)) {
      hit = row;
      break;
    }
  }

  if (!hit) {
    sh.getRange("E2").setValue("NOT_FOUND");
    return false;
  }

  const customerId = iId >= 0 ? safeStr_(hit[iId]) : "";
  const companyName = iCompany >= 0 ? safeStr_(hit[iCompany]) : "";
  const taxCode = iTax >= 0 ? safeStr_(hit[iTax]) : "";

  // Profile
  sh.getRange("E2:E11").setValues([
    [customerId],
    [companyName],
    [taxCode],
    [iType >= 0 ? safeStr_(hit[iType]) : ""],
    [iLoc >= 0 ? safeStr_(hit[iLoc]) : ""],
    [iStatus >= 0 ? safeStr_(hit[iStatus]) : ""],
    [iOwner >= 0 ? safeStr_(hit[iOwner]) : ""],
    [iPrimaryContact >= 0 ? safeStr_(hit[iPrimaryContact]) : ""],
    [iPrimaryEmail >= 0 ? safeStr_(hit[iPrimaryEmail]) : ""],
    [iPrimaryPhone >= 0 ? safeStr_(hit[iPrimaryPhone]) : ""]
  ]);
  sh.getRange("E4").setNumberFormat("@");

  // Contacts
  const contacts = getContactsForLookup_(customerId);
  if (contacts.length) {
    sh.getRange(14, 4, contacts.length, 5).setValues(contacts);
  }

  // Sales
  const sales = getSalesForLookup_(customerId);
  if (sales.length) {
    sh.getRange(14, 10, sales.length, 6).setValues(sales);
  }

  // Meetings
  const meetings = getMeetingsForLookup_(customerId, taxCode, companyName);
  if (meetings.length) {
    sh.getRange(14, 17, meetings.length, 5).setValues(meetings);
  }

  return true;
}

function getContactsForLookup_(customerId) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("CONTACT");
  if (!sh || sh.getLastRow() < 2 || !customerId) return [];

  const vals = sh.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iCustomerId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iName = idxByNames_(headers, ["CONTACT_NAME"]);
  const iPos = idxByNames_(headers, ["POSITION"]);
  const iEmail = idxByNames_(headers, ["EMAIL"]);
  const iPhone = idxByNames_(headers, ["PHONE"]);
  const iPrimary = idxByNames_(headers, ["IS_PRIMARY"]);

  const out = [];
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    if (safeStr_(row[iCustomerId]) !== customerId) continue;
    out.push([
      iName >= 0 ? safeStr_(row[iName]) : "",
      iPos >= 0 ? safeStr_(row[iPos]) : "",
      iEmail >= 0 ? safeStr_(row[iEmail]) : "",
      iPhone >= 0 ? safeStr_(row[iPhone]) : "",
      iPrimary >= 0 ? safeStr_(row[iPrimary]) : "NO"
    ]);
  }
  return out;
}

function getSalesForLookup_(customerId) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("SALE CLEAN");
  if (!sh || sh.getLastRow() < 2 || !customerId) return [];

  const vals = sh.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iCustomerId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iSaleId = idxByNames_(headers, ["SALE_ID"]);
  const iDate = idxByNames_(headers, ["SALE_DAY", "SALE_DATE"]);
  const iPic = idxByNames_(headers, ["PIC"]);
  const iProduct = idxByNames_(headers, ["ITEM_NAME", "PRODUCT_NAME", "MODEL", "PRODUCT"]);
  const iQty = idxByNames_(headers, ["QUANTITY", "QTY"]);
  const iAmount = idxByNames_(headers, ["LINE_AMOUNT_VND", "AMOUNT VND", "AMOUNT_VND"]);
  const iPrice = idxByNames_(headers, ["PRICE_VND", "PRICE VND"]);

  const out = [];
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    if (safeStr_(row[iCustomerId]) !== customerId) continue;

    const qty = iQty >= 0 ? parseNumberSafe_(row[iQty]) : 0;
    let amount = iAmount >= 0 ? parseNumberSafe_(row[iAmount]) : 0;
    const price = iPrice >= 0 ? parseNumberSafe_(row[iPrice]) : 0;
    if (!amount && qty && price) amount = qty * price;

    out.push([
      iSaleId >= 0 ? safeStr_(row[iSaleId]) : "",
      iDate >= 0 ? safeStr_(row[iDate]) : "",
      iPic >= 0 ? safeStr_(row[iPic]) : "",
      iProduct >= 0 ? safeStr_(row[iProduct]) : "",
      qty || "",
      amount || 0
    ]);
  }
  return out;
}

function getMeetingsForLookup_(customerId, taxCode, companyName) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("MEETING RECORD");
  if (!sh || sh.getLastRow() < 2) return [];

  const vals = sh.getDataRange().getDisplayValues();
  const headers = vals[0].map(safeStr_);

  const iCustomerId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iTax = idxByNames_(headers, ["TAX_CODE"]);
  const iCompany = idxByNames_(headers, ["COMPANY NAME", "COMPANY_NAME"]);
  const iDate = idxByNames_(headers, ["MEETING DATE", "MEETING_DATE", "DATE"]);
  const iPic = idxByNames_(headers, ["PIC"]);
  const iPurpose = idxByNames_(headers, ["PURPOSE MEETING", "PURPOSE", "MEETING PURPOSE"]);
  const iResult = idxByNames_(headers, ["RESULT MEETING", "RESULT_MEETING", "RESULT"]);
  const iNote = idxByNames_(headers, ["NOTE"]);

  const out = [];
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const rowCid = iCustomerId >= 0 ? safeStr_(row[iCustomerId]) : "";
    const rowTax = iTax >= 0 ? safeStr_(row[iTax]) : "";
    const rowCompany = iCompany >= 0 ? safeStr_(row[iCompany]) : "";

    const match =
      (customerId && rowCid === customerId) ||
      (taxCode && canonicalTaxCodeExactShared_(rowTax) === canonicalTaxCodeExactShared_(taxCode)) ||
      (companyName && norm_(rowCompany) === norm_(companyName));

    if (!match) continue;

    out.push([
      iDate >= 0 ? safeStr_(row[iDate]) : "",
      iPic >= 0 ? safeStr_(row[iPic]) : "",
      iPurpose >= 0 ? safeStr_(row[iPurpose]) : "",
      iResult >= 0 ? safeStr_(row[iResult]) : "",
      iNote >= 0 ? safeStr_(row[iNote]) : ""
    ]);
  }
  return out;
}
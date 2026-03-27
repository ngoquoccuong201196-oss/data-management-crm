/**
 * CustomerResolver_V3.gs
 * Shared resolver for CUSTOMER + safe customer update helpers
 */

function canonicalTaxCodeExactShared_(value) {
  let s = safeStr_(value);
  if (!s) return "";
  s = s.replace(/\s+/g, "");
  s = s.replace(/\.0+$/, "");
  return s;
}

function canonicalTaxCodeLooseShared_(value) {
  const s = canonicalTaxCodeExactShared_(value);
  if (!s) return "";
  const digits = s.replace(/\D/g, "");
  if (!digits) return "";
  return digits.replace(/^0+/, "");
}

function companyLocKeyShared_(companyName, location) {
  const c = norm_(companyName);
  const l = norm_(location);
  if (c && l) return `CP|${c}|${l}`;
  if (c) return `C|${c}`;
  return "";
}

function loadCustomerIndexShared_(customerSh) {
  const lastRow = customerSh.getLastRow();
  const lastCol = customerSh.getLastColumn();
  const byTaxExact = new Map();
  const byTaxLoose = new Map();
  const byCompanyLoc = new Map();
  const byCustomerId = new Map();
  let maxSeq = 0;

  if (lastRow < 2) {
    return { byTaxExact, byTaxLoose, byCompanyLoc, byCustomerId, maxSeq };
  }

  const values = customerSh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = values[0].map(safeStr_);
  const iId = headers.indexOf("CUSTOMER_ID");
  const iCompany = headers.indexOf("COMPANY_NAME");
  const iTax = headers.indexOf("TAX_CODE");
  const iLoc = headers.indexOf("LOCATION");

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const customerId = iId >= 0 ? safeStr_(row[iId]) : "";
    if (!customerId) continue;

    maxSeq = Math.max(maxSeq, parseSeqFromCustomerId_(customerId));
    byCustomerId.set(customerId, { customerId, rowIndex: r + 1 });

    const tax = iTax >= 0 ? safeStr_(row[iTax]) : "";
    const taxExact = canonicalTaxCodeExactShared_(tax);
    const taxLoose = canonicalTaxCodeLooseShared_(tax);
    const company = iCompany >= 0 ? safeStr_(row[iCompany]) : "";
    const location = iLoc >= 0 ? safeStr_(row[iLoc]) : "";
    const companyLocKey = companyLocKeyShared_(company, location);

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

  return { byTaxExact, byTaxLoose, byCompanyLoc, byCustomerId, maxSeq };
}

function resolveCustomerShared_(customerSh, rec) {
  const idx = loadCustomerIndexShared_(customerSh);
  getOrInitSeq_(idx.maxSeq);

  const inputCustomerId = safeStr_(rec.CUSTOMER_ID);
  const taxExact = canonicalTaxCodeExactShared_(rec.TAX_CODE);
  const taxLoose = canonicalTaxCodeLooseShared_(rec.TAX_CODE);
  const companyLocKey = companyLocKeyShared_(rec.COMPANY_NAME, rec.LOCATION);

  if (inputCustomerId && idx.byCustomerId.has(inputCustomerId)) {
    return { found: true, matchType: "CUSTOMER_ID", customerId: inputCustomerId, rowIndex: idx.byCustomerId.get(inputCustomerId).rowIndex, taxExact, taxLoose, companyLocKey };
  }
  if (taxExact && idx.byTaxExact.has(taxExact)) {
    const hit = idx.byTaxExact.get(taxExact);
    return { found: true, matchType: "TAX_EXACT", customerId: hit.customerId, rowIndex: hit.rowIndex, taxExact, taxLoose, companyLocKey };
  }
  if (taxLoose && idx.byTaxLoose.has(taxLoose) && idx.byTaxLoose.get(taxLoose).length === 1) {
    const hit = idx.byTaxLoose.get(taxLoose)[0];
    return { found: true, matchType: "TAX_LOOSE", customerId: hit.customerId, rowIndex: hit.rowIndex, taxExact, taxLoose, companyLocKey };
  }
  if (companyLocKey && idx.byCompanyLoc.has(companyLocKey)) {
    const hit = idx.byCompanyLoc.get(companyLocKey);
    return { found: true, matchType: "COMPANY_LOCATION", customerId: hit.customerId, rowIndex: hit.rowIndex, taxExact, taxLoose, companyLocKey };
  }

  return { found: false, matchType: "", customerId: "", rowIndex: -1, taxExact, taxLoose, companyLocKey };
}

function createCustomerFromSharedResolver_(customerSh, rec, sourceTag) {
  const customerId = formatCustomerId_(nextSeq_());
  const headers = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
  const rowObj = {
    CUSTOMER_ID: customerId,
    COMPANY_NAME: safeStr_(rec.COMPANY_NAME),
    TAX_CODE: canonicalTaxCodeExactShared_(rec.TAX_CODE),
    COMPANY_TYPE: safeStr_(rec.COMPANY_TYPE),
    LOCATION: safeStr_(rec.LOCATION),
    STATUS: safeStr_(rec.STATUS) || "NEW CUSTOMER",
    CREATED_BY: safeStr_(rec.CREATED_BY),
    PRIMARY_CONTACT: safeStr_(rec.CONTACT_NAME),
    PRIMARY_POSITION: safeStr_(rec.CONTACT_POSITION),
    PRIMARY_EMAIL: safeStr_(rec.CONTACT_EMAIL),
    PRIMARY_PHONE: safeStr_(rec.CONTACT_PHONE),
    SOURCE: safeStr_(sourceTag),
    LAST_UPDATED: new Date()
  };
  const row = headers.map(h => rowObj[h] != null ? rowObj[h] : "");
  const startRow = customerSh.getLastRow() + 1;
  customerSh.getRange(startRow, 1, 1, row.length).setValues([row]);
  const iTax = headers.indexOf("TAX_CODE");
  if (iTax >= 0) customerSh.getRange(startRow, iTax + 1).setNumberFormat("@");
  return { customerId, rowIndex: startRow };
}

function safeUpdateExistingCustomerShared_(customerSh, rowIndex, rec) {
  if (rowIndex < 2) return false;
  const headers = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
  const current = customerSh.getRange(rowIndex, 1, 1, headers.length).getDisplayValues()[0];
  const data = {};
  headers.forEach((h, i) => data[h] = current[i]);

  const newTax = canonicalTaxCodeExactShared_(rec.TAX_CODE);
  if (!safeStr_(data.TAX_CODE) && newTax) data.TAX_CODE = newTax;
  if (safeStr_(rec.COMPANY_NAME)) data.COMPANY_NAME = safeStr_(rec.COMPANY_NAME);
  if (safeStr_(rec.COMPANY_TYPE)) data.COMPANY_TYPE = safeStr_(rec.COMPANY_TYPE);
  if (safeStr_(rec.LOCATION)) data.LOCATION = safeStr_(rec.LOCATION);
  if (safeStr_(rec.STATUS)) data.STATUS = safeStr_(rec.STATUS);
  if (safeStr_(rec.CREATED_BY) && !safeStr_(data.CREATED_BY)) data.CREATED_BY = safeStr_(rec.CREATED_BY);
  data.LAST_UPDATED = new Date();

  const row = headers.map(h => data[h] != null ? data[h] : "");
  customerSh.getRange(rowIndex, 1, 1, row.length).setValues([row]);
  const iTax = headers.indexOf("TAX_CODE");
  if (iTax >= 0) customerSh.getRange(rowIndex, iTax + 1).setNumberFormat("@");
  return true;
}

function customerHasPrimaryContact_(customerSh, rowIndex) {
  if (rowIndex < 2) return false;
  const headers = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
  const idx = headers.indexOf("PRIMARY_CONTACT");
  if (idx < 0) return false;
  return !!safeStr_(customerSh.getRange(rowIndex, idx + 1).getDisplayValue());
}

function safeUpdatePrimaryContactOnCustomer_(customerSh, rowIndex, rec) {
  if (rowIndex < 2) return false;
  if (!safeStr_(rec.CONTACT_NAME)) return false;

  const headers = customerSh.getRange(1, 1, 1, customerSh.getLastColumn()).getDisplayValues()[0].map(safeStr_);
  const map = {};
  headers.forEach((h, i) => map[h] = i + 1);

  if (map["PRIMARY_CONTACT"]) customerSh.getRange(rowIndex, map["PRIMARY_CONTACT"]).setValue(safeStr_(rec.CONTACT_NAME));
  if (map["PRIMARY_POSITION"] && safeStr_(rec.CONTACT_POSITION)) customerSh.getRange(rowIndex, map["PRIMARY_POSITION"]).setValue(safeStr_(rec.CONTACT_POSITION));
  if (map["PRIMARY_EMAIL"] && safeStr_(rec.CONTACT_EMAIL)) customerSh.getRange(rowIndex, map["PRIMARY_EMAIL"]).setValue(safeStr_(rec.CONTACT_EMAIL));
  if (map["PRIMARY_PHONE"] && safeStr_(rec.CONTACT_PHONE)) customerSh.getRange(rowIndex, map["PRIMARY_PHONE"]).setValue(safeStr_(rec.CONTACT_PHONE));
  if (map["LAST_UPDATED"]) customerSh.getRange(rowIndex, map["LAST_UPDATED"]).setValue(new Date());

  return true;
}

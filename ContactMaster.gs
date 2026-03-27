function PROCESS_CONTACT_QUEUE_TO_MASTER() {
  const ss = SpreadsheetApp.getActive();
  const queueSh = ss.getSheetByName(CFG.CONTACT_QUEUE_SHEET);
  const contactSh = ensureContactMasterSheet_();
  const customerSh = ss.getSheetByName(CFG.CUSTOMER_SHEET);

  if (!queueSh || queueSh.getLastRow() < 2) return 0;
  if (!customerSh || customerSh.getLastRow() < 2) return 0;

  const qVals = queueSh.getDataRange().getDisplayValues();
  const qHeaders = qVals[0].map(safeStr_);

  const iCustomerId = idxByNames_(qHeaders, ["CUSTOMER_ID"]);
  const iCompany = idxByNames_(qHeaders, ["COMPANY_NAME"]);
  const iName = idxByNames_(qHeaders, ["CONTACT_NAME"]);
  const iPos = idxByNames_(qHeaders, ["POSITION"]);
  const iEmail = idxByNames_(qHeaders, ["EMAIL"]);
  const iPhone = idxByNames_(qHeaders, ["PHONE"]);
  const iSource = idxByNames_(qHeaders, ["SOURCE"]);
  const iStatus = idxByNames_(qHeaders, ["STATUS"]);

  const contactIndex = loadContactIndex_(contactSh);
  const appendRows = [];
  let processed = 0;

  for (let r = 2; r <= qVals.length; r++) {
    const row = qVals[r - 1];
    const queueStatus = iStatus >= 0 ? safeStr_(row[iStatus]) : "";
    if (queueStatus === "DONE") continue;

    const customerId = iCustomerId >= 0 ? safeStr_(row[iCustomerId]) : "";
    const companyName = iCompany >= 0 ? safeStr_(row[iCompany]) : "";
    const contactName = iName >= 0 ? safeStr_(row[iName]) : "";
    const position = iPos >= 0 ? safeStr_(row[iPos]) : "";
    const email = iEmail >= 0 ? safeStr_(row[iEmail]) : "";
    const phone = iPhone >= 0 ? safeStr_(row[iPhone]) : "";
    const source = iSource >= 0 ? safeStr_(row[iSource]) : "MEETING_QUEUE";

    if (!customerId || !contactName) {
      if (iStatus >= 0) queueSh.getRange(r, iStatus + 1).setValue("SKIPPED");
      continue;
    }

    const key = contactDedupKey_(customerId, contactName, email, phone);

    if (!contactIndex.has(key)) {
      const hasPrimary = customerHasPrimaryContact_(customerSh, customerId);
      const isPrimary = hasPrimary ? "NO" : "YES";

      appendRows.push([
        nextContactId_(),
        customerId,
        companyName,
        contactName,
        position,
        email,
        phone,
        isPrimary,
        source,
        "ACTIVE",
        new Date(),
        new Date()
      ]);
      contactIndex.set(key, true);

      if (isPrimary === "YES") {
        const hit = resolveCustomerShared_(customerSh, {
          CUSTOMER_ID: customerId,
          TAX_CODE: "",
          COMPANY_NAME: "",
          LOCATION: ""
        });

        if (hit && hit.found) {
          safeUpdatePrimaryContactOnCustomer_(customerSh, hit.rowIndex, {
            CONTACT_NAME: contactName,
            CONTACT_POSITION: position,
            CONTACT_EMAIL: email,
            CONTACT_PHONE: phone
          });
        }
      }
    }

    if (iStatus >= 0) queueSh.getRange(r, iStatus + 1).setValue("DONE");
    processed++;
  }

  if (appendRows.length) {
    const start = contactSh.getLastRow() + 1;
    contactSh.getRange(start, 1, appendRows.length, appendRows[0].length).setValues(appendRows);
  }

  return processed;
}

function customerHasPrimaryContact_(customerSh, customerId) {
  const vals = customerSh.getDataRange().getDisplayValues();
  if (vals.length < 2) return false;

  const headers = vals[0].map(safeStr_);
  const iCustomerId = idxByNames_(headers, ["CUSTOMER_ID"]);
  const iPrimary = idxByNames_(headers, ["PRIMARY_CONTACT"]);

  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    if (safeStr_(row[iCustomerId]) !== customerId) continue;
    return !!safeStr_(row[iPrimary]);
  }
  return false;
}
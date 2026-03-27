function debugSalesSyncStatus() {
  const ss = SpreadsheetApp.getActive();
  const rawSh = ss.getSheetByName(SALES_CFG.RAW_SHEET);
  const cleanSh = ss.getSheetByName(SALES_CFG.CLEAN_SHEET);

  if (!rawSh || !cleanSh) throw new Error('Missing raw or clean sheet');

  const rawLastRow = rawSh.getLastRow();
  const cleanSet = loadSaleCleanRawRowSet_();

  let missing = [];
  for (let r = 2; r <= rawLastRow; r++) {
    if (!cleanSet.has(String(r))) {
      missing.push(r);
    }
  }

  Logger.log('RAW last row = ' + rawLastRow);
  Logger.log('Missing RAW_ROW_NO count = ' + missing.length);
  Logger.log('Missing rows = ' + JSON.stringify(missing.slice(0, 50)));

  return {
    rawLastRow,
    missingCount: missing.length,
    missingRows: missing
  };
}

//TEST FLOW
function TEST_FLOW() {
  PROCESS_CONTACT_INPUT();
  REFRESH_CUSTOMER_360();
  SEARCH_CUSTOMER_PROFILE();
}
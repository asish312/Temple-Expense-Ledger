/**
 * Integration & Validation Test Suite for Jagannath Temple Expense Ledger.
 * Run runAllTests() from the Apps Script editor.
 */

function runAllTests() {
  if (PropertiesService.getScriptProperties().getProperty("ALLOW_LIVE_TESTS") !== "true") throw new Error("Use a disposable workbook copy and set ALLOW_LIVE_TESTS=true explicitly.");
  console.log('=== Running All Test Suites (4) ===');
  testLiveCrudLifecycle_();
  testValidationErrors_();
  testFormResponsesImportAndSkip_();
  testPdfExport_();
  console.log('=== ALL 4 TEST SUITES PASSED ===');
}

function testLiveCrudLifecycle_() {
  const tag = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  console.log('=== Starting testLiveCrudLifecycle_ (' + tag + ') ===');

  const cfg = getConfig_();
  const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
  const sheet = getRequiredSheet_(ss, cfg.SHEET_ENTRIES);

  const baseline = getAppData();
  const baseCount = baseline.expenses.length;
  const baseTotal = baseline.summary.totalExpenses;
  let createdRow = null;

  try {
    const afterAdd = addExpense({
      date: '2026-11-28',
      vendor: 'TEST_VENDOR_' + tag,
      category: cfg.CATEGORIES[0],
      cash: 250,
      bank: 750,
      remarks: 'Test lifecycle'
    });

    assert_(afterAdd.expenses.length === baseCount + 1, 'Expected +1 expense after add.');
    assert_(afterAdd.summary.totalExpenses === baseTotal + 1000, 'Expected total +1000 after add.');

    const created = afterAdd.expenses.find(function(e) { return e.vendor === 'TEST_VENDOR_' + tag; });
    assert_(Boolean(created), 'Created expense not found in getAppData().');
    createdRow = created.rowNumber;

    const formula = sheet.getRange(createdRow, 7).getFormula();
    assert_(formula === '=E' + createdRow + '+F' + createdRow, 'Unexpected total formula: ' + formula);
    console.log('PASS [Create & Validate]: Row ' + createdRow + ', Sl No ' + created.slNo);

    const afterUpdate = updateExpense({
      rowNumber: createdRow,
      expectedVersion: created.version,
      date: '2026-11-28',
      vendor: 'TEST_VENDOR_UPD_' + tag,
      category: cfg.CATEGORIES[0],
      cash: 500,
      bank: 1000,
      remarks: 'Updated test'
    });

    assert_(afterUpdate.summary.totalExpenses === baseTotal + 1500, 'Expected total +1500 after update.');
    console.log('PASS [Update & Validate]: Row ' + createdRow);

    const updated=afterUpdate.expenses.find(function(e){return e.rowNumber===createdRow;});
    const afterDelete = deleteExpense(createdRow, updated.version);
    createdRow = null;
    assert_(afterDelete.expenses.length === baseCount, 'Expected baseline count after delete.');
    assert_(afterDelete.summary.totalExpenses === baseTotal, 'Expected baseline total after delete.');
    console.log('PASS [Delete & Validate]: Baseline restored.');
    console.log('=== ALL LIVE CRUD TESTS PASSED ===');
  } finally {
    if (createdRow !== null) {
      try { deleteTestExpense_(createdRow, tag); } catch (ignore) {}
    }
  }
}

function testValidationErrors_() {
  console.log('=== Starting testValidationErrors_ ===');
  const cfg = getConfig_();

  assertThrows_(function() {
    addExpense({ date: '28-11-2026', vendor: 'Test', category: cfg.CATEGORIES[0], cash: 100, bank: 0 });
  }, 'valid date');

  assertThrows_(function() {
    addExpense({ date: '2026-11-28', vendor: '   ', category: cfg.CATEGORIES[0], cash: 100, bank: 0 });
  }, 'required');

  assertThrows_(function() {
    addExpense({ date: '2026-11-28', vendor: 'Test', category: cfg.CATEGORIES[0], cash: 0, bank: 0 });
  }, 'greater than 0');

  assertThrows_(function() {
    updateExpense({ rowNumber: 1, date: '2026-11-28', vendor: 'Test', category: cfg.CATEGORIES[0], cash: 100, bank: 0 });
  }, 'Invalid row number');

  console.log('=== ALL VALIDATION ERROR TESTS PASSED ===');
}

function testFormResponsesImportAndSkip_() {
  const tag = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  console.log('=== Starting testFormResponsesImportAndSkip_ (' + tag + ') ===');

  const cfg = getConfig_();
  const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
  let formSheet = findFormResponsesSheet_(ss, cfg.SHEET_FORM_RESPONSES);
  let createdTempSheet = false;

  if (!formSheet) {
    formSheet = ss.insertSheet(cfg.SHEET_FORM_RESPONSES);
    formSheet.getRange(1, 1, 1, 5).setValues([['Date', 'Vendor Name', 'Category', 'Cash', 'Remarks']]);
    createdTempSheet = true;
  }

  const origLastCol = formSheet.getLastColumn();
  const headers = formSheet.getRange(1, 1, 1, origLastCol).getValues()[0];
  const hadStatusCol = headers.some(function(h) {
    return String(h || '').trim().toLowerCase() === cfg.IMPORT_STATUS_HEADER.toLowerCase();
  });

  const row1 = formSheet.getLastRow() + 1;
  const row2 = row1 + 1;
  let importedEntryRow = null;

  try {
    const r1Vals = new Array(origLastCol).fill('');
    const r2Vals = new Array(origLastCol).fill('');
    r1Vals[0] = '2026-11-28';
    r2Vals[0] = '2026-11-28';
    if (origLastCol > 1) {
      r1Vals[1] = 'TEST_SKIP_' + tag;
      r2Vals[1] = 'TEST_IMPORT_' + tag;
    }
    formSheet.getRange(row1, 1, 2, origLastCol).setValues([r1Vals, r2Vals]);

    const beforeSkip=getAppData().pendingForms.items.find(function(i){return i.formRowNumber===row1;});
    dismissFormResponse(row1, beforeSkip.version);
    const afterSkip = getAppData();
    const stillThere = afterSkip.pendingForms.items.some(function(i) { return i.formRowNumber === row1; });
    assert_(!stillThere, 'Skipped row should not appear in pending queue.');
    console.log('PASS [Skip]: Form row ' + row1 + ' marked Skipped.');

    const beforeImport=getAppData().pendingForms.items.find(function(i){return i.formRowNumber===row2;});
    const afterImport = importFormResponse(row2, {
      expectedFormVersion: beforeImport.version,
      date: '2026-11-28',
      vendor: 'TEST_IMPORT_' + tag,
      category: cfg.CATEGORIES[0],
      cash: 300,
      bank: 0,
      remarks: 'Imported in test'
    });

    const imported = afterImport.expenses.find(function(e) { return e.vendor === 'TEST_IMPORT_' + tag; });
    assert_(Boolean(imported), 'Imported expense not found in Expense Entry.');
    importedEntryRow = imported.rowNumber;
    assertThrows_(function(){importFormResponse(row2,{expectedFormVersion:beforeImport.version,date:'2026-11-28',vendor:'TEST_IMPORT_'+tag,category:cfg.CATEGORIES[0],cash:300,bank:0});},'already reviewed');
    console.log('PASS [Import]: Form row ' + row2 + ' imported to row ' + importedEntryRow + '.');
    console.log('=== ALL FORM RESPONSES IMPORT & SKIP TESTS PASSED ===');
  } finally {
    if (importedEntryRow !== null) {
      try { deleteTestExpense_(importedEntryRow, tag); } catch (ignore) {}
    }
    if (createdTempSheet) {
      try { ss.deleteSheet(formSheet); } catch (ignore) {}
    } else {
      try { formSheet.deleteRows(row1, 2); } catch (ignore) {}
      if (!hadStatusCol && formSheet.getLastColumn() > origLastCol) {
        try { formSheet.deleteColumn(formSheet.getLastColumn()); } catch (ignore) {}
      }
    }
  }
}

function testPdfExport_() {
  console.log('=== Starting testPdfExport_ ===');
  const cfg = getConfig_();
  let state = getAppData();
  let tempRow = null;

  try {
    if (state.expenses.length === 0) {
      state = addExpense({
        date: '2026-11-28',
        vendor: 'TEST_PDF_TEMP',
        category: cfg.CATEGORIES[0],
        cash: 100,
        bank: 0,
        remarks: 'Temp PDF test'
      });
      tempRow = state.expenses[0].rowNumber;
    }

    const sampleMonth = state.expenses[0].monthKey;
    const pdfRes = exportExpenseViewPdf(sampleMonth, 'ALL');
    assert_(pdfRes && pdfRes.fileName.indexOf('.pdf') !== -1, 'Expected .pdf filename.');

    const pdfBytes = Utilities.base64Decode(pdfRes.base64);
    const header = Utilities.newBlob(pdfBytes.slice(0, 4)).getDataAsString();
    assert_(header === '%PDF', 'Invalid PDF header: ' + header);
    console.log('PASS [PDF Export]: ' + pdfRes.fileName + ' (' + pdfBytes.length + ' bytes).');

    assertThrows_(function() {
      exportExpenseViewPdf('1900-01', 'ALL');
    }, 'No expenses match');
    console.log('PASS [PDF Empty Filter Validation]: Rejected 1900-01 cleanly.');
    console.log('=== ALL PDF EXPORT TESTS PASSED ===');
  } finally {
    if (tempRow !== null) {
      try { deleteTestExpense_(tempRow, "TEST_PDF_TEMP"); } catch (ignore) {}
    }
  }
}

function assert_(cond, msg) {
  if (!cond) throw new Error('Assertion failed: ' + msg);
}

function assertThrows_(fn, expectedSubstr) {
  let threw = false;
  try {
    fn();
  } catch (err) {
    threw = true;
    if (expectedSubstr && String(err.message || '').indexOf(expectedSubstr) === -1) {
      throw new Error('Expected error containing "' + expectedSubstr + '", got: ' + err.message);
    }
  }
  if (!threw) {
    throw new Error('Expected function to throw "' + expectedSubstr + '", but it succeeded.');
  }
}

function deleteTestExpense_(row,tag){const e=getAppData().expenses.find(function(x){return x.rowNumber===row&&x.vendor.indexOf('TEST_')===0&&x.vendor.indexOf(tag)!==-1;});if(e)deleteExpense(row,e.version);}

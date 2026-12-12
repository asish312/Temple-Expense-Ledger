/**
 * Jagannath Temple Expense Ledger - Backend Service
 * Reads all configuration from Project Settings > Script Properties.
 */

const DEFAULT_CATEGORIES_ = [
  'Rituals & Festivals',
  'Maintenance & Construction',
  'Prasadam & Bhog',
  'Staff Honorarium',
  'Utilities'
];

/**
 * Loads configuration from Script Properties.
 * @returns {Object} Configuration object.
 * @throws {Error} If SPREADSHEET_ID is missing or invalid.
 */
function getConfig_() {
  const props = PropertiesService.getScriptProperties();
  const spreadsheetId = (props.getProperty('SPREADSHEET_ID') || '').trim();
  if (!spreadsheetId || spreadsheetId === 'YOUR_SPREADSHEET_ID_HERE') {
    throw new Error('SPREADSHEET_ID is not configured. Add it under Project Settings > Script Properties.');
  }

  const startRowRaw = parseInt(props.getProperty('DATA_START_ROW') || '6', 10);
  const dataStartRow = (!isNaN(startRowRaw) && startRowRaw >= 2) ? startRowRaw : 6;

  const categoriesRaw = (props.getProperty('CATEGORIES') || '').trim();
  const categories = categoriesRaw
    ? categoriesRaw.split(',').map(function(c) { return c.trim(); }).filter(Boolean)
    : DEFAULT_CATEGORIES_.slice();

  return {
    SPREADSHEET_ID: spreadsheetId,
    SHEET_ENTRIES: (props.getProperty('SHEET_ENTRIES') || 'Expense Entry').trim(),
    SHEET_FORM_RESPONSES: (props.getProperty('SHEET_FORM_RESPONSES') || 'Form Responses').trim(),
    IMPORT_STATUS_HEADER: (props.getProperty('IMPORT_STATUS_HEADER') || 'Import Status').trim(),
    DATA_START_ROW: dataStartRow,
    CATEGORIES: categories
  };
}

/**
 * Creates a tagged validation error so catch blocks log warnings instead of errors.
 * @param {string} message Validation message for the user.
 * @returns {Error}
 */
function validationError_(message) {
  const err = new Error(message);
  err.isValidation = true;
  return err;
}

/**
 * Logs caught errors appropriately and re-throws.
 * @param {string} fnName Name of the function.
 * @param {Error} err Caught error.
 */
function handleAndRethrow_(fnName, err) {
  if (err && err.isValidation) {
    console.warn(fnName + ' validation warning: ' + err.message);
  } else {
    console.error(fnName + ' failed:', err);
  }
  throw err;
}

/**
 * Serves the mobile-first Expense Ledger Web App.
 * @returns {HtmlOutput}
 */
function doGet() {
  try {
    const template = HtmlService.createTemplateFromFile('Index');
    return template.evaluate()
      .setTitle('Jagannath Temple Expense Ledger')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    console.error('doGet failed:', err);
    const safeMsg = escapeHtml_(err && err.message ? err.message : 'Unable to load application.');
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><body style="font-family:sans-serif;padding:24px;background:#0b1120;color:#f8fafc;">' +
      '<h2>Jagannath Temple Expense Ledger</h2>' +
      '<p style="color:#f87171;">Failed to render application: ' + safeMsg + '</p>' +
      '</body></html>'
    ).setTitle('Error - Jagannath Temple Expense Ledger');
  }
}

/**
 * Loads all expenses, pending Form Responses, KPIs, and analytics breakdowns.
 * @returns {Object} Application state payload.
 */
function getAppData() {
  try {
    const cfg = getConfig_();
    const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
    const entrySheet = getRequiredSheet_(ss, cfg.SHEET_ENTRIES);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();

    const expenses = readExpenses_(entrySheet, cfg.DATA_START_ROW, tz);
    const pendingForms = readPendingForms_(ss, cfg, tz);
    const analytics = computeAnalytics_(expenses, cfg.CATEGORIES);

    const syncedAt = Utilities.formatDate(new Date(), tz, 'hh:mm a');
    console.log('getAppData: Loaded ' + expenses.length + ' expenses and ' + pendingForms.items.length + ' pending bills.');

    return {
      expenses: expenses,
      pendingForms: pendingForms,
      summary: analytics.summary,
      monthlyBreakdown: analytics.monthlyBreakdown,
      categoryBreakdown: analytics.categoryBreakdown,
      categories: cfg.CATEGORIES,
      dataHealth: { totalMismatchCount: expenses.filter(function(e){return e.totalMismatch;}).length, unknownDateCount: expenses.filter(function(e){return !e.date;}).length, blockedImports: pendingForms.items.filter(function(e){return e.blocked;}).length },
      syncedAt: syncedAt
    };
  } catch (err) {
    handleAndRethrow_('getAppData', err);
  }
}

/**
 * Adds a new expense row to the Expense Entry sheet.
 * @param {Object} payload Expense fields.
 * @returns {Object} Updated app state.
 */
function addExpense(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const cfg = getConfig_();
    const clean = validatePayload_(payload, cfg.CATEGORIES);
    const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
    const sheet = getRequiredSheet_(ss, cfg.SHEET_ENTRIES);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();

    appendExpenseRow_(sheet, cfg.DATA_START_ROW, clean, tz);
    SpreadsheetApp.flush();
    return getAppData();
  } catch (err) {
    handleAndRethrow_('addExpense', err);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Updates an existing expense row in the Expense Entry sheet.
 * @param {Object} payload Expense fields including rowNumber.
 * @returns {Object} Updated app state.
 */
function updateExpense(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const cfg = getConfig_();
    const rowNumber = Number(payload && payload.rowNumber);
    const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
    const sheet = getRequiredSheet_(ss, cfg.SHEET_ENTRIES);
    const lastRow = sheet.getLastRow();

    if (!Number.isInteger(rowNumber) || rowNumber < cfg.DATA_START_ROW || rowNumber > lastRow) {
      throw validationError_('Invalid row number for update.');
    }

    const clean = validatePayload_(payload, cfg.CATEGORIES);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const dateObj = parseIsoDate_(clean.date, tz);

    assertExpenseVersion_(sheet, rowNumber, payload.expectedVersion);
    const existingSlNo = sheet.getRange(rowNumber, 1).getValue();
    const slNo = existingSlNo ? Number(existingSlNo) : (rowNumber - cfg.DATA_START_ROW + 1);

    sheet.getRange(rowNumber, 1, 1, 6).setValues([[
      slNo,
      dateObj,
      safeCellText_(clean.vendor),
      safeCellText_(clean.category),
      clean.cash,
      clean.bank
    ]]);
    sheet.getRange(rowNumber, 7).setFormula('=E' + rowNumber + '+F' + rowNumber);
    sheet.getRange(rowNumber, 8).setValue(safeCellText_(clean.remarks));

    console.log('updateExpense: Updated expense at row ' + rowNumber + '.');
    SpreadsheetApp.flush();
    return getAppData();
  } catch (err) {
    handleAndRethrow_('updateExpense', err);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Deletes an expense row and renumbers Sl No sequentially from the deleted row downward.
 * @param {number} rowNumber Sheet row index to delete.
 * @returns {Object} Updated app state.
 */
function deleteExpense(rowNumber, expectedVersion) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const cfg = getConfig_();
    const targetRow = Number(rowNumber);
    const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
    const sheet = getRequiredSheet_(ss, cfg.SHEET_ENTRIES);
    const lastRow = sheet.getLastRow();

    if (!Number.isInteger(targetRow) || targetRow < cfg.DATA_START_ROW || targetRow > lastRow) {
      throw validationError_('Invalid row number for deletion.');
    }

    assertExpenseVersion_(sheet, targetRow, expectedVersion);
    sheet.deleteRow(targetRow);
    renumberExpenseRows_(sheet, cfg.DATA_START_ROW, targetRow);

    console.log('deleteExpense: Deleted expense at row ' + targetRow + '.');
    SpreadsheetApp.flush();
    return getAppData();
  } catch (err) {
    handleAndRethrow_('deleteExpense', err);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Imports a pending Form Responses row into Expense Entry and marks it Imported.
 * @param {number} formRowNumber Row number in Form Responses sheet.
 * @param {Object} payload Reviewed expense payload.
 * @returns {Object} Updated app state.
 */
function importFormResponse(formRowNumber, payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const cfg = getConfig_();
    const targetFormRow = Number(formRowNumber);
    const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
    const formSheet = findFormResponsesSheet_(ss, cfg.SHEET_FORM_RESPONSES);

    if (!formSheet) {
      throw validationError_('Form Responses sheet "' + cfg.SHEET_FORM_RESPONSES + '" was not found.');
    }
    if (!Number.isInteger(targetFormRow) || targetFormRow < 2 || targetFormRow > formSheet.getLastRow()) {
      throw validationError_('Invalid Form Responses row number.');
    }

    const clean = validatePayload_(payload, cfg.CATEGORIES);
    const entrySheet = getRequiredSheet_(ss, cfg.SHEET_ENTRIES);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();

    assertPendingVersion_(ss, cfg, tz, targetFormRow, payload.expectedFormVersion);
    const statusCol = ensureImportStatusColumn_(formSheet, cfg.IMPORT_STATUS_HEADER);
    // Reserve before writing. If any subsequent step fails, leave blocked for manual reconciliation.
    formSheet.getRange(targetFormRow, statusCol).setValue('Importing');
    SpreadsheetApp.flush();
    appendExpenseRow_(entrySheet, cfg.DATA_START_ROW, clean, tz);
    SpreadsheetApp.flush();
    formSheet.getRange(targetFormRow, statusCol).setValue('Imported');

    console.log('importFormResponse: Imported Form Responses row ' + targetFormRow + ' into ' + cfg.SHEET_ENTRIES + '.');
    SpreadsheetApp.flush();
    return getAppData();
  } catch (err) {
    handleAndRethrow_('importFormResponse', err);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Marks a pending Form Responses row as Skipped without adding to Expense Entry.
 * @param {number} formRowNumber Row number in Form Responses sheet.
 * @returns {Object} Updated app state.
 */
function dismissFormResponse(formRowNumber, expectedFormVersion) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const cfg = getConfig_();
    const targetFormRow = Number(formRowNumber);
    const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
    const formSheet = findFormResponsesSheet_(ss, cfg.SHEET_FORM_RESPONSES);

    if (!formSheet) {
      throw validationError_('Form Responses sheet "' + cfg.SHEET_FORM_RESPONSES + '" was not found.');
    }
    if (!Number.isInteger(targetFormRow) || targetFormRow < 2 || targetFormRow > formSheet.getLastRow()) {
      throw validationError_('Invalid Form Responses row number.');
    }

    assertPendingVersion_(ss, cfg, ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone(), targetFormRow, expectedFormVersion);
    const statusCol = ensureImportStatusColumn_(formSheet, cfg.IMPORT_STATUS_HEADER);
    formSheet.getRange(targetFormRow, statusCol).setValue('Skipped');

    console.log('dismissFormResponse: Skipped Form Responses row ' + targetFormRow + '.');
    SpreadsheetApp.flush();
    return getAppData();
  } catch (err) {
    handleAndRethrow_('dismissFormResponse', err);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/**
 * Generates a monthly PDF statement for the Monthly View tab.
 * @param {string} monthKey 'YYYY-MM' or 'ALL'.
 * @param {string} categoryFilter Category name or 'ALL'.
 * @returns {Object} { fileName, mimeType, base64 }
 */
function exportExpenseViewPdf(monthKey, categoryFilter) {
  try {
    const cfg = getConfig_();
    const ss = SpreadsheetApp.openById(cfg.SPREADSHEET_ID);
    const entrySheet = getRequiredSheet_(ss, cfg.SHEET_ENTRIES);
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const allExpenses = readExpenses_(entrySheet, cfg.DATA_START_ROW, tz);

    const targetMonth = (monthKey || 'ALL').trim();
    const targetCat = (categoryFilter || 'ALL').trim();

    const filtered = allExpenses.filter(function(item) {
      const matchMonth = (targetMonth === 'ALL') || (item.monthKey === targetMonth);
      const matchCat = (targetCat === 'ALL') || (item.category === targetCat);
      return matchMonth && matchCat;
    }).sort(function(a, b) {
      return a.slNo - b.slNo;
    });

    if (filtered.length === 0) {
      throw validationError_('No expenses match the selected month and category.');
    }

    let totalCash = 0;
    let totalBank = 0;
    let grandTotal = 0;
    filtered.forEach(function(item) {
      totalCash += item.cash;
      totalBank += item.bank;
      grandTotal += item.total;
    });

    const periodLabel = (targetMonth === 'ALL') ? 'All Months' : formatMonthLabel_(targetMonth);
    const catLabel = (targetCat === 'ALL') ? 'All Categories' : targetCat;
    const generatedAt = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, hh:mm a');

    const rowsHtml = filtered.map(function(item) {
      return '<tr>' +
        '<td class="num">' + item.slNo + '</td>' +
        '<td>' + escapeHtml_(item.date) + '</td>' +
        '<td>' + escapeHtml_(item.vendor) + '</td>' +
        '<td>' + escapeHtml_(item.category) + '</td>' +
        '<td class="num">' + formatInr_(item.cash) + '</td>' +
        '<td class="num">' + formatInr_(item.bank) + '</td>' +
        '<td class="num bold">' + formatInr_(item.total) + '</td>' +
        '<td>' + escapeHtml_(item.remarks || '-') + '</td>' +
      '</tr>';
    }).join('');

    const html =
      '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
      '@page { size: A4 portrait; margin: 14mm 12mm; }' +
      'body { font-family: Arial, Helvetica, sans-serif; color: #0f172a; font-size: 10.5px; margin: 0; }' +
      '.header { border-bottom: 2px solid #0f172a; padding-bottom: 8px; margin-bottom: 12px; }' +
      '.title { font-size: 16px; font-weight: bold; margin: 0 0 4px 0; }' +
      '.meta { font-size: 10px; color: #475569; margin: 0; }' +
      '.kpi-row { width: 100%; border-collapse: collapse; margin-bottom: 12px; }' +
      '.kpi-cell { border: 1px solid #cbd5e1; padding: 7px 9px; background: #f8fafc; width: 25%; }' +
      '.kpi-label { font-size: 9px; text-transform: uppercase; color: #64748b; margin-bottom: 2px; }' +
      '.kpi-val { font-size: 13px; font-weight: bold; color: #0f172a; }' +
      'table.ledger { width: 100%; border-collapse: collapse; table-layout: fixed; }' +
      'table.ledger thead { display: table-header-group; }' +
      'table.ledger tr { page-break-inside: avoid; }' +
      'table.ledger th { background: #1e293b; color: #ffffff; text-align: left; padding: 6px 5px; font-size: 9.5px; border: 1px solid #1e293b; }' +
      'table.ledger td { padding: 5px; border: 1px solid #cbd5e1; vertical-align: top; word-wrap: break-word; }' +
      'table.ledger th.num, table.ledger td.num { text-align: right; }' +
      '.bold { font-weight: bold; }' +
      '.total-row td { background: #e2e8f0; font-weight: bold; border-top: 2px solid #0f172a; }' +
      '</style></head><body>' +
      '<div class="header">' +
        '<div class="title">Jagannath Temple Expense Ledger</div>' +
        '<p class="meta">Calculated totals use cash + bank. Stored total discrepancies in this statement: ' + filtered.filter(function(e){return e.totalMismatch;}).length + '.</p>' +
        '<p class="meta">Period: ' + escapeHtml_(periodLabel) + ' &nbsp;|&nbsp; Category: ' + escapeHtml_(catLabel) + ' &nbsp;|&nbsp; Generated: ' + escapeHtml_(generatedAt) + '</p>' +
      '</div>' +
      '<table class="kpi-row"><tr>' +
        '<td class="kpi-cell"><div class="kpi-label">Total Expenses</div><div class="kpi-val">Rs. ' + formatInr_(grandTotal) + '</div></td>' +
        '<td class="kpi-cell"><div class="kpi-label">Cash Paid</div><div class="kpi-val">Rs. ' + formatInr_(totalCash) + '</div></td>' +
        '<td class="kpi-cell"><div class="kpi-label">Bank / UPI Paid</div><div class="kpi-val">Rs. ' + formatInr_(totalBank) + '</div></td>' +
        '<td class="kpi-cell"><div class="kpi-label">Vouchers</div><div class="kpi-val">' + filtered.length + '</div></td>' +
      '</tr></table>' +
      '<table class="ledger">' +
        '<thead><tr>' +
          '<th class="num" style="width:6%;">Sl</th>' +
          '<th style="width:12%;">Date</th>' +
          '<th style="width:22%;">Vendor / Particulars</th>' +
          '<th style="width:17%;">Category</th>' +
          '<th class="num" style="width:10%;">Cash</th>' +
          '<th class="num" style="width:10%;">Bank/UPI</th>' +
          '<th class="num" style="width:11%;">Total (Rs.)</th>' +
          '<th style="width:12%;">Remarks</th>' +
        '</tr></thead>' +
        '<tbody>' + rowsHtml + '</tbody>' +
        '<tfoot><tr class="total-row">' +
          '<td colspan="4">TOTAL (' + filtered.length + ' Vouchers)</td>' +
          '<td class="num">' + formatInr_(totalCash) + '</td>' +
          '<td class="num">' + formatInr_(totalBank) + '</td>' +
          '<td class="num">' + formatInr_(grandTotal) + '</td>' +
          '<td></td>' +
        '</tr></tfoot>' +
      '</table></body></html>';

    const pdfBlob = Utilities.newBlob(html, 'text/html', 'Expense_Summary.html').getAs('application/pdf');
    const safePeriod = targetMonth === 'ALL' ? 'All' : targetMonth;
    const fileName = 'Expense_Summary_' + safePeriod + '.pdf';

    console.log('exportExpenseViewPdf: Generated ' + fileName + ' with ' + filtered.length + ' rows.');
    return {
      fileName: fileName,
      mimeType: 'application/pdf',
      base64: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    handleAndRethrow_('exportExpenseViewPdf', err);
  }
}

/* ==================== INTERNAL HELPERS ==================== */

function getRequiredSheet_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    const available = ss.getSheets().map(function(s) { return s.getName(); }).join(', ');
    throw new Error('Sheet "' + sheetName + '" not found. Available: ' + available);
  }
  return sheet;
}

function findFormResponsesSheet_(ss, configuredName) {
  const exact = ss.getSheetByName(configuredName);
  if (exact) return exact;
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toLowerCase().indexOf(configuredName.toLowerCase()) === 0) {
      return sheets[i];
    }
  }
  return null;
}

function readExpenses_(sheet, dataStartRow, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < dataStartRow) return [];

  const numRows = lastRow - dataStartRow + 1;
  const values = sheet.getRange(dataStartRow, 1, numRows, 8).getValues();
  const expenses = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const rowNumber = dataStartRow + i;
    const rawDate = r[1];
    const vendor = String(r[2] || '').trim();
    const cash = parseAmount_(r[4]);
    const bank = parseAmount_(r[5]);

    if (!rawDate && !vendor && cash === 0 && bank === 0) {
      continue;
    }

    const isoDate = normalizeDate_(rawDate, tz, rowNumber);
    const monthKey = isoDate ? isoDate.substring(0, 7) : 'Unknown';
    const total = roundMoney_(cash + bank);
    const totalMismatch = r[6] !== '' && r[6] !== null && (parseAmount_(r[6]) !== total || !Number.isFinite(Number(r[6])));

    expenses.push({
      rowNumber: rowNumber,
      version: rowVersion_(r),
      totalMismatch: totalMismatch,
      slNo: Number(r[0]) || (i + 1),
      date: isoDate,
      monthKey: monthKey,
      monthLabel: monthKey !== 'Unknown' ? formatMonthLabel_(monthKey) : 'Unknown Month',
      vendor: vendor || 'Unspecified Vendor',
      category: String(r[3] || '').trim() || 'General',
      cash: cash,
      bank: bank,
      total: total,
      remarks: String(r[7] || '').trim()
    });
  }

  return expenses;
}

function readPendingForms_(ss, cfg, tz) {
  const formSheet = findFormResponsesSheet_(ss, cfg.SHEET_FORM_RESPONSES);
  if (!formSheet) {
    console.warn('Form Responses sheet "' + cfg.SHEET_FORM_RESPONSES + '" not found. Pending queue empty.');
    return { sheetFound: false, items: [] };
  }

  const lastRow = formSheet.getLastRow();
  const lastCol = formSheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) {
    return { sheetFound: true, items: [] };
  }

  const data = formSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0].map(function(h) { return String(h || '').trim(); });
  let statusColIdx = -1;

  for (let c = 0; c < headers.length; c++) {
    if (headers[c].toLowerCase() === cfg.IMPORT_STATUS_HEADER.toLowerCase()) {
      statusColIdx = c;
      break;
    }
  }

  const items = [];
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const status = statusColIdx >= 0 ? String(row[statusColIdx] || '').trim().toLowerCase() : '';
    if (status === 'imported' || status === 'skipped') continue;

    let hasContent = false;
    const fields = [];
    for (let c = 0; c < headers.length; c++) {
      if (c === statusColIdx) continue;
      const val = row[c];
      const strVal = (val instanceof Date)
        ? Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm')
        : String(val === null || val === undefined ? '' : val).trim();
      if (strVal) hasContent = true;
      if (headers[c]) {
        fields.push({ label: headers[c], value: strVal || '-' });
      }
    }

    if (!hasContent) continue;

    const prefill = mapFormRowToExpense_(headers, row, tz, cfg.CATEGORIES);
    items.push({
      formRowNumber: r + 1,
      version: rowVersion_(row.filter(function(_,i){return i !== statusColIdx;})),
      blocked: Boolean(status && status !== 'pending'),
      fields: fields,
      prefill: prefill
    });
  }

  return { sheetFound: true, items: items };
}

function mapFormRowToExpense_(headers, row, tz, categories) {
  let dateStr = '';
  let vendor = '';
  let category = '';
  let cash = 0;
  let bank = 0;
  let genericAmount = 0;
  let modeHint = '';
  let remarks = '';

  for (let c = 0; c < headers.length; c++) {
    const h = headers[c].toLowerCase();
    const raw = row[c];
    if (raw === '' || raw === null || raw === undefined) continue;

    if (h.indexOf('date') !== -1 || h.indexOf('timestamp') !== -1) {
      const parsed = normalizeDate_(raw, tz);
      if (parsed) dateStr = parsed;
    } else if (h.indexOf('vendor') !== -1 || h.indexOf('payee') !== -1 || h.indexOf('particular') !== -1 || h.indexOf('description') !== -1 || h.indexOf('name') !== -1) {
      vendor = vendor ? (vendor + ' - ' + String(raw).trim()) : String(raw).trim();
    } else if (h.indexOf('category') !== -1 || h.indexOf('head') !== -1 || h.indexOf('type') !== -1) {
      const val = String(raw).trim();
      const matched = categories.find(function(cat) {
        return cat.toLowerCase() === val.toLowerCase();
      });
      category = matched || '';
    } else if (h.indexOf('cash') !== -1) {
      cash = parseAmount_(raw);
    } else if (h.indexOf('bank') !== -1 || h.indexOf('upi') !== -1 || h.indexOf('online') !== -1 || h.indexOf('neft') !== -1) {
      bank = parseAmount_(raw);
    } else if (h.indexOf('mode') !== -1 || h.indexOf('payment') !== -1) {
      modeHint = String(raw).toLowerCase();
    } else if (h.indexOf('amount') !== -1 || h.indexOf('total') !== -1 || h.indexOf('rs') !== -1) {
      genericAmount = parseAmount_(raw);
    } else if (h.indexOf('remark') !== -1 || h.indexOf('note') !== -1 || h.indexOf('bill') !== -1 || h.indexOf('voucher') !== -1) {
      remarks = remarks ? (remarks + '; ' + String(raw).trim()) : String(raw).trim();
    }
  }

  if (cash === 0 && bank === 0 && genericAmount > 0) {
    if (modeHint.indexOf('bank') !== -1 || modeHint.indexOf('upi') !== -1 || modeHint.indexOf('online') !== -1) {
      bank = genericAmount;
    } else if (modeHint.indexOf('cash') !== -1) {
      cash = genericAmount;
    } // Unknown mode: leave both amounts blank for human review.
  }

  return {
    date: dateStr,
    vendor: vendor,
    category: category,
    cash: cash,
    bank: bank,
    remarks: remarks
  };
}

function ensureImportStatusColumn_(formSheet, headerName) {
  const lastCol = Math.max(formSheet.getLastColumn(), 1);
  const headers = formSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (let c = 0; c < headers.length; c++) {
    if (String(headers[c] || '').trim().toLowerCase() === headerName.toLowerCase()) {
      return c + 1;
    }
  }
  const newCol = lastCol + 1;
  formSheet.getRange(1, newCol).setValue(headerName);
  return newCol;
}

function appendExpenseRow_(sheet, dataStartRow, clean, tz) {
  const lastRow = sheet.getLastRow();
  const targetRow = (lastRow >= dataStartRow) ? (lastRow + 1) : dataStartRow;
  const slNo = targetRow - dataStartRow + 1;
  const dateObj = parseIsoDate_(clean.date, tz);

  sheet.getRange(targetRow, 1, 1, 6).setValues([[
    slNo,
    dateObj,
    safeCellText_(clean.vendor),
    safeCellText_(clean.category),
    clean.cash,
    clean.bank
  ]]);
  sheet.getRange(targetRow, 7).setFormula('=E' + targetRow + '+F' + targetRow);
  sheet.getRange(targetRow, 8).setValue(safeCellText_(clean.remarks));

  console.log('appendExpenseRow_: Added expense Sl No ' + slNo + ' at row ' + targetRow + '.');
}

function renumberExpenseRows_(sheet, dataStartRow, startRow) {
  const lastRow = sheet.getLastRow();
  const fromRow = Math.max(dataStartRow, startRow || dataStartRow);
  if (lastRow < fromRow) return;

  const numRows = lastRow - fromRow + 1;
  const rowData = sheet.getRange(fromRow, 1, numRows, 6).getValues();
  const slValues = [];
  for (let i = 0; i < numRows; i++) {
    const r = fromRow + i;
    const hasData = Boolean(
      rowData[i][1] ||
      String(rowData[i][2] || '').trim() ||
      parseAmount_(rowData[i][4]) !== 0 ||
      parseAmount_(rowData[i][5]) !== 0
    );
    slValues.push([hasData ? (r - dataStartRow + 1) : rowData[i][0]]);
  }
  sheet.getRange(fromRow, 1, numRows, 1).setValues(slValues);
}

function validatePayload_(payload, categories) {
  if (!payload || typeof payload !== 'object') {
    throw validationError_('Expense payload is missing.');
  }

  const dateStr = String(payload.date || '').trim();
  if (!isValidIsoDate_(dateStr)) {
    throw validationError_('Please enter a valid date (YYYY-MM-DD).');
  }

  const vendor = String(payload.vendor || '').trim();
  if (!vendor) {
    throw validationError_('Vendor / Particulars is required.');
  }

  if (vendor.length > 200) throw validationError_('Vendor must be at most 200 characters.');
  const cash = validateAmount_(payload.cash);
  const bank = validateAmount_(payload.bank);
  if (cash < 0 || bank < 0) {
    throw validationError_('Amounts cannot be negative.');
  }
  if (cash + bank <= 0) {
    throw validationError_('Enter a Cash or Bank/UPI amount greater than 0.');
  }

  const category = String(payload.category || '').trim();
  if (!categories.includes(category)) throw validationError_('Choose a configured category.');
  const remarks = String(payload.remarks || '').trim();
  if (remarks.length > 500) throw validationError_('Remarks must be at most 500 characters.');

  return {
    date: dateStr,
    vendor: vendor,
    category: category,
    cash: cash,
    bank: bank,
    remarks: remarks
  };
}

function computeAnalytics_(expenses, configuredCategories) {
  let totalCash = 0;
  let totalBank = 0;
  let totalExpenses = 0;

  const monthMap = Object.create(null);
  const categoryMap = Object.create(null);

  configuredCategories.forEach(function(cat) {
    categoryMap[cat] = { category: cat, count: 0, cash: 0, bank: 0, total: 0 };
  });

  expenses.forEach(function(item) {
    totalCash += item.cash;
    totalBank += item.bank;
    totalExpenses += item.total;

    if (!monthMap[item.monthKey]) {
      monthMap[item.monthKey] = {
        monthKey: item.monthKey,
        monthLabel: item.monthLabel,
        count: 0,
        cash: 0,
        bank: 0,
        total: 0
      };
    }
    monthMap[item.monthKey].count += 1;
    monthMap[item.monthKey].cash += item.cash;
    monthMap[item.monthKey].bank += item.bank;
    monthMap[item.monthKey].total += item.total;

    if (!categoryMap[item.category]) {
      categoryMap[item.category] = { category: item.category, count: 0, cash: 0, bank: 0, total: 0 };
    }
    categoryMap[item.category].count += 1;
    categoryMap[item.category].cash += item.cash;
    categoryMap[item.category].bank += item.bank;
    categoryMap[item.category].total += item.total;
  });

  const monthlyBreakdown = Object.keys(monthMap).sort().map(function(k) {
    return monthMap[k];
  });

  const categoryBreakdown = Object.keys(categoryMap).map(function(k) {
    return categoryMap[k];
  }).filter(function(c) {
    return c.count > 0 || c.total > 0;
  }).sort(function(a, b) {
    return b.total - a.total;
  });

  return {
    summary: {
      totalExpenses: roundMoney_(totalExpenses),
      totalCash: roundMoney_(totalCash),
      totalBank: roundMoney_(totalBank),
      voucherCount: expenses.length
    },
    monthlyBreakdown: monthlyBreakdown,
    categoryBreakdown: categoryBreakdown
  };
}

function parseAmount_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : Math.round(val * 100) / 100;
  const cleaned = String(val || '').replace(/[^0-9.-]/g, '');
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : Math.round(num * 100) / 100;
}

function normalizeDate_(val, tz, rowNumber) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const str = String(val || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return isValidIsoDate_(str.substring(0, 10)) ? str.substring(0, 10) : '';
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, tz, 'yyyy-MM-dd');
  }
  if (rowNumber) {
    console.warn('Unrecognized date at row ' + rowNumber + ': ' + str);
  }
  return '';
}

function parseIsoDate_(isoStr, tz) {
  const parts = isoStr.split('-');
  const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
  return d;
}

function formatMonthLabel_(monthKey) {
  const parts = monthKey.split('-');
  if (parts.length !== 2) return monthKey;
  const months = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];
  const mIdx = parseInt(parts[1], 10) - 1;
  return (months[mIdx] || parts[1]) + ' ' + parts[0];
}

function formatInr_(num) {
  return Number(num || 0).toLocaleString('en-IN', {maximumFractionDigits: 2});
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

// A revision identifies the exact contents that the operator reviewed; it is not a permanent ID.
function rowVersion_(cells) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(cells), Utilities.Charset.UTF_8).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
}
function assertExpenseVersion_(sheet, row, expected) {
  const cells=sheet.getRange(row,1,1,8).getValues()[0];
  if (!expected || rowVersion_(cells) !== expected || (!cells[1] && !cells[2])) throw validationError_('Expense changed or moved. Refresh and review before retrying.');
}
function assertPendingVersion_(ss,cfg,tz,row,expected) {
  const item=readPendingForms_(ss,cfg,tz).items.find(function(i){return i.formRowNumber===row;});
  if(!item || item.blocked || !expected || item.version!==expected) throw validationError_('Bill already reviewed, changed, or blocked. Refresh and reconcile before retrying.');
}
function safeCellText_(text) {return /^[=+@-]/.test(String(text).trim()) ? "'"+text : text;}
function roundMoney_(n){return Math.round((n+Number.EPSILON)*100)/100;}
function validateAmount_(raw){
  if(raw==null || raw==='')return 0;
  if(typeof raw!=='number' && (typeof raw!=='string' || !/^\d+(?:\.\d{1,2})?$/.test(raw.trim())))throw validationError_('Enter a valid amount with at most two decimal places.');
  const n=Number(raw);if(!Number.isFinite(n)||n<0||n>1e12||Math.abs(n-roundMoney_(n))>1e-8)throw validationError_('Enter a valid non-negative amount with at most two decimal places.');return roundMoney_(n);
}
function isValidIsoDate_(s){
  if(!/^\d{4}-\d{2}-\d{2}$/.test(s))return false;
  const time=Date.parse(s+'T00:00:00Z');return Number.isFinite(time)&&new Date(time).toISOString().slice(0,10)===s;
}

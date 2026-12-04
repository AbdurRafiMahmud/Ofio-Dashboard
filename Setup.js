/**
 * Build Step 1: Initialize all workbook tabs, headers, frozen rows,
 * dropdown validations, and date/number formats defined in CLAUDE.md.
 *
 * Existing tabs that already contain any data are left completely untouched.
 */

var CURRENCY_LIST = ['RMB', 'USD', 'BDT'];
var SALE_STATUS_LIST = ['Delivered', 'Returned', 'Pending', 'Refunded'];
var PAYMENT_METHOD_LIST = ['bKash', 'Cash', 'Courier'];
var NOTE_COLOR_LIST = ['Neutral', 'Amber', 'Red', 'Blue', 'Green'];
var JACK_TYPE_LIST = ['None', 'Wireless', '3.5mm', 'Lightning', 'Type-C'];

var FORMATS = {
  DATE: 'yyyy-mm-dd',
  INTEGER: '#,##0',
  MONEY: '#,##0.00',
  FX_RATE: '0.0000'
};

/**
 * Entry point to create and configure missing or empty tabs.
 * Safe to re-run: any existing tab with data is skipped.
 */
function setupTabs() {
  var ss = typeof getTargetSpreadsheet_ === 'function'
    ? getTargetSpreadsheet_()
    : SpreadsheetApp.getActiveSpreadsheet();
  var tabSpecs = getTabSpecs_();

  // Pass 1: Ensure every tab exists and record which ones are safe to initialize.
  var sheetsToInit = [];
  for (var i = 0; i < tabSpecs.length; i++) {
    var spec = tabSpecs[i];
    var sheet = ss.getSheetByName(spec.name);

    if (!sheet) {
      sheet = ss.insertSheet(spec.name);
      sheetsToInit.push({ sheet: sheet, spec: spec, created: true });
    } else if (!hasExistingData_(sheet)) {
      sheetsToInit.push({ sheet: sheet, spec: spec, created: false });
    } else {
      ensureMissingColumns_(sheet, spec);
      Logger.log('Verified existing tab with data: ' + spec.name);
    }
  }

  // Pass 2: Configure only newly created or completely empty tabs.
  var settingsSheet = ss.getSheetByName('Settings');
  for (var j = 0; j < sheetsToInit.length; j++) {
    var item = sheetsToInit[j];
    initializeTab_(item.sheet, item.spec, settingsSheet);
    Logger.log((item.created ? 'Created' : 'Initialized empty') + ' tab: ' + item.spec.name);
  }
  ensureSettingsSeedKeys_(settingsSheet);
}

/**
 * Non-destructively appends any new header columns to an existing populated tab.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object} spec
 */
function ensureMissingColumns_(sheet, spec) {
  if (!spec.headers || spec.headers.length === 0) return;
  var existingCols = sheet.getLastColumn();
  if (existingCols < spec.headers.length) {
    var missingCount = spec.headers.length - existingCols;
    var missingHeaders = spec.headers.slice(existingCols);
    var range = sheet.getRange(1, existingCols + 1, 1, missingCount);
    range.setValues([missingHeaders]);
    range.setFontWeight('bold');
    range.setBackground('#f3f4f6');
    range.setVerticalAlignment('middle');
  }
  if (spec.validations) {
    var settingsSheet = sheet.getParent().getSheetByName('Settings');
    var rowCount = Math.max(sheet.getMaxRows() - 1, 1);
    applyValidations_(sheet, spec.validations, rowCount, settingsSheet);
  }
}

/**
 * Ensures new Settings opening-balance keys exist in Settings!C:D without overwriting existing values.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} settingsSheet
 */
function ensureSettingsSeedKeys_(settingsSheet) {
  if (!settingsSheet) return;
  var requiredKeys = [
    ['Low Stock Threshold', 10],
    ['Alert Email', ''],
    ['Opening Cash (BDT)', 0],
    ['Opening bKash (BDT)', 0],
    ['Opening RMB', 0],
    ['Opening RMB Rate', 17.5]
  ];
  var existing = {};
  var lastRow = settingsSheet.getLastRow();
  if (lastRow >= 2) {
    var keys = settingsSheet.getRange(2, 3, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      var k = String(keys[i][0] || '').trim().toLowerCase();
      if (k) existing[k] = true;
    }
  }
  var nextRow = Math.max(lastRow + 1, 2);
  for (var j = 0; j < requiredKeys.length; j++) {
    var reqKey = requiredKeys[j][0];
    if (!existing[reqKey.toLowerCase()]) {
      settingsSheet.getRange(nextRow, 3, 1, 2).setValues([[reqKey, requiredKeys[j][1]]]);
      nextRow += 1;
    }
  }
}

/**
 * Returns true if the sheet already contains any values or formulas.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {boolean}
 */
function hasExistingData_(sheet) {
  return sheet.getLastRow() > 0 || sheet.getLastColumn() > 0;
}

/**
 * Populates row 1 headers, freezes row 1, and applies formats, validations,
 * and optional seed rows on an empty sheet.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object} spec
 * @param {GoogleAppsScript.Spreadsheet.Sheet} settingsSheet
 */
function initializeTab_(sheet, spec, settingsSheet) {
  var headers = spec.headers;
  if (headers && headers.length > 0) {
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#f3f4f6');
    headerRange.setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
  }

  if (spec.seedRows && spec.seedRows.length > 0) {
    sheet.getRange(2, 1, spec.seedRows.length, spec.seedRows[0].length)
      .setValues(spec.seedRows);
  }

  var dataRowCount = Math.max(sheet.getMaxRows() - 1, 1);

  if (spec.formats) {
    applyColumnFormats_(sheet, spec.formats, dataRowCount);
  }

  if (spec.validations) {
    applyValidations_(sheet, spec.validations, dataRowCount, settingsSheet);
  }

  if (headers && headers.length > 0) {
    sheet.autoResizeColumns(1, headers.length);
  }
}

/**
 * Applies number or date formatting to specified 1-based columns from row 2 downward.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object.<number, string>} formats Map of 1-based column index to format string.
 * @param {number} rowCount
 */
function applyColumnFormats_(sheet, formats, rowCount) {
  var cols = Object.keys(formats);
  for (var i = 0; i < cols.length; i++) {
    var col = Number(cols[i]);
    sheet.getRange(2, col, rowCount, 1).setNumberFormat(formats[cols[i]]);
  }
}

/**
 * Applies dropdown data validation rules to specified 1-based columns from row 2 downward.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Array.<Object>} validations
 * @param {number} rowCount
 * @param {GoogleAppsScript.Spreadsheet.Sheet} settingsSheet
 */
function applyValidations_(sheet, validations, rowCount, settingsSheet) {
  for (var i = 0; i < validations.length; i++) {
    var v = validations[i];
    var builder = SpreadsheetApp.newDataValidation().setAllowInvalid(false);

    if (v.type === 'list') {
      builder.requireValueInList(v.values, true);
    } else if (v.type === 'settingsRange') {
      if (!settingsSheet) {
        continue;
      }
      var sourceRange = settingsSheet.getRange(v.a1Range);
      builder.requireValueInRange(sourceRange, true);
    } else {
      continue;
    }

    sheet.getRange(2, v.col, rowCount, 1).setDataValidation(builder.build());
  }
}

/**
 * Declarative specification of all input and output tabs from CLAUDE.md.
 *
 * @return {Array.<Object>}
 */
function getTabSpecs_() {
  return [
    {
      name: 'Settings',
      headers: ['Product Categories', 'Expense Categories', 'Setting Key', 'Setting Value'],
      seedRows: [
        ['', '', 'Low Stock Threshold', 10],
        ['', '', 'Alert Email', ''],
        ['', '', 'Opening Cash (BDT)', 0],
        ['', '', 'Opening bKash (BDT)', 0],
        ['', '', 'Opening RMB', 0],
        ['', '', 'Opening RMB Rate', 17.5]
      ]
    },
    {
      name: 'Products',
      headers: [
        'SKU',
        'Product Name',
        'Category',
        'Status',
        'Selling Price',
        'Colors',
        'Jack Type',
        'Opening Stock',
        'Opening Cost/Unit'
      ],
      formats: {
        5: FORMATS.MONEY,
        8: FORMATS.INTEGER,
        9: FORMATS.MONEY
      },
      validations: [
        { col: 3, type: 'settingsRange', a1Range: 'A2:A' },
        { col: 7, type: 'list', values: JACK_TYPE_LIST }
      ]
    },
    {
      name: 'Purchases',
      headers: [
        'Date',
        'SKU',
        'Qty',
        'Buying Price',
        'Currency',
        'Shipment Cost',
        'China Local Courier',
        'BD Courier Charge',
        'Other Expenses',
        'FX Rate Used',
        'Total Cost BDT',
        'Landed Cost/Unit',
        'Color'
      ],
      formats: {
        1: FORMATS.DATE,
        3: FORMATS.INTEGER,
        4: FORMATS.MONEY,
        6: FORMATS.MONEY,
        7: FORMATS.MONEY,
        8: FORMATS.MONEY,
        9: FORMATS.MONEY,
        10: FORMATS.FX_RATE,
        11: FORMATS.MONEY,
        12: FORMATS.MONEY
      },
      validations: [
        { col: 5, type: 'list', values: CURRENCY_LIST }
      ]
    },
    {
      name: 'Sales',
      headers: [
        'Date',
        'Order ID',
        'SKU',
        'Qty',
        'Unit Price',
        'Channel',
        'Status',
        'Product Name',
        'Color',
        'Jack Type',
        'Courier Charge',
        'Advance Payment',
        'Due on Delivery',
        'Payment Method',
        'Buyer Name',
        'Phone',
        'Address',
        'Order Note',
        'Note Color',
        'Refund Amount',
        'Refund Method'
      ],
      formats: {
        1: FORMATS.DATE,
        4: FORMATS.INTEGER,
        5: FORMATS.MONEY,
        11: FORMATS.MONEY,
        12: FORMATS.MONEY,
        13: FORMATS.MONEY,
        20: FORMATS.MONEY
      },
      validations: [
        { col: 7, type: 'list', values: SALE_STATUS_LIST },
        { col: 14, type: 'list', values: PAYMENT_METHOD_LIST },
        { col: 19, type: 'list', values: NOTE_COLOR_LIST }
      ]
    },
    {
      name: 'Expenses',
      headers: [
        'Date',
        'Item Description',
        'Category',
        'Qty/Details',
        'Amount',
        'Currency',
        'Amount BDT',
        'FX Rate Used'
      ],
      formats: {
        1: FORMATS.DATE,
        5: FORMATS.MONEY,
        7: FORMATS.MONEY,
        8: FORMATS.FX_RATE
      },
      validations: [
        { col: 3, type: 'settingsRange', a1Range: 'B2:B' },
        { col: 6, type: 'list', values: CURRENCY_LIST }
      ]
    },
    {
      name: 'Marketing',
      headers: [
        'Date',
        'Platform',
        'Campaign',
        'SKU',
        'Amount',
        'Currency',
        'Amount BDT',
        'FX Rate Used'
      ],
      formats: {
        1: FORMATS.DATE,
        5: FORMATS.MONEY,
        7: FORMATS.MONEY,
        8: FORMATS.FX_RATE
      },
      validations: [
        { col: 6, type: 'list', values: CURRENCY_LIST }
      ]
    },
    {
      name: 'SteadFast',
      headers: [
        'Date',
        'Amount Delivered',
        'Payable Delivery Charge',
        'Sub-Total',
        'COD Charge',
        'Amount Received',
        'Status'
      ],
      formats: {
        1: FORMATS.DATE,
        2: FORMATS.MONEY,
        3: FORMATS.MONEY,
        4: FORMATS.MONEY,
        5: FORMATS.MONEY,
        6: FORMATS.MONEY
      }
    },
    {
      name: 'FX Rates',
      headers: ['Date', 'RMB to BDT', 'USD to BDT'],
      formats: {
        1: FORMATS.DATE,
        2: FORMATS.FX_RATE,
        3: FORMATS.FX_RATE
      }
    },
    {
      name: 'Partners',
      headers: ['Date', 'Partner Name', 'Transaction Type', 'Amount (BDT)', 'Paid To', 'Note'],
      formats: {
        1: FORMATS.DATE,
        4: FORMATS.MONEY
      }
    },
    {
      name: 'Withdrawals',
      headers: ['Date', 'Withdrawal Type', 'From Account', 'To Account / Partner', 'Amount (BDT)', 'Note'],
      formats: {
        1: FORMATS.DATE,
        5: FORMATS.MONEY
      }
    },
    {
      name: 'RMB Wallet',
      headers: ['Date', 'Type', 'RMB Amount', 'Rate (BDT/RMB)', 'BDT Amount', 'Reference / SKU', 'Note'],
      formats: {
        1: FORMATS.DATE,
        3: FORMATS.MONEY,
        4: FORMATS.FX_RATE,
        5: FORMATS.MONEY
      }
    },
    {
      name: 'Calc',
      headers: ['Calc (Formula-Driven — Populated in Step 4)']
    },
    {
      name: 'Dashboard',
      headers: ['Dashboard (Read-Only — Built in Step 5)']
    }
  ];
}

/**
 * Clears all data rows (row 2 downward) from input tabs while preserving
 * row 1 headers, formats, validations, and Settings categories/thresholds.
 * Resets Opening Cash, Opening bKash, and Opening RMB to 0 and rebuilds Calc/Dashboard.
 *
 * @return {Object} Summary of cleared tabs.
 */
function clearAllInputData() {
  var ss = typeof getTargetSpreadsheet_ === 'function'
    ? getTargetSpreadsheet_()
    : SpreadsheetApp.getActiveSpreadsheet();
  var dataTabs = [
    'Products', 'Purchases', 'Sales', 'Expenses', 'Marketing',
    'SteadFast', 'FX Rates', 'Partners', 'Withdrawals', 'RMB Wallet'
  ];
  var clearedTabs = [];

  for (var i = 0; i < dataTabs.length; i++) {
    var sheet = ss.getSheetByName(dataTabs[i]);
    if (!sheet) continue;
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow >= 2 && lastCol >= 1) {
      var range = sheet.getRange(2, 1, lastRow - 1, lastCol);
      range.clearContent();
      range.clearNote();
    }
    clearedTabs.push(dataTabs[i]);
  }

  var settingsSheet = ss.getSheetByName('Settings');
  if (settingsSheet && settingsSheet.getLastRow() >= 2) {
    var resetKeys = {
      'opening cash (bdt)': 0,
      'opening bkash (bdt)': 0,
      'opening rmb': 0
    };
    var keys = settingsSheet.getRange(2, 3, settingsSheet.getLastRow() - 1, 1).getValues();
    for (var r = 0; r < keys.length; r++) {
      var k = String(keys[r][0] || '').trim().toLowerCase();
      if (Object.prototype.hasOwnProperty.call(resetKeys, k)) {
        settingsSheet.getRange(r + 2, 4).setValue(resetKeys[k]);
      }
    }
  }

  if (typeof buildCalcTab === 'function') buildCalcTab();
  if (typeof buildDashboardTab === 'function') buildDashboardTab();
  SpreadsheetApp.flush();

  return { clearedTabs: clearedTabs };
}

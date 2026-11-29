/**
 * Build Step 6: Custom menu ("Ecom Control") and modal forms for
 * "Add Sale" and "Add Expense".
 *
 * Appends rows cleanly without overwriting existing data, and runs
 * FX conversion immediately on submitted expenses.
 */

/**
 * Adds the custom "Ecom Control" menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Ecom Control')
    .addItem('Open Web Dashboard', 'openWebDashboardModal')
    .addItem('Get Web Dashboard URL', 'showWebDashboardUrl')
    .addItem('Get Vercel API Token', 'generateAndShowApiToken')
    .addSeparator()
    .addItem('Add Sale', 'showAddSaleForm')
    .addItem('Add Expense', 'showAddExpenseForm')
    .addSeparator()
    .addItem('Refresh Calc & Dashboard', 'refreshCalcAndDashboard')
    .addItem('Backfill Missing FX', 'backfillMissingFxConversions')
    .addSeparator()
    .addItem('Preview Daily Alerts', 'previewDailyAlerts')
    .addItem('Send Daily Alerts Now', 'sendDailyAlerts')
    .addItem('Install 8am Alert Trigger', 'installDailyAlertTrigger')
    .addSeparator()
    .addItem('Import July Data', 'importJulyDataWithPrompt')
    .addItem('Clear All Data (Reset)', 'clearAllDataWithPrompt')
    .addToUi();
}

/**
 * Prompts for confirmation before clearing all input rows for a fresh month-wise start.
 */
function clearAllDataWithPrompt() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.alert(
    'Clear All Data',
    'This will remove all rows from Products, Purchases, Sales, Expenses, Marketing, SteadFast, FX Rates, Partners, Withdrawals, and RMB Wallet (keeping headers & Settings). Continue?',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) return;
  clearAllInputData();
  SpreadsheetApp.getActiveSpreadsheet().toast('All data cleared. Ready for fresh month-wise data.', 'Ecom Control', 5);
}

/**
 * Opens the "Add Sale" modal dialog.
 */
function showAddSaleForm() {
  var html = HtmlService.createHtmlOutputFromFile('AddSaleForm')
    .setWidth(420)
    .setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, 'Add Sale');
}

/**
 * Opens the "Add Expense" modal dialog.
 */
function showAddExpenseForm() {
  var html = HtmlService.createHtmlOutputFromFile('AddExpenseForm')
    .setWidth(420)
    .setHeight(560);
  SpreadsheetApp.getUi().showModalDialog(html, 'Add Expense');
}

/**
 * Rebuilds formula-driven Calc and Dashboard tabs from the menu.
 */
function refreshCalcAndDashboard() {
  buildCalcTab();
  buildDashboardTab();
  SpreadsheetApp.getActiveSpreadsheet().toast('Calc and Dashboard refreshed.', 'Ecom Control', 4);
}

/**
 * Returns dropdown choices and default date for AddSaleForm.html.
 *
 * @return {Object}
 */
function getSaleFormOptions() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    today: Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'),
    skus: getNonEmptyColumnValues_(ss, 'Products', 1),
    statuses: ['Delivered', 'Pending', 'Returned']
  };
}

/**
 * Returns dropdown choices and default date for AddExpenseForm.html.
 *
 * @return {Object}
 */
function getExpenseFormOptions() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    today: Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'),
    categories: getNonEmptyColumnValues_(ss, 'Settings', 2),
    currencies: ['BDT', 'RMB', 'USD']
  };
}

/**
 * Appends a validated sale row to the "Sales" tab (supports extended finance columns A:U).
 * Auto-generates Order ID if blank/'AUTO' and enforces server-side Due on Delivery.
 *
 * @param {Object} form
 * @return {Object}
 */
function submitAddSale(form) {
  if (!form) {
    throw new Error('Missing form data.');
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Sales');
  if (!sheet) {
    throw new Error('Missing "Sales" tab. Run setupTabs() first.');
  }

  var dateObj = parseIsoDateLocal_(form.date);
  var rawOrderId = String(form.orderId || '').trim();
  var orderId = (!rawOrderId || rawOrderId.toUpperCase() === 'AUTO')
    ? generateNextOrderId_(sheet)
    : rawOrderId;
  var sku = String(form.sku || '').trim();
  var qty = toPositiveNumber_(form.qty);
  var unitPrice = toFiniteNumber_(form.unitPrice);
  var channel = String(form.channel || '').trim() || 'Direct';
  var status = String(form.status || 'Pending').trim();
  var productName = String(form.productName || '').trim() || sku;
  var color = String(form.color || '').trim();
  var jackType = String(form.jackType || '').trim();
  var courierCharge = Math.max(0, toFiniteNumber_(form.courierCharge) || 0);
  var advancePayment = Math.max(0, toFiniteNumber_(form.advancePayment) || 0);
  var dueOnDelivery = round2_(Math.max(0, (qty * unitPrice) + courierCharge - advancePayment));
  var paymentMethod = String(form.paymentMethod || 'Courier').trim();
  var buyerName = String(form.buyerName || '').trim();
  var phone = String(form.phone || '').trim();
  var address = String(form.address || '').trim();
  var orderNote = String(form.orderNote || '').trim();
  var noteColor = String(form.noteColor || 'Neutral').trim();

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (!sku) throw new Error('Please select or enter a SKU.');
  if (qty === null) throw new Error('Quantity must be greater than 0.');
  if (unitPrice === null || unitPrice < 0) throw new Error('Unit Price must be 0 or greater.');
  if (['Delivered', 'Returned', 'Pending', 'Refunded'].indexOf(status) === -1) {
    throw new Error('Invalid Status.');
  }
  if (['bKash', 'Cash', 'Courier'].indexOf(paymentMethod) === -1) {
    throw new Error('Payment Method must be bKash, Cash, or Courier.');
  }

  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 21).setValues([[
    dateObj, orderId, sku, qty, unitPrice, channel, status,
    productName, color, jackType, courierCharge, advancePayment, dueOnDelivery,
    paymentMethod, buyerName, phone, address, orderNote, noteColor, 0, ''
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');

  return { row: nextRow, orderId: orderId, sku: sku, dueOnDelivery: dueOnDelivery };
}

/**
 * Generates the next sequential Order ID (e.g. OF-1001) based on existing Sales rows.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} salesSheet
 * @return {string}
 */
function generateNextOrderId_(salesSheet) {
  var maxNum = 1000;
  var lastRow = salesSheet.getLastRow();
  if (lastRow >= 2) {
    var ids = salesSheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var m = String(ids[i][0] || '').match(/(\d+)$/);
      if (m) {
        var n = Number(m[1]);
        if (n > maxNum) maxNum = n;
      }
    }
  }
  return 'OF-' + (maxNum + 1);
}

/**
 * Appends a validated expense row to "Expenses" and immediately applies
 * FX rate lookup (or optional manual override) and BDT conversion.
 * Columns: [Date, Item Description, Category, Qty/Details, Amount, Currency, Amount BDT, FX Rate Used]
 *
 * @param {Object} form
 * @return {Object}
 */
function submitAddExpense(form) {
  if (!form) {
    throw new Error('Missing form data.');
  }

  var dateObj = parseIsoDateLocal_(form.date);
  var item = String(form.itemDescription || '').trim();
  var category = String(form.category || '').trim();
  var details = String(form.qtyDetails || '').trim();
  var amount = toPositiveNumber_(form.amount);
  var currency = normalizeCurrency_(form.currency);
  var overrideRate = toPositiveNumber_(form.overrideRate);

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (!item) throw new Error('Please enter an Item Description.');
  if (amount === null) throw new Error('Amount must be greater than 0.');
  if (['BDT', 'RMB', 'USD'].indexOf(currency) === -1) {
    throw new Error('Currency must be BDT, RMB, or USD.');
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Expenses');
  if (!sheet) {
    throw new Error('Missing "Expenses" tab. Run setupTabs() first.');
  }

  var cfg = getFxSheetConfigs_().Expenses;
  ensureFxRateHeaderForSheet_(sheet, cfg);

  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 8).setValues([[
    dateObj, item, category, details, amount, currency, '', overrideRate === null ? '' : overrideRate
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');

  // Programmatic writes do not fire onEdit, so compute & lock FX rate immediately.
  var timeZone = ss.getSpreadsheetTimeZone();
  var fxRows = loadFxRates_(ss, timeZone);
  var editedCol = (overrideRate !== null) ? cfg.rateCol : cfg.costCols[0];
  processFxRow_(sheet, nextRow, cfg, fxRows, editedCol, timeZone);

  var savedBdt = sheet.getRange(nextRow, cfg.bdtCol).getValue();
  var savedRate = sheet.getRange(nextRow, cfg.rateCol).getValue();
  return { row: nextRow, rateUsed: savedRate, amountBdt: savedBdt };
}

/**
 * Reads unique non-empty strings from row 2 downward in a given column.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @param {number} col
 * @return {Array.<string>}
 */
function getNonEmptyColumnValues_(ss, sheetName, col) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) {
    return [];
  }
  var values = sheet.getRange(2, col, sheet.getLastRow() - 1, 1).getValues();
  var seen = {};
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var v = String(values[i][0] || '').trim();
    if (v && !seen[v]) {
      seen[v] = true;
      out.push(v);
    }
  }
  return out;
}

/**
 * Parses 'YYYY-MM-DD' into a local Date object without UTC day-shift.
 *
 * @param {string} isoStr
 * @return {Date|null}
 */
function parseIsoDateLocal_(isoStr) {
  var s = String(isoStr || '').trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) {
    return null;
  }
  var y = Number(m[1]);
  var mo = Number(m[2]);
  var d = Number(m[3]);
  var dt = new Date(y, mo - 1, d);
  if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) {
    return null;
  }
  return dt;
}

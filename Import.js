/**
 * Build Step 2: Import extracted historical records from data.pdf into
 * Products, Purchases, Expenses, and SteadFast.
 *
 * Rules followed:
 * - Never guess missing values (missing dates, quantities, categories, FX rates,
 *   and statuses are left blank '').
 * - Never overwrite existing data: any target tab that already has rows below
 *   row 1 is skipped.
 */

/**
 * Entry point to populate Products, Purchases, Expenses, and SteadFast
 * when those tabs currently contain headers only.
 */
function importData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  writeRowsIfEmpty_(ss, 'Products', getProductImportRows_());
  writeRowsIfEmpty_(ss, 'Purchases', getPurchaseImportRows_());
  writeRowsIfEmpty_(ss, 'Expenses', getExpenseImportRows_());
  writeRowsIfEmpty_(ss, 'SteadFast', getSteadFastImportRows_());
}

/**
 * Writes rows starting at row 2 only if the sheet exists and has no data
 * beyond the header row.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @param {Array.<Array.<*>>} rows
 */
function writeRowsIfEmpty_(ss, sheetName, rows) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Missing tab "' + sheetName + '". Run setupTabs() first.');
  }

  if (sheet.getLastRow() > 1) {
    Logger.log('Skipped "' + sheetName + '": already contains data rows.');
    return;
  }

  if (!rows || rows.length === 0) {
    Logger.log('No rows to import for "' + sheetName + '".');
    return;
  }

  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  Logger.log('Imported ' + rows.length + ' rows into "' + sheetName + '".');
}

/**
 * Products: [SKU, Product Name, Category, Status]
 * Source: Stock Control Sheet (rows 1-10) + distinct products in Expense Breakdown.
 * Missing Category and Status are left blank.
 *
 * @return {Array.<Array.<*>>}
 */
function getProductImportRows_() {
  return [
    ['LK007(Camera)', 'LK007(Camera)', '', ''],
    ['M9(Camera)', 'M9(Camera)', '', ''],
    ['M26(Camera)', 'M26(Camera)', '', ''],
    ['MP3', 'MP3', '', ''],
    ['Hello Kitty', 'Hello Kitty', '', ''],
    ['Green Mirror', 'Green Mirror', '', ''],
    ['Waist Chain', 'Waist Chain', '', ''],
    ['Ratro Speaker', 'Ratro Speaker', '', ''],
    ['Ratro Headphone', 'Ratro Headphone', '', ''],
    ['sliding Camera', 'sliding Camera', '', ''],
    ['Ballet Flats', 'Ballet Flats', '', ''],
    ['K09', 'K09', '', ''],
    ['Chroma Earphone', 'Chroma Earphone', '', ''],
    ['D100', 'D100', '', ''],
    ['Innoasis Y1', 'Innoasis Y1', '', '']
  ];
}

/**
 * Purchases: [Date, SKU, Qty, Buying Price, Currency, Shipment Cost,
 *   China Local Courier, BD Courier Charge, Other Expenses, FX Rate Used,
 *   Total Cost BDT, Landed Cost/Unit]
 * Source: Product purchase rows from Expense Breakdown (Up to Now).
 * Note: Leading apostrophe on 'd-MMM dates preserves day/month without guessing year.
 *
 * @return {Array.<Array.<*>>}
 */
function getPurchaseImportRows_() {
  return [
    // Row 2: "MP3+Gc | 30+1 | 151 Dollar | 1-Aug" -> Qty left blank (bundled 30+1)
    ["'1-Aug", 'MP3+Gc', '', 151, 'USD', '', '', '', '', '', '', ''],
    ["'1-Aug", 'Ballet Flats', 2, 31.56, 'USD', '', '', '', '', '', '', ''],
    // Row 13: "MP3 | Rest Payment(30) | BDT 15,741 | 2-Aug" -> Qty left blank (partial payment)
    ["'2-Aug", 'MP3', '', 15741, 'BDT', '', '', '', '', '', '', ''],
    ["'9-Aug", 'Ratro Headphone', 20, 22620, 'BDT', '', '', '', '', '', '', ''],
    ["'11-Aug", 'MP3-Black', 15, 890, 'RMB', '', '', '', '', '', '', ''],
    ["'11-Aug", 'K09', 10, 864, 'RMB', '', '', '', '', '', '', ''],
    ["'17-Aug", 'MP3-Silver', 20, 1200, 'RMB', '', '', '', '', '', '', ''],
    ['', 'Chroma Earphone', 25, 236, 'RMB', '', '', '', '', '', '', ''],
    ['', 'D100', '', 230, 'RMB', '', '', '', '', '', '', ''],
    ['', 'M9', 10, 637, 'RMB', '', '', '', '', '', '', ''],
    ['', 'MP3', 30, 1800, 'RMB', '', '', '', '', '', '', ''],
    ['', 'D100', 1, 116, 'RMB', '', '', '', '', '', '', ''],
    ['', 'Ratro Headphone', 32, 1916, 'RMB', '', '', '', '', '', '', ''],
    ['', 'MP3', 45, 2700, 'RMB', '', '', '', '', '', '', ''],
    ["'27-Aug", 'Innoasis Y1', 1, 265, 'RMB', '', '', '', '', '', '', '']
  ];
}

/**
 * Expenses: [Date, Item Description, Category, Qty/Details, Amount, Currency, Amount BDT]
 * Source: Non-FX, non-product, non-marketing rows from Expense Breakdown (Up to Now).
 * Missing Dates and Categories are left blank; Amount BDT left blank for Step 3.
 *
 * @return {Array.<Array.<*>>}
 */
function getExpenseImportRows_() {
  return [
    ["'6-Aug", 'LK007', '', 'Commission', 700, 'BDT', ''],
    ["'6-Aug", 'PR', '', 'Discount', 550, 'BDT', ''],
    ["'8-Aug", 'Shipping Cost', '', 'Mp3', 8110, 'BDT', ''],
    ["'14-Aug", 'Shipping Cost', '', 'Ballet Flats', 400, 'BDT', ''],
    ["'15-Aug", 'Shipping Cost', '', 'Mp3', 3255, 'BDT', ''],
    ["'17-Aug", 'Refund-MP3-046', '', 'Memory issue', 305, 'BDT', ''],
    ["'17-Aug", 'Refund-MP3-087', '', 'Memory issue', 305, 'BDT', ''],
    ["'19-Aug", 'Shipping Cost', '', 'Ratro Headphone', 5518, 'BDT', ''],
    ['', 'Virtual card', '', '', 287, 'BDT', ''],
    ['', 'Refund-MP3-092', '', 'Memory issue', 305, 'BDT', ''],
    ['', 'Ballet Flats', '', 'Shipping Charge', 946, 'BDT', ''],
    ['', 'Tape', '', '1', 220, 'BDT', ''],
    ["'25-Aug", 'Poly', '', 'Packaging', 680, 'BDT', ''],
    ["'29-Aug", 'D100 & MP3', '', 'Shipping Charge', 3790, 'BDT', '']
  ];
}

/**
 * SteadFast: [Date, Amount Delivered, Payable Delivery Charge, Sub-Total,
 *   COD Charge, Amount Received, Status]
 * Source: Payment Details "SteadFast".
 * Row "24-Jul" has "UCB" in the COD Charge column and blank delivery breakdown.
 *
 * @return {Array.<Array.<*>>}
 */
function getSteadFastImportRows_() {
  return [
    ["'6-Aug", 22790, 1610, 21180, 212, 20968, ''],
    ["'9-Aug", 8165, 750, 7415, 74, 7341, ''],
    ["'10-Aug", 15800, 690, 15110, 151, 14959, ''],
    ["'12-Aug", 2930, 235, 2695, 28, 2667, ''],
    ["'24-Jul", '', '', '', '', 3100, ''],
    ["'16-Aug", 53494, 2737, 50757, 508, 50249, ''],
    ["'18-Aug", 45340, 2285, 43055, 431, 42624, ''],
    ["'22-Aug", 87450, 4664, 82786, 828, 81958, ''],
    ["'24-Aug", 7310, 460, 6850, 69, 6781, ''],
    ["'27-Aug", 35874, 2202, 33672, 337, 33335, ''],
    ["'31-Aug", 19550, 790, 18760, 187, 18573, '']
  ];
}

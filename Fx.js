/**
 * Build Step 3: FX Rates lookup, per-row manual override, rate locking,
 * and automatic BDT conversion via onEdit(e).
 *
 * Rules from CLAUDE.md:
 * - Each row converts at its own date's rate from "FX Rates" (or the most
 *   recent earlier rate if the exact date is missing).
 * - The rate used is saved in the row's "FX Rate Used" column so later edits
 *   to "FX Rates" never alter old rows.
 * - Editing "FX Rate Used" manually overrides the lookup rate for that row;
 *   clearing it reverts to automatic lookup.
 */

var AUTO_FX_NOTE = 'Auto FX rate';
var MANUAL_FX_NOTE = 'Manual override';

/**
 * Returns column configuration for each sheet that performs FX conversion.
 *
 * @return {Object.<string, Object>}
 */
function getFxSheetConfigs_() {
  return {
    Purchases: {
      dateCol: 1,
      qtyCol: 3,
      costCols: [4, 6, 7, 8, 9],
      currencyCol: 5,
      rateCol: 10,
      bdtCol: 11,
      landedCostCol: 12,
      watchedCols: [1, 3, 4, 5, 6, 7, 8, 9, 10]
    },
    Expenses: {
      dateCol: 1,
      costCols: [5],
      currencyCol: 6,
      bdtCol: 7,
      rateCol: 8,
      watchedCols: [1, 5, 6, 8]
    },
    Marketing: {
      dateCol: 1,
      costCols: [5],
      currencyCol: 6,
      bdtCol: 7,
      rateCol: 8,
      watchedCols: [1, 5, 6, 8]
    }
  };
}

/**
 * Simple onEdit trigger: converts edited rows in Purchases, Expenses, and Marketing
 * to BDT and locks the FX rate used into the row.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function onEdit(e) {
  if (!e || !e.range) {
    return;
  }

  var sheet = e.range.getSheet();
  var configs = getFxSheetConfigs_();
  var cfg = configs[sheet.getName()];
  if (!cfg) {
    return;
  }

  var startRow = Math.max(e.range.getRow(), 2);
  var endRow = e.range.getLastRow();
  if (endRow < 2) {
    return;
  }

  var startCol = e.range.getColumn();
  var endCol = e.range.getLastColumn();
  if (!hasWatchedColumn_(cfg.watchedCols, startCol, endCol)) {
    return;
  }

  var ss = sheet.getParent();
  ensureFxRateHeaderForSheet_(sheet, cfg);

  var timeZone = ss.getSpreadsheetTimeZone();
  var fxRows = loadFxRates_(ss, timeZone);
  var editedCol = (startCol === endCol) ? startCol : null;

  for (var row = startRow; row <= endRow; row++) {
    processFxRow_(sheet, row, cfg, fxRows, editedCol, timeZone);
  }
}

/**
 * Ensures the "FX Rate Used" column header exists on Expenses/Marketing
 * if those tabs were initialized before Step 3.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object} cfg
 */
function ensureFxRateHeaderForSheet_(sheet, cfg) {
  var headerCell = sheet.getRange(1, cfg.rateCol);
  if (String(headerCell.getValue()).trim() === '') {
    headerCell.setValue('FX Rate Used');
    headerCell.setFontWeight('bold');
    headerCell.setBackground('#f3f4f6');
    headerCell.setVerticalAlignment('middle');
    var maxRows = Math.max(sheet.getMaxRows() - 1, 1);
    sheet.getRange(2, cfg.rateCol, maxRows, 1).setNumberFormat('0.0000');
  }
}

/**
 * Ensures "FX Rate Used" headers exist on Expenses and Marketing.
 * Safe to run on sheets that already have data in columns A:G.
 */
function ensureFxRateColumns() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configs = getFxSheetConfigs_();
  var names = ['Expenses', 'Marketing'];
  for (var i = 0; i < names.length; i++) {
    var sheet = ss.getSheetByName(names[i]);
    if (sheet) {
      ensureFxRateHeaderForSheet_(sheet, configs[names[i]]);
    }
  }
}

/**
 * Backfills FX Rate Used and BDT amounts for rows that do not yet have a saved rate.
 * Rows that already have a value in "FX Rate Used" are never altered.
 */
function backfillMissingFxConversions() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var configs = getFxSheetConfigs_();
  var timeZone = ss.getSpreadsheetTimeZone();
  var fxRows = loadFxRates_(ss, timeZone);
  var sheetNames = Object.keys(configs);

  for (var i = 0; i < sheetNames.length; i++) {
    var name = sheetNames[i];
    var sheet = ss.getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 2) {
      continue;
    }

    var cfg = configs[name];
    ensureFxRateHeaderForSheet_(sheet, cfg);
    var lastRow = sheet.getLastRow();
    for (var row = 2; row <= lastRow; row++) {
      processFxRow_(sheet, row, cfg, fxRows, null, timeZone);
    }
  }
}

/**
 * Reads a single row, computes its FX rate & BDT values, and writes updates back.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row
 * @param {Object} cfg
 * @param {Array.<Object>} fxRows
 * @param {number|null} editedCol
 * @param {string} timeZone
 */
function processFxRow_(sheet, row, cfg, fxRows, editedCol, timeZone) {
  var maxCol = Math.max(cfg.rateCol, cfg.landedCostCol || cfg.bdtCol);
  var values = sheet.getRange(row, 1, 1, maxCol).getValues()[0];
  var rateRange = sheet.getRange(row, cfg.rateCol);
  var existingNote = rateRange.getNote();

  var costValues = [];
  for (var i = 0; i < cfg.costCols.length; i++) {
    costValues.push(values[cfg.costCols[i] - 1]);
  }

  var rowInput = {
    date: values[cfg.dateCol - 1],
    currency: values[cfg.currencyCol - 1],
    costs: costValues,
    qty: cfg.qtyCol ? values[cfg.qtyCol - 1] : null,
    rate: values[cfg.rateCol - 1]
  };

  var result = computeRowFxUpdate_(rowInput, fxRows, cfg, {
    editedCol: editedCol,
    isAutoNote: existingNote === AUTO_FX_NOTE,
    timeZone: timeZone
  });

  rateRange.setValue(result.rate === null ? '' : result.rate);
  if (result.rateNote !== existingNote) {
    rateRange.setNote(result.rateNote);
  }

  sheet.getRange(row, cfg.bdtCol).setValue(result.bdtAmount === null ? '' : result.bdtAmount);
  if (cfg.landedCostCol) {
    sheet.getRange(row, cfg.landedCostCol).setValue(
      result.landedCost === null ? '' : result.landedCost
    );
  }
}

/**
 * Pure calculation for a single row's FX rate, rate-lock state, and BDT totals.
 *
 * @param {Object} rowInput { date, currency, costs, qty, rate }
 * @param {Array.<Object>} fxRows Sorted or unsorted entries from loadFxRates_
 * @param {Object} cfg Sheet column config
 * @param {Object} options { editedCol, isAutoNote, timeZone }
 * @return {Object} { rate, rateNote, bdtAmount, landedCost }
 */
function computeRowFxUpdate_(rowInput, fxRows, cfg, options) {
  var opts = options || {};
  var editedCol = opts.editedCol || null;
  var timeZone = opts.timeZone || 'Asia/Singapore';
  var currency = normalizeCurrency_(rowInput.currency);
  var dateKey = toDateKey_(rowInput.date, timeZone);
  var existingRate = toPositiveNumber_(rowInput.rate);

  var rate = null;
  var rateNote = '';

  if (editedCol === cfg.rateCol) {
    if (existingRate !== null) {
      rate = existingRate;
      rateNote = MANUAL_FX_NOTE;
    } else {
      rate = lookupFxRate_(fxRows, dateKey, currency);
      rateNote = (rate !== null) ? AUTO_FX_NOTE : '';
    }
  } else if (editedCol === cfg.currencyCol) {
    rate = lookupFxRate_(fxRows, dateKey, currency);
    rateNote = (rate !== null) ? AUTO_FX_NOTE : '';
  } else if (editedCol === cfg.dateCol) {
    if (existingRate !== null && !opts.isAutoNote) {
      rate = existingRate;
      rateNote = MANUAL_FX_NOTE;
    } else {
      rate = lookupFxRate_(fxRows, dateKey, currency);
      rateNote = (rate !== null) ? AUTO_FX_NOTE : '';
    }
  } else {
    // Cost/qty/backfill edit: preserve any existing saved rate so old rows stay locked.
    if (existingRate !== null) {
      rate = existingRate;
      rateNote = opts.isAutoNote ? AUTO_FX_NOTE : MANUAL_FX_NOTE;
    } else {
      rate = lookupFxRate_(fxRows, dateKey, currency);
      rateNote = (rate !== null) ? AUTO_FX_NOTE : '';
    }
  }

  var totalSource = 0;
  var hasAnyCost = false;
  for (var i = 0; i < rowInput.costs.length; i++) {
    var num = toFiniteNumber_(rowInput.costs[i]);
    if (num !== null) {
      totalSource += num;
      hasAnyCost = true;
    }
  }

  var bdtAmount = null;
  var landedCost = null;
  if (hasAnyCost && rate !== null) {
    bdtAmount = round2_(totalSource * rate);
    if (cfg.landedCostCol) {
      var qty = toPositiveNumber_(rowInput.qty);
      if (qty !== null) {
        landedCost = round2_(bdtAmount / qty);
      }
    }
  }

  return {
    rate: rate,
    rateNote: rateNote,
    bdtAmount: bdtAmount,
    landedCost: landedCost
  };
}

/**
 * Loads valid FX rate entries from the "FX Rates" sheet.
 * Columns: A = Date, B = RMB to BDT, C = USD to BDT.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} timeZone
 * @return {Array.<Object>}
 */
function loadFxRates_(ss, timeZone) {
  var fxSheet = ss.getSheetByName('FX Rates');
  if (!fxSheet || fxSheet.getLastRow() < 2) {
    return [];
  }

  var numRows = fxSheet.getLastRow() - 1;
  var data = fxSheet.getRange(2, 1, numRows, 3).getValues();
  var rows = [];

  for (var i = 0; i < data.length; i++) {
    var dateKey = toDateKey_(data[i][0], timeZone);
    if (!dateKey) {
      continue;
    }
    rows.push({
      dateKey: dateKey,
      rmb: toPositiveNumber_(data[i][1]),
      usd: toPositiveNumber_(data[i][2])
    });
  }
  return rows;
}

/**
 * Finds the rate for the given yyyy-mm-dd dateKey and currency,
 * falling back to the most recent earlier date with a valid rate.
 *
 * @param {Array.<Object>} fxRows
 * @param {string|null} dateKey
 * @param {string} currency
 * @return {number|null}
 */
function lookupFxRate_(fxRows, dateKey, currency) {
  if (currency === 'BDT') {
    return 1;
  }
  if (currency !== 'RMB' && currency !== 'USD') {
    return null;
  }
  if (!dateKey || !fxRows || fxRows.length === 0) {
    return null;
  }

  var field = (currency === 'RMB') ? 'rmb' : 'usd';
  var bestDate = '';
  var bestRate = null;

  for (var i = 0; i < fxRows.length; i++) {
    var entry = fxRows[i];
    var rate = entry[field];
    if (rate === null || rate === undefined) {
      continue;
    }
    if (entry.dateKey <= dateKey && entry.dateKey >= bestDate) {
      bestDate = entry.dateKey;
      bestRate = rate;
    }
  }

  return bestRate;
}

/**
 * Checks whether an edited column range intersects any watched column.
 *
 * @param {Array.<number>} watchedCols
 * @param {number} startCol
 * @param {number} endCol
 * @return {boolean}
 */
function hasWatchedColumn_(watchedCols, startCol, endCol) {
  for (var i = 0; i < watchedCols.length; i++) {
    if (watchedCols[i] >= startCol && watchedCols[i] <= endCol) {
      return true;
    }
  }
  return false;
}

/**
 * Normalizes a Date or ISO date string to 'yyyy-mm-dd'.
 *
 * @param {*} value
 * @param {string} timeZone
 * @return {string|null}
 */
function toDateKey_(value, timeZone) {
  if (value === null || value === undefined || value === '') {
    return null;
  }
  if (Object.prototype.toString.call(value) === '[object Date]') {
    if (isNaN(value.getTime())) {
      return null;
    }
    return Utilities.formatDate(value, timeZone || 'Asia/Singapore', 'yyyy-MM-dd');
  }
  var str = String(value).replace(/^'/, '').trim();
  var match = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) {
    var mm = ('0' + match[2]).slice(-2);
    var dd = ('0' + match[3]).slice(-2);
    return match[1] + '-' + mm + '-' + dd;
  }
  return null;
}

/**
 * @param {*} value
 * @return {string}
 */
function normalizeCurrency_(value) {
  var c = String(value || '').trim().toUpperCase();
  if (c === 'DOLLAR') {
    return 'USD';
  }
  return c;
}

/**
 * @param {*} value
 * @return {number|null}
 */
function toPositiveNumber_(value) {
  var n = toFiniteNumber_(value);
  return (n !== null && n > 0) ? n : null;
}

/**
 * @param {*} value
 * @return {number|null}
 */
function toFiniteNumber_(value) {
  if (value === null || value === undefined || value === '') {
    return null;
  }
  if (typeof value === 'number') {
    return isFinite(value) ? value : null;
  }
  var cleaned = String(value).replace(/,/g, '').trim();
  if (cleaned === '') {
    return null;
  }
  var n = Number(cleaned);
  return isFinite(n) ? n : null;
}

/**
 * @param {number} value
 * @return {number}
 */
function round2_(value) {
  return Math.round(value * 100) / 100;
}

/**
 * Non-destructive test suite for Step 3 FX conversion rules.
 * Tests 3 rows in different currencies (USD, RMB, BDT), earlier-date fallback,
 * manual override, and rate locking when FX Rates changes later.
 */
function testFxConversion() {
  var configs = getFxSheetConfigs_();
  var fxRows = [
    { dateKey: '2025-08-01', rmb: 18.80, usd: 124.45 },
    { dateKey: '2025-08-11', rmb: 18.93, usd: 124.13 }
  ];

  // Row 1 (USD): exact date match (2025-08-01 -> 124.45)
  var usdRow = computeRowFxUpdate_(
    { date: '2025-08-01', currency: 'USD', costs: [100], qty: null, rate: '' },
    fxRows,
    configs.Expenses,
    { editedCol: configs.Expenses.costCols[0], isAutoNote: false }
  );

  // Row 2 (RMB): earlier-date fallback (2025-08-15 uses 2025-08-11 rate -> 18.93)
  var rmbRow = computeRowFxUpdate_(
    { date: '2025-08-15', currency: 'RMB', costs: [500], qty: 10, rate: '' },
    fxRows,
    configs.Purchases,
    { editedCol: 4, isAutoNote: false }
  );

  // Row 3 (BDT): rate = 1 even without FX Rates entry
  var bdtRow = computeRowFxUpdate_(
    { date: '2025-08-15', currency: 'BDT', costs: [2500], qty: null, rate: '' },
    fxRows,
    configs.Expenses,
    { editedCol: 5, isAutoNote: false }
  );

  // Simulate FX Rates changing later on 2025-08-11/15 -> old RMB row keeps 18.93 locked
  var updatedFxRows = [
    { dateKey: '2025-08-01', rmb: 20.00, usd: 130.00 },
    { dateKey: '2025-08-11', rmb: 21.00, usd: 130.00 }
  ];
  var rmbLockedAfterFxChange = computeRowFxUpdate_(
    { date: '2025-08-15', currency: 'RMB', costs: [600], qty: 10, rate: rmbRow.rate },
    updatedFxRows,
    configs.Purchases,
    { editedCol: 4, isAutoNote: true }
  );

  // Simulate manual per-row override (rate = 19.50)
  var rmbOverride = computeRowFxUpdate_(
    { date: '2025-08-15', currency: 'RMB', costs: [500], qty: 10, rate: 19.50 },
    updatedFxRows,
    configs.Purchases,
    { editedCol: configs.Purchases.rateCol, isAutoNote: true }
  );

  var results = [
    { case: 'USD exact date (2025-08-01)', rate: usdRow.rate, bdt: usdRow.bdtAmount, pass: usdRow.rate === 124.45 && usdRow.bdtAmount === 12445 },
    { case: 'RMB fallback (2025-08-15 -> 2025-08-11)', rate: rmbRow.rate, bdt: rmbRow.bdtAmount, landed: rmbRow.landedCost, pass: rmbRow.rate === 18.93 && rmbRow.bdtAmount === 9465 && rmbRow.landedCost === 946.5 },
    { case: 'BDT native (rate=1)', rate: bdtRow.rate, bdt: bdtRow.bdtAmount, pass: bdtRow.rate === 1 && bdtRow.bdtAmount === 2500 },
    { case: 'Locked rate preserved after FX Rates update', rate: rmbLockedAfterFxChange.rate, bdt: rmbLockedAfterFxChange.bdtAmount, pass: rmbLockedAfterFxChange.rate === 18.93 && rmbLockedAfterFxChange.bdtAmount === 11358 },
    { case: 'Manual override (19.50)', rate: rmbOverride.rate, bdt: rmbOverride.bdtAmount, landed: rmbOverride.landedCost, pass: rmbOverride.rate === 19.5 && rmbOverride.bdtAmount === 9750 && rmbOverride.landedCost === 975 }
  ];

  Logger.log(JSON.stringify(results, null, 2));
  for (var i = 0; i < results.length; i++) {
    if (!results[i].pass) {
      throw new Error('FX test failed: ' + results[i].case);
    }
  }
  return results;
}

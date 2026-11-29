/**
 * Build Step 7: Daily 8am email alerts for low-stock SKUs and unpaid COD rows.
 *
 * Reads alert email and low-stock threshold from Settings!C2:D,
 * reads stock from Calc!A18:I117, and reads unpaid COD from SteadFast!A2:G.
 * Note: Any future API keys (e.g. SteadFast) must be stored in
 * PropertiesService.getScriptProperties(), never in code.
 */

var ALERT_HANDLER_NAME = 'sendDailyAlerts';

/**
 * Installs a daily 8am trigger for sendDailyAlerts() in the spreadsheet's
 * timezone, removing any prior triggers for the same handler to avoid duplicates.
 */
function installDailyAlertTrigger() {
  removeDailyAlertTriggers();

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.newTrigger(ALERT_HANDLER_NAME)
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .inTimezone(ss.getSpreadsheetTimeZone())
    .create();

  Logger.log('Installed daily 8am trigger for ' + ALERT_HANDLER_NAME + ' (' + ss.getSpreadsheetTimeZone() + ').');
  ss.toast('Daily 8am alert trigger installed.', 'Ecom Control', 4);
}

/**
 * Removes any existing triggers bound to sendDailyAlerts().
 */
function removeDailyAlertTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === ALERT_HANDLER_NAME) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

/**
 * Checks low-stock SKUs and unpaid SteadFast COD payouts, then emails
 * the configured recipient if either alert list is non-empty.
 */
function sendDailyAlerts() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settings = loadAlertSettings_(ss);

  if (!settings.alertEmail) {
    Logger.log('Skipped daily alerts: Alert Email is blank in Settings.');
    return;
  }

  var report = collectAlertsReport_(ss, settings.lowStockThreshold);
  if (report.lowStock.length === 0 && report.unpaidCod.length === 0) {
    Logger.log('Daily alerts check complete: no low-stock or unpaid-COD items.');
    return;
  }

  var formatted = formatAlertEmail_(report, settings.lowStockThreshold, ss.getSpreadsheetTimeZone());
  MailApp.sendEmail(settings.alertEmail, formatted.subject, formatted.body);
  Logger.log('Sent alert email to ' + settings.alertEmail + ': ' + formatted.subject);
}

/**
 * Builds the alert report and logs the email preview without sending an email.
 *
 * @return {Object}
 */
function previewDailyAlerts() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settings = loadAlertSettings_(ss);
  var report = collectAlertsReport_(ss, settings.lowStockThreshold);
  var formatted = formatAlertEmail_(report, settings.lowStockThreshold, ss.getSpreadsheetTimeZone());

  Logger.log('Recipient: ' + (settings.alertEmail || '(blank in Settings)'));
  Logger.log('Subject: ' + formatted.subject);
  Logger.log(formatted.body);
  return formatted;
}

/**
 * Reads Low Stock Threshold and Alert Email by key from Settings!C2:D.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Object}
 */
function loadAlertSettings_(ss) {
  var settingsSheet = ss.getSheetByName('Settings');
  var result = { lowStockThreshold: 10, alertEmail: '' };
  if (!settingsSheet || settingsSheet.getLastRow() < 2) {
    return result;
  }

  var rows = settingsSheet.getRange(2, 3, settingsSheet.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    var key = String(rows[i][0] || '').trim().toLowerCase();
    var val = rows[i][1];
    if (key === 'low stock threshold') {
      var n = toFiniteNumber_(val);
      if (n !== null && n >= 0) {
        result.lowStockThreshold = n;
      }
    } else if (key === 'alert email') {
      result.alertEmail = String(val || '').trim();
    }
  }
  return result;
}

/**
 * Collects low-stock SKUs from Calc and unpaid COD rows from SteadFast.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {number} threshold
 * @return {Object}
 */
function collectAlertsReport_(ss, threshold) {
  var inactiveMap = loadInactiveSkuMap_(ss);
  var lowStock = [];
  var calcSheet = ss.getSheetByName('Calc');

  if (calcSheet && calcSheet.getLastRow() >= CALC_SKU_START_ROW) {
    var calcRows = calcSheet.getRange(CALC_SKU_START_ROW, 1, CALC_SKU_MAX_ROWS, 9).getValues();
    for (var i = 0; i < calcRows.length; i++) {
      var sku = String(calcRows[i][0] || '').trim();
      if (!sku || inactiveMap[sku]) {
        continue;
      }
      var stock = toFiniteNumber_(calcRows[i][8]); // Col I: Stock
      if (stock !== null && stock <= threshold) {
        lowStock.push({
          sku: sku,
          productName: String(calcRows[i][1] || sku).trim(),
          stock: stock
        });
      }
    }
  }

  var unpaidCod = [];
  var sfSheet = ss.getSheetByName('SteadFast');
  if (sfSheet && sfSheet.getLastRow() >= 2) {
    var sfRows = sfSheet.getRange(2, 1, sfSheet.getLastRow() - 1, 7).getValues();
    var timeZone = ss.getSpreadsheetTimeZone();
    for (var j = 0; j < sfRows.length; j++) {
      var subTotal = toFiniteNumber_(sfRows[j][3]) || 0;
      var codCharge = toFiniteNumber_(sfRows[j][4]) || 0;
      var received = toFiniteNumber_(sfRows[j][5]) || 0;
      var status = String(sfRows[j][6] || '').trim().toLowerCase();
      var unpaid = round2_(subTotal - codCharge - received);

      if (subTotal > 0 && unpaid > 0 && status !== 'cancelled') {
        unpaidCod.push({
          row: j + 2,
          dateLabel: formatAlertDate_(sfRows[j][0], timeZone),
          subTotal: subTotal,
          received: received,
          unpaid: unpaid
        });
      }
    }
  }

  return { lowStock: lowStock, unpaidCod: unpaidCod };
}

/**
 * Returns a lookup map of SKUs explicitly marked Inactive/Discontinued in Products.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Object.<string, boolean>}
 */
function loadInactiveSkuMap_(ss) {
  var map = {};
  var prodSheet = ss.getSheetByName('Products');
  if (!prodSheet || prodSheet.getLastRow() < 2) {
    return map;
  }
  var rows = prodSheet.getRange(2, 1, prodSheet.getLastRow() - 1, 4).getValues();
  for (var i = 0; i < rows.length; i++) {
    var sku = String(rows[i][0] || '').trim();
    var status = String(rows[i][3] || '').trim().toLowerCase();
    if (sku && (status === 'inactive' || status === 'discontinued')) {
      map[sku] = true;
    }
  }
  return map;
}

/**
 * Formats subject and plain-text email body for low-stock and unpaid-COD alerts.
 *
 * @param {Object} report
 * @param {number} threshold
 * @param {string} timeZone
 * @return {Object}
 */
function formatAlertEmail_(report, threshold, timeZone) {
  var today = Utilities.formatDate(new Date(), timeZone || 'Asia/Singapore', 'yyyy-MM-dd');
  var subject = '[Ecom Control] Daily Alert (' + today + '): ' +
    report.lowStock.length + ' Low Stock, ' + report.unpaidCod.length + ' Unpaid COD';

  var lines = [
    'Ecom Control Daily Alert — ' + today,
    ''
  ];

  lines.push('LOW STOCK (Stock <= ' + threshold + '):');
  if (report.lowStock.length === 0) {
    lines.push('  None');
  } else {
    for (var i = 0; i < report.lowStock.length; i++) {
      var item = report.lowStock[i];
      lines.push('  - ' + item.sku + ' (' + item.productName + '): ' + item.stock + ' left');
    }
  }

  lines.push('');
  lines.push('UNPAID COD (SteadFast):');
  if (report.unpaidCod.length === 0) {
    lines.push('  None');
  } else {
    var totalUnpaid = 0;
    for (var j = 0; j < report.unpaidCod.length; j++) {
      var cod = report.unpaidCod[j];
      totalUnpaid += cod.unpaid;
      lines.push(
        '  - Row ' + cod.row + ' (' + (cod.dateLabel || 'No date') + '): ' +
        cod.unpaid.toFixed(2) + ' BDT unpaid (Sub-Total ' + cod.subTotal.toFixed(2) +
        ', Received ' + cod.received.toFixed(2) + ')'
      );
    }
    lines.push('  Total Unpaid COD: ' + round2_(totalUnpaid).toFixed(2) + ' BDT');
  }

  return { subject: subject, body: lines.join('\n') };
}

/**
 * @param {*} value
 * @param {string} timeZone
 * @return {string}
 */
function formatAlertDate_(value, timeZone) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, timeZone || 'Asia/Singapore', 'yyyy-MM-dd');
  }
  return String(value || '').replace(/^'/, '').trim();
}

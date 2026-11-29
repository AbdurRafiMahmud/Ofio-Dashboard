/**
 * Build Step 5: Build the calm, read-only "Dashboard" tab.
 *
 * Layout rules from CLAUDE.md:
 * - Top row: 6 KPI cards (Revenue, Net Profit, Cash Received, Pending COD,
 *   Inventory Value, Ad Spend / ROAS)
 * - Two charts only: Weekly Profit Trend, Expense Split by Category
 * - One product table: SKU, Stock, Profit, Margin, Status
 * - Filters: Date range (B2, D2) + Product dropdown (F2) only
 * - Color is for status only (green = healthy, amber = low stock, red = losing money)
 */

var DASH_SKU_START_ROW = 26;
var DASH_SKU_MAX_ROWS = 100;

/**
 * Entry point to build/refresh the "Dashboard" tab and its two charts.
 */
function buildDashboardTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var calcSheet = ss.getSheetByName('Calc');
  if (!calcSheet || String(calcSheet.getRange('Z2').getValue()) !== 'Week') {
    buildCalcTab();
    calcSheet = ss.getSheetByName('Calc');
  }

  var sheet = ss.getSheetByName('Dashboard');
  if (!sheet) {
    sheet = ss.insertSheet('Dashboard');
  }

  clearDashboard_(sheet);
  buildDashboardHeaderAndFilters_(sheet, calcSheet);
  buildDashboardKpiCards_(sheet);
  buildDashboardCharts_(sheet, calcSheet);
  buildDashboardProductTable_(sheet);
  applyDashboardLayoutAndProtection_(sheet);

  Logger.log('Built calm Dashboard tab.');
}

/**
 * Clears values, formatting, charts, and conditional formatting on Dashboard.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function clearDashboard_(sheet) {
  var charts = sheet.getCharts();
  for (var i = 0; i < charts.length; i++) {
    sheet.removeChart(charts[i]);
  }
  sheet.clearConditionalFormatRules();
  sheet.clear();
}

/**
 * Row 1 title + Row 2 filter bar (Start Date, End Date, Product dropdown).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} calcSheet
 */
function buildDashboardHeaderAndFilters_(sheet, calcSheet) {
  sheet.getRange('A1').setValue('Ecom Control — Dashboard').setFontSize(14).setFontWeight('bold');
  sheet.getRange('D1').setValue('Read-only overview — edit input tabs only')
    .setFontColor('#6b7280')
    .setFontStyle('italic');
  sheet.getRange('A1:F1').setBackground('#f9fafb').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);

  sheet.getRange('A2:F2').setValues([[
    'Start Date', '', 'End Date', '', 'Product (SKU)', 'All'
  ]]);

  sheet.getRange('A2').setFontWeight('bold').setFontColor('#4b5563');
  sheet.getRange('C2').setFontWeight('bold').setFontColor('#4b5563');
  sheet.getRange('E2').setFontWeight('bold').setFontColor('#4b5563');

  sheet.getRange('B2').setNumberFormat('yyyy-mm-dd').setBackground('#ffffff');
  sheet.getRange('D2').setNumberFormat('yyyy-mm-dd').setBackground('#ffffff');
  sheet.getRange('F2').setBackground('#ffffff');
  sheet.getRange('A2:F2').setBorder(true, true, true, true, true, true, '#e5e7eb', SpreadsheetApp.BorderStyle.SOLID);

  var skuRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(calcSheet.getRange('A18:A117'), true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange('F2').setDataValidation(skuRule);
  sheet.setRowHeight(2, 28);
}

/**
 * Rows 4-5: Top row with 6 calm KPI cards responding to B2, D2, and F2 filters.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildDashboardKpiCards_(sheet) {
  var labels = [[
    'Revenue (BDT)',
    'Net Profit (BDT)',
    'Cash Received (BDT)',
    'Pending COD (BDT)',
    'Inventory Value (BDT)',
    'Ad Spend / ROAS'
  ]];

  sheet.getRange('A4:F4')
    .setValues(labels)
    .setFontWeight('bold')
    .setFontSize(10)
    .setFontColor('#4b5563')
    .setBackground('#f3f4f6')
    .setHorizontalAlignment('center');

  var dateCondSales = '(($B$2="")+(ISNUMBER(Sales!$A$2:$A)*(Sales!$A$2:$A>=$B$2)))>0, (($D$2="")+(ISNUMBER(Sales!$A$2:$A)*(Sales!$A$2:$A<=$D$2)))>0';
  var skuCondSales = '(($F$2="")+($F$2="All")+(Sales!$C$2:$C=$F$2))>0';

  var filteredRevExpr = 'IFERROR(SUM(FILTER(N(Sales!$D$2:$D)*N(Sales!$E$2:$E), Sales!$G$2:$G="Delivered", ' + skuCondSales + ', ' + dateCondSales + ')), 0)';
  var totalPeriodRevExpr = 'IFERROR(SUM(FILTER(N(Sales!$D$2:$D)*N(Sales!$E$2:$E), Sales!$G$2:$G="Delivered", ' + dateCondSales + ')), 0)';

  var filteredCogsExpr = 'IFERROR(SUM(FILTER(ARRAYFORMULA(N(Sales!$D$2:$D)*N(IFERROR(VLOOKUP(Sales!$C$2:$C, Calc!$A$18:$E$117, 5, FALSE), 0))), Sales!$G$2:$G="Delivered", ' + skuCondSales + ', ' + dateCondSales + ')), 0)';

  var dateCondMkt = '(($B$2="")+(ISNUMBER(Marketing!$A$2:$A)*(Marketing!$A$2:$A>=$B$2)))>0, (($D$2="")+(ISNUMBER(Marketing!$A$2:$A)*(Marketing!$A$2:$A<=$D$2)))>0';
  var skuCondMkt = '(($F$2="")+($F$2="All")+(Marketing!$D$2:$D=$F$2))>0';
  var filteredMktAllExpr = 'IFERROR(SUM(FILTER(N(Marketing!$G$2:$G), ' + dateCondMkt + ')), 0)';
  var filteredMktDirectExpr = 'IFERROR(SUM(FILTER(N(Marketing!$G$2:$G), ' + skuCondMkt + ', ' + dateCondMkt + ')), 0)';
  var filteredMktGeneralExpr = 'IFERROR(SUM(FILTER(N(Marketing!$G$2:$G), Marketing!$D$2:$D="General", ' + dateCondMkt + ')), 0)';

  var dateCondExp = '(($B$2="")+(ISNUMBER(Expenses!$A$2:$A)*(Expenses!$A$2:$A>=$B$2)))>0, (($D$2="")+(ISNUMBER(Expenses!$A$2:$A)*(Expenses!$A$2:$A<=$D$2)))>0';
  var filteredExpExpr = 'IFERROR(SUM(FILTER(N(Expenses!$G$2:$G), ' + dateCondExp + ')), 0)';

  var dateCondSf = '(($B$2="")+(ISNUMBER(SteadFast!$A$2:$A)*(SteadFast!$A$2:$A>=$B$2)))>0, (($D$2="")+(ISNUMBER(SteadFast!$A$2:$A)*(SteadFast!$A$2:$A<=$D$2)))>0';

  var kpiRevenue = '=IF(AND($B$2="", $D$2="", OR($F$2="", $F$2="All")), Calc!B3, ' + filteredRevExpr + ')';

  var allocatedGeneralForFilter = 'IF(' + totalPeriodRevExpr + '>0, (A5/' + totalPeriodRevExpr + ')*' + filteredMktGeneralExpr + ', 0)';
  var kpiNetProfit = '=IF(AND($B$2="", $D$2="", OR($F$2="", $F$2="All")), Calc!B9, IF(OR($F$2="", $F$2="All"), A5 - ' + filteredCogsExpr + ' - ' + filteredMktAllExpr + ' - ' + filteredExpExpr + ', A5 - ' + filteredCogsExpr + ' - ' + filteredMktDirectExpr + ' - ' + allocatedGeneralForFilter + '))';

  var kpiCashReceived = '=IF(AND($B$2="", $D$2=""), Calc!B13, IFERROR(SUM(FILTER(N(SteadFast!$F$2:$F), ' + dateCondSf + ')), 0))';

  var kpiPendingCod = '=IF(AND($B$2="", $D$2=""), Calc!B14, IFERROR(SUM(FILTER(N(SteadFast!$D$2:$D)-N(SteadFast!$E$2:$E)-N(SteadFast!$F$2:$F), SteadFast!$D$2:$D<>"", (N(SteadFast!$D$2:$D)-N(SteadFast!$E$2:$E)-N(SteadFast!$F$2:$F))>0, ' + dateCondSf + ')), 0))';

  var kpiInvValue = '=IF(OR($F$2="", $F$2="All"), Calc!B10, IFERROR(INDEX(Calc!$J$18:$J$117, MATCH($F$2, Calc!$A$18:$A$117, 0)), 0))';

  var activeMktSpendExpr = 'IF(AND($B$2="", $D$2="", OR($F$2="", $F$2="All")), Calc!B6, IF(OR($F$2="", $F$2="All"), ' + filteredMktAllExpr + ', ' + filteredMktDirectExpr + ' + ' + allocatedGeneralForFilter + '))';
  var kpiAdSpendRoas = '=TEXT(' + activeMktSpendExpr + ', "#,##0") & " BDT  |  " & IF(' + activeMktSpendExpr + '>0, TEXT(A5/(' + activeMktSpendExpr + '), "0.00") & "x", "—")';

  sheet.getRange('A5:F5')
    .setValues([[kpiRevenue, kpiNetProfit, kpiCashReceived, kpiPendingCod, kpiInvValue, kpiAdSpendRoas]])
    .setFontWeight('bold')
    .setFontSize(13)
    .setFontColor('#111827')
    .setBackground('#ffffff')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sheet.getRange('A5:E5').setNumberFormat('#,##0.00');
  sheet.getRange('A4:F5').setBorder(true, true, true, true, true, true, '#e5e7eb', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(4, 24);
  sheet.setRowHeight(5, 36);
}

/**
 * Rows 8-23: Two charts only (Weekly Profit Trend + Expense Split by Category).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} calcSheet
 */
function buildDashboardCharts_(sheet, calcSheet) {
  var profitChart = sheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(calcSheet.getRange('Z2:AA30'))
    .setPosition(8, 1, 0, 0)
    .setOption('title', 'Weekly Profit Trend (BDT)')
    .setOption('legend', { position: 'none' })
    .setOption('curveType', 'function')
    .setOption('colors', ['#1f2937'])
    .setOption('backgroundColor', '#ffffff')
    .setOption('width', 540)
    .setOption('height', 300)
    .build();
  sheet.insertChart(profitChart);

  var expenseChart = sheet.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(calcSheet.getRange('AG2:AH25'))
    .setPosition(8, 4, 0, 0)
    .setOption('title', 'Expense Split by Category (BDT)')
    .setOption('pieHole', 0.4)
    .setOption('legend', { position: 'right' })
    .setOption('backgroundColor', '#ffffff')
    .setOption('width', 540)
    .setOption('height', 300)
    .build();
  sheet.insertChart(expenseChart);
}

/**
 * Rows 25+: One product table (SKU, Stock, Profit, Margin, Status) with
 * status-only conditional colors (green = healthy, amber = low stock, red = losing money).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildDashboardProductTable_(sheet) {
  var headerRow = DASH_SKU_START_ROW - 1; // 25
  sheet.getRange(headerRow, 1, 1, 5)
    .setValues([['SKU', 'Stock', 'Profit (BDT)', 'Margin %', 'Status']])
    .setFontWeight('bold')
    .setBackground('#f3f4f6')
    .setFontColor('#111827');

  sheet.getRange(DASH_SKU_START_ROW, 1).setFormula(
    '=IF(OR($F$2="", $F$2="All"), IFERROR(FILTER(Calc!A18:A117, Calc!A18:A117<>""), ""), $F$2)'
  );

  var dateCondSales = '(($B$2="")+(ISNUMBER(Sales!$A$2:$A)*(Sales!$A$2:$A>=$B$2)))>0, (($D$2="")+(ISNUMBER(Sales!$A$2:$A)*(Sales!$A$2:$A<=$D$2)))>0';
  var dateCondMkt = '(($B$2="")+(ISNUMBER(Marketing!$A$2:$A)*(Marketing!$A$2:$A>=$B$2)))>0, (($D$2="")+(ISNUMBER(Marketing!$A$2:$A)*(Marketing!$A$2:$A<=$D$2)))>0';
  var totalPeriodRevExpr = 'IFERROR(SUM(FILTER(N(Sales!$D$2:$D)*N(Sales!$E$2:$E), Sales!$G$2:$G="Delivered", ' + dateCondSales + ')), 0)';
  var periodGeneralMktExpr = 'IFERROR(SUM(FILTER(N(Marketing!$G$2:$G), Marketing!$D$2:$D="General", ' + dateCondMkt + ')), 0)';

  var rows = [];
  for (var i = 0; i < DASH_SKU_MAX_ROWS; i++) {
    var r = DASH_SKU_START_ROW + i;
    var skuRevExpr = 'IFERROR(SUM(FILTER(N(Sales!$D$2:$D)*N(Sales!$E$2:$E), Sales!$C$2:$C=$A' + r + ', Sales!$G$2:$G="Delivered", ' + dateCondSales + ')), 0)';
    var skuSoldExpr = 'IFERROR(SUM(FILTER(N(Sales!$D$2:$D), Sales!$C$2:$C=$A' + r + ', Sales!$G$2:$G="Delivered", ' + dateCondSales + ')), 0)';
    var skuLandedExpr = 'N(IFERROR(INDEX(Calc!$E$18:$E$117, MATCH($A' + r + ', Calc!$A$18:$A$117, 0)), 0))';
    var skuDirectMktExpr = 'IFERROR(SUM(FILTER(N(Marketing!$G$2:$G), Marketing!$D$2:$D=$A' + r + ', ' + dateCondMkt + ')), 0)';
    var dateFilteredProfitExpr = '(' + skuRevExpr + ' - (' + skuSoldExpr + ' * ' + skuLandedExpr + ') - ' + skuDirectMktExpr + ' - IF(' + totalPeriodRevExpr + '>0, (' + skuRevExpr + '/' + totalPeriodRevExpr + ')*' + periodGeneralMktExpr + ', 0))';

    rows.push([
      // B: Stock
      '=IF($A' + r + '="", "", IFERROR(INDEX(Calc!$I$18:$I$117, MATCH($A' + r + ', Calc!$A$18:$A$117, 0)), 0))',
      // C: Profit (BDT)
      '=IF($A' + r + '="", "", IF(AND($B$2="", $D$2=""), IFERROR(INDEX(Calc!$Q$18:$Q$117, MATCH($A' + r + ', Calc!$A$18:$A$117, 0)), 0), ' + dateFilteredProfitExpr + '))',
      // D: Margin %
      '=IF($A' + r + '="", "", IF(AND($B$2="", $D$2=""), IFERROR(INDEX(Calc!$R$18:$R$117, MATCH($A' + r + ', Calc!$A$18:$A$117, 0)), ""), IF(' + skuRevExpr + '>0, C' + r + '/(' + skuRevExpr + '), "")))',
      // E: Status
      '=IF($A' + r + '="", "", IF(C' + r + '<0, "Losing Money", IF(B' + r + '<=Settings!$D$2, "Low Stock", "Healthy")))'
    ]);
  }

  sheet.getRange(DASH_SKU_START_ROW, 2, DASH_SKU_MAX_ROWS, 4).setFormulas(rows);
  sheet.getRange(DASH_SKU_START_ROW, 2, DASH_SKU_MAX_ROWS, 1).setNumberFormat('#,##0');
  sheet.getRange(DASH_SKU_START_ROW, 3, DASH_SKU_MAX_ROWS, 1).setNumberFormat('#,##0.00');
  sheet.getRange(DASH_SKU_START_ROW, 4, DASH_SKU_MAX_ROWS, 1).setNumberFormat('0.0%');
  sheet.getRange(DASH_SKU_START_ROW, 5, DASH_SKU_MAX_ROWS, 1).setHorizontalAlignment('center').setFontWeight('bold');

  // Status-only conditional colors on column E
  var statusRange = sheet.getRange(DASH_SKU_START_ROW, 5, DASH_SKU_MAX_ROWS, 1);
  var rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Healthy')
      .setBackground('#dcfce7')
      .setFontColor('#166534')
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Low Stock')
      .setBackground('#fef3c7')
      .setFontColor('#92400e')
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Losing Money')
      .setBackground('#fee2e2')
      .setFontColor('#991b1b')
      .setRanges([statusRange])
      .build()
  ];
  sheet.setConditionalFormatRules(rules);
}

/**
 * Sets column widths, frozen rows, and read-only warning protection
 * (leaving filter cells B2, D2, F2 editable without warnings).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyDashboardLayoutAndProtection_(sheet) {
  var widths = [190, 175, 175, 175, 185, 220];
  for (var col = 1; col <= widths.length; col++) {
    sheet.setColumnWidth(col, widths[col - 1]);
  }
  sheet.setFrozenRows(2);

  var protection = sheet.protect();
  protection.setDescription('Dashboard is read-only; only filter cells B2, D2, F2 are editable.');
  protection.setUnprotectedRanges([
    sheet.getRange('B2'),
    sheet.getRange('D2'),
    sheet.getRange('F2')
  ]);
  protection.setWarningOnly(true);
}

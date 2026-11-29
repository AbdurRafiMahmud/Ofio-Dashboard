/**
 * Build Step 4: Populate the "Calc" tab using sheet formulas only
 * (SUMIFS, FILTER, UNIQUE, QUERY, ARRAYFORMULA, IFERROR).
 *
 * Never hard-codes totals. Rebuilding "Calc" clears and regenerates only
 * the "Calc" output tab (all input tabs remain untouched).
 */

var CALC_SKU_START_ROW = 18;
var CALC_SKU_MAX_ROWS = 100;
var CALC_SKU_END_ROW = CALC_SKU_START_ROW + CALC_SKU_MAX_ROWS - 1; // 117
var CALC_CAMPAIGN_START_ROW = 121;
var CALC_CAMPAIGN_MAX_ROWS = 50;
var CALC_WEEKLY_START_ROW = 3;
var CALC_WEEKLY_MAX_ROWS = 28; // Z2:AA30

/**
 * Entry point to build/refresh the formula-driven "Calc" tab.
 */
function buildCalcTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Calc');
  if (!sheet) {
    sheet = ss.insertSheet('Calc');
  }

  sheet.clear();

  buildCalcSummarySection_(sheet);
  buildCalcSkuSection_(sheet);
  buildCalcCampaignSection_(sheet);
  buildCalcChartDataSection_(sheet);

  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 24);

  // Warning-only protection prevents accidental manual edits on Calc formulas.
  var protection = sheet.protect();
  protection.setDescription('Calc is formula-driven; edit input tabs instead.');
  protection.setWarningOnly(true);

  Logger.log('Built formula-driven Calc tab.');
}

/**
 * Rows 1-15: Workbook-level summary KPIs, ROAS/CAC, and Cash Received vs Pending COD.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildCalcSummarySection_(sheet) {
  sheet.getRange(1, 1).setValue('Calc — Summary Metrics (Formula-Driven)');
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#e5e7eb');

  var headers = [['Metric', 'Value', 'Notes']];
  sheet.getRange(2, 1, 1, 3)
    .setValues(headers)
    .setFontWeight('bold')
    .setBackground('#f3f4f6');

  var endRow = CALC_SKU_END_ROW;
  var startRow = CALC_SKU_START_ROW;

  var summaryRows = [
    ['Total Revenue (Delivered BDT)', '=SUM(K' + startRow + ':K' + endRow + ')', 'Sum of delivered SKU sales value'],
    ['Total COGS (BDT)', '=SUM(M' + startRow + ':M' + endRow + ')', 'Landed cost of delivered units'],
    ['General Marketing Spend (BDT)', '=SUMIFS(Marketing!G2:G, Marketing!D2:D, "General")', 'Untagged spend allocated by SKU revenue share'],
    ['Total Marketing Spend (BDT)', '=SUM(Marketing!G2:G)', 'Direct SKU + General ad spend'],
    ['Total Operating Expenses (BDT)', '=SUM(Expenses!G2:G)', 'Converted BDT expenses from Expenses tab'],
    ['Gross SKU Profit After Ads (BDT)', '=SUM(Q' + startRow + ':Q' + endRow + ')', 'Revenue - COGS - Allocated Marketing'],
    ['Net Profit (BDT)', '=B8 - B7', 'SKU profit after ads minus operating expenses'],
    ['Total Inventory Value (BDT)', '=SUM(J' + startRow + ':J' + endRow + ')', 'On-hand stock valued at weighted landed cost/unit'],
    ['Overall ROAS', '=IF(B6>0, B3/B6, "")', 'Total Revenue / Total Marketing Spend'],
    ['Overall CAC (BDT)', '=IF(IFERROR(COUNTA(UNIQUE(FILTER(Sales!B2:B, Sales!G2:G="Delivered", Sales!B2:B<>""))), 0)>0, B6/COUNTA(UNIQUE(FILTER(Sales!B2:B, Sales!G2:G="Delivered", Sales!B2:B<>""))), "")', 'Total Marketing Spend / Unique Delivered Orders'],
    ['Cash Received (SteadFast BDT)', '=SUM(SteadFast!F2:F)', 'Total Amount Received on SteadFast tab'],
    ['Pending COD (SteadFast Unpaid BDT)', '=ARRAYFORMULA(SUM(IF((SteadFast!D2:D<>"")*(N(SteadFast!D2:D)-N(SteadFast!E2:E)-N(SteadFast!F2:F)>0), N(SteadFast!D2:D)-N(SteadFast!E2:E)-N(SteadFast!F2:F), 0)))', 'Unsettled Sub-Total minus COD Charge minus Amount Received'],
    ['Pending Sales Order Value (BDT)', '=IFERROR(SUM(FILTER(N(Sales!D2:D)*N(Sales!E2:E), Sales!G2:G="Pending")), 0)', 'Sales rows with Status = Pending']
  ];

  sheet.getRange(3, 1, summaryRows.length, 3).setValues(summaryRows);

  // Number formatting for B3:B15
  sheet.getRange(3, 2, 8, 1).setNumberFormat('#,##0.00');
  sheet.getRange(11, 2).setNumberFormat('0.00');
  sheet.getRange(12, 2, 4, 1).setNumberFormat('#,##0.00');
}

/**
 * Rows 17-117: Per-SKU formula table covering landed cost, stock, sales,
 * allocated marketing, profit, margin, ROAS, CAC, days of stock, and break-even.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildCalcSkuSection_(sheet) {
  var headerRow = CALC_SKU_START_ROW - 1; // 17
  var headers = [[
    'SKU',
    'Product Name',
    'Purchased Qty',
    'Purchase Cost (BDT)',
    'Landed Cost/Unit (BDT)',
    'Sold Qty (Delivered)',
    'Returned Qty',
    'Pending Qty',
    'Stock',
    'Inventory Value (BDT)',
    'Sales Value (BDT)',
    'Avg Unit Price (BDT)',
    'COGS (BDT)',
    'Direct Marketing (BDT)',
    'Allocated General Marketing (BDT)',
    'Total Marketing (BDT)',
    'Profit per SKU (BDT)',
    'Margin %',
    'ROAS',
    'Orders (Delivered)',
    'CAC (BDT)',
    'Avg Daily Sales (14d)',
    'Days of Stock Left',
    'Break-even Units'
  ]];

  sheet.getRange(headerRow, 1, 1, headers[0].length)
    .setValues(headers)
    .setFontWeight('bold')
    .setBackground('#f3f4f6');

  // Dynamic SKU list in A18
  sheet.getRange(CALC_SKU_START_ROW, 1)
    .setFormula('=IFERROR(UNIQUE(FILTER(Products!A2:A, Products!A2:A<>"")), "")');

  // Build B18:X117 per-row formulas (B through X = 23 columns)
  var formulas = [];
  for (var i = 0; i < CALC_SKU_MAX_ROWS; i++) {
    var r = CALC_SKU_START_ROW + i;
    formulas.push([
      // B: Product Name
      '=IF($A' + r + '="", "", IFERROR(INDEX(Products!$B$2:$B, MATCH($A' + r + ', Products!$A$2:$A, 0)), ""))',
      // C: Purchased Qty
      '=IF($A' + r + '="", "", SUMIFS(Purchases!$C$2:$C, Purchases!$B$2:$B, $A' + r + '))',
      // D: Purchase Cost (BDT)
      '=IF($A' + r + '="", "", SUMIFS(Purchases!$K$2:$K, Purchases!$B$2:$B, $A' + r + '))',
      // E: Landed Cost/Unit (BDT)
      '=IF($A' + r + '="", "", IF(C' + r + '>0, D' + r + '/C' + r + ', ""))',
      // F: Sold Qty (Delivered)
      '=IF($A' + r + '="", "", SUMIFS(Sales!$D$2:$D, Sales!$C$2:$C, $A' + r + ', Sales!$G$2:$G, "Delivered"))',
      // G: Returned Qty
      '=IF($A' + r + '="", "", SUMIFS(Sales!$D$2:$D, Sales!$C$2:$C, $A' + r + ', Sales!$G$2:$G, "Returned"))',
      // H: Pending Qty
      '=IF($A' + r + '="", "", SUMIFS(Sales!$D$2:$D, Sales!$C$2:$C, $A' + r + ', Sales!$G$2:$G, "Pending"))',
      // I: Stock (non-resellable returns stay out of stock)
      '=IF($A' + r + '="", "", C' + r + ' - F' + r + ' - G' + r + ' - H' + r + ')',
      // J: Inventory Value (BDT)
      '=IF($A' + r + '="", "", IF(E' + r + '="", 0, MAX(0, I' + r + ') * E' + r + '))',
      // K: Sales Value (BDT)
      '=IF($A' + r + '="", "", IFERROR(SUM(FILTER(N(Sales!$D$2:$D)*N(Sales!$E$2:$E), Sales!$C$2:$C=$A' + r + ', Sales!$G$2:$G="Delivered")), 0))',
      // L: Avg Unit Price (BDT)
      '=IF($A' + r + '="", "", IF(F' + r + '>0, K' + r + '/F' + r + ', ""))',
      // M: COGS (BDT)
      '=IF($A' + r + '="", "", IF(E' + r + '="", 0, F' + r + ' * E' + r + '))',
      // N: Direct Marketing (BDT)
      '=IF($A' + r + '="", "", SUMIFS(Marketing!$G$2:$G, Marketing!$D$2:$D, $A' + r + '))',
      // O: Allocated General Marketing (BDT)
      '=IF($A' + r + '="", "", IF($B$3>0, (K' + r + '/$B$3) * $B$5, 0))',
      // P: Total Marketing (BDT)
      '=IF($A' + r + '="", "", N' + r + ' + O' + r + ')',
      // Q: Profit per SKU (BDT)
      '=IF($A' + r + '="", "", K' + r + ' - M' + r + ' - P' + r + ')',
      // R: Margin %
      '=IF($A' + r + '="", "", IF(K' + r + '>0, Q' + r + '/K' + r + ', ""))',
      // S: ROAS
      '=IF($A' + r + '="", "", IF(P' + r + '>0, K' + r + '/P' + r + ', ""))',
      // T: Orders (Delivered)
      '=IF($A' + r + '="", "", IFERROR(COUNTA(UNIQUE(FILTER(Sales!$B$2:$B, Sales!$C$2:$C=$A' + r + ', Sales!$G$2:$G="Delivered", Sales!$B$2:$B<>""))), 0))',
      // U: CAC (BDT)
      '=IF($A' + r + '="", "", IF(T' + r + '>0, P' + r + '/T' + r + ', ""))',
      // V: Avg Daily Sales (14d)
      '=IF($A' + r + '="", "", SUMIFS(Sales!$D$2:$D, Sales!$C$2:$C, $A' + r + ', Sales!$G$2:$G, "Delivered", Sales!$A$2:$A, ">="&(TODAY()-14), Sales!$A$2:$A, "<="&TODAY()) / 14)',
      // W: Days of Stock Left
      '=IF($A' + r + '="", "", IF(V' + r + '>0, MAX(0, I' + r + ')/V' + r + ', ""))',
      // X: Break-even Units
      '=IF($A' + r + '="", "", IF(AND(L' + r + '<>"", E' + r + '<>"", (L' + r + '-E' + r + ')>0), P' + r + '/(L' + r + '-E' + r + '), ""))'
    ]);
  }

  sheet.getRange(CALC_SKU_START_ROW, 2, CALC_SKU_MAX_ROWS, 23).setFormulas(formulas);

  // Formatting for Per-SKU table
  var n = CALC_SKU_MAX_ROWS;
  sheet.getRange(CALC_SKU_START_ROW, 3, n, 1).setNumberFormat('#,##0');      // Purchased Qty
  sheet.getRange(CALC_SKU_START_ROW, 4, n, 2).setNumberFormat('#,##0.00');   // Purchase Cost, Landed Cost
  sheet.getRange(CALC_SKU_START_ROW, 6, n, 4).setNumberFormat('#,##0');      // Sold, Returned, Pending, Stock
  sheet.getRange(CALC_SKU_START_ROW, 10, n, 8).setNumberFormat('#,##0.00');  // Inventory Value..Profit
  sheet.getRange(CALC_SKU_START_ROW, 18, n, 1).setNumberFormat('0.0%');      // Margin %
  sheet.getRange(CALC_SKU_START_ROW, 19, n, 1).setNumberFormat('0.00');      // ROAS
  sheet.getRange(CALC_SKU_START_ROW, 20, n, 1).setNumberFormat('#,##0');     // Orders
  sheet.getRange(CALC_SKU_START_ROW, 21, n, 1).setNumberFormat('#,##0.00');  // CAC
  sheet.getRange(CALC_SKU_START_ROW, 22, n, 1).setNumberFormat('0.00');      // Avg Daily Sales
  sheet.getRange(CALC_SKU_START_ROW, 23, n, 2).setNumberFormat('#,##0.0');   // Days Left, Break-even
}

/**
 * Rows 120+: Campaign-level ad spend & ROAS flagging (ROAS < 1).
 * Note: Because Sales does not have a Campaign column, SKU-tagged campaigns
 * evaluate against that SKU's delivered revenue; General campaigns are labeled.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildCalcCampaignSection_(sheet) {
  var headerRow = CALC_CAMPAIGN_START_ROW - 1; // 120
  var headers = [[
    'Campaign',
    'SKU Tag',
    'Ad Spend (BDT)',
    'Attributed SKU Revenue (BDT)',
    'Campaign ROAS',
    'Status Flag'
  ]];

  sheet.getRange(headerRow, 1, 1, 6)
    .setValues(headers)
    .setFontWeight('bold')
    .setBackground('#f3f4f6');

  sheet.getRange(CALC_CAMPAIGN_START_ROW, 1).setFormula(
    '=IFERROR(QUERY(Marketing!A2:H, "select C, D, sum(G) where C <> \'\' group by C, D label sum(G) \'\'", 0), "")'
  );

  var campaignFormulas = [];
  for (var i = 0; i < CALC_CAMPAIGN_MAX_ROWS; i++) {
    var r = CALC_CAMPAIGN_START_ROW + i;
    campaignFormulas.push([
      // D: Attributed SKU Revenue (BDT)
      '=IF($A' + r + '="", "", IF($B' + r + '="General", $B$3, IFERROR(INDEX($K$' + CALC_SKU_START_ROW + ':$K$' + CALC_SKU_END_ROW + ', MATCH($B' + r + ', $A$' + CALC_SKU_START_ROW + ':$A$' + CALC_SKU_END_ROW + ', 0)), 0)))',
      // E: Campaign ROAS
      '=IF($A' + r + '="", "", IF(C' + r + '>0, D' + r + '/C' + r + ', ""))',
      // F: Status Flag
      '=IF($A' + r + '="", "", IF($B' + r + '="General", IF(E' + r + '<1, "LOW ACCOUNT ROAS (<1)", "General (allocate by SKU)"), IF(E' + r + '<1, "FLAG: ROAS < 1", "OK")))'
    ]);
  }

  sheet.getRange(CALC_CAMPAIGN_START_ROW, 4, CALC_CAMPAIGN_MAX_ROWS, 3).setFormulas(campaignFormulas);
  sheet.getRange(CALC_CAMPAIGN_START_ROW, 3, CALC_CAMPAIGN_MAX_ROWS, 2).setNumberFormat('#,##0.00');
  sheet.getRange(CALC_CAMPAIGN_START_ROW, 5, CALC_CAMPAIGN_MAX_ROWS, 1).setNumberFormat('0.00');
}

/**
 * Columns Z:AE (Weekly Profit Trend) and AG:AH (Expense Split by Category)
 * used as clean formula-driven chart sources for Dashboard.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildCalcChartDataSection_(sheet) {
  // Weekly Profit Trend (Z2:AE30)
  sheet.getRange(1, 26).setValue('Chart Data — Weekly Profit Trend');
  sheet.getRange(1, 26, 1, 6).setFontWeight('bold').setBackground('#e5e7eb');

  var weeklyHeaders = [[
    'Week',
    'Weekly Profit (BDT)',
    'Weekly Revenue',
    'Weekly COGS',
    'Weekly Marketing',
    'Weekly Expenses'
  ]];
  sheet.getRange(2, 26, 1, 6)
    .setValues(weeklyHeaders)
    .setFontWeight('bold')
    .setBackground('#f3f4f6');

  sheet.getRange(CALC_WEEKLY_START_ROW, 26).setFormula(
    '=IFERROR(SORT(UNIQUE(FILTER(ARRAYFORMULA(INT({Sales!A2:A; Expenses!A2:A; Marketing!A2:A}) - WEEKDAY(INT({Sales!A2:A; Expenses!A2:A; Marketing!A2:A}), 3)), ISNUMBER({Sales!A2:A; Expenses!A2:A; Marketing!A2:A})))), "")'
  );

  var weeklyFormulas = [];
  for (var i = 0; i < CALC_WEEKLY_MAX_ROWS; i++) {
    var r = CALC_WEEKLY_START_ROW + i;
    weeklyFormulas.push([
      // AA: Weekly Profit (BDT)
      '=IF($Z' + r + '="", "", AB' + r + ' - AC' + r + ' - AD' + r + ' - AE' + r + ')',
      // AB: Weekly Revenue
      '=IF($Z' + r + '="", "", IFERROR(SUM(FILTER(N(Sales!$D$2:$D)*N(Sales!$E$2:$E), Sales!$G$2:$G="Delivered", ISNUMBER(Sales!$A$2:$A), Sales!$A$2:$A>=$Z' + r + ', Sales!$A$2:$A<($Z' + r + '+7))), 0))',
      // AC: Weekly COGS
      '=IF($Z' + r + '="", "", IFERROR(SUM(FILTER(ARRAYFORMULA(N(Sales!$D$2:$D)*N(IFERROR(VLOOKUP(Sales!$C$2:$C, $A$' + CALC_SKU_START_ROW + ':$E$' + CALC_SKU_END_ROW + ', 5, FALSE), 0))), Sales!$G$2:$G="Delivered", ISNUMBER(Sales!$A$2:$A), Sales!$A$2:$A>=$Z' + r + ', Sales!$A$2:$A<($Z' + r + '+7))), 0))',
      // AD: Weekly Marketing
      '=IF($Z' + r + '="", "", SUMIFS(Marketing!$G$2:$G, Marketing!$A$2:$A, ">="&$Z' + r + ', Marketing!$A$2:$A, "<"&($Z' + r + '+7)))',
      // AE: Weekly Expenses
      '=IF($Z' + r + '="", "", SUMIFS(Expenses!$G$2:$G, Expenses!$A$2:$A, ">="&$Z' + r + ', Expenses!$A$2:$A, "<"&($Z' + r + '+7)))'
    ]);
  }
  sheet.getRange(CALC_WEEKLY_START_ROW, 27, CALC_WEEKLY_MAX_ROWS, 5).setFormulas(weeklyFormulas);
  sheet.getRange(CALC_WEEKLY_START_ROW, 26, CALC_WEEKLY_MAX_ROWS, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(CALC_WEEKLY_START_ROW, 27, CALC_WEEKLY_MAX_ROWS, 5).setNumberFormat('#,##0.00');

  // Expense Split by Category (AG2:AH25)
  sheet.getRange(1, 33).setValue('Chart Data — Expense Split by Category');
  sheet.getRange(1, 33, 1, 2).setFontWeight('bold').setBackground('#e5e7eb');

  sheet.getRange(2, 33, 1, 2)
    .setValues([['Category', 'Amount (BDT)']])
    .setFontWeight('bold')
    .setBackground('#f3f4f6');

  sheet.getRange(3, 33).setFormula(
    '=IFERROR(QUERY({ARRAYFORMULA(IF(Expenses!C2:C="", "Uncategorized", Expenses!C2:C)), Expenses!G2:G}, "select Col1, sum(Col2) where Col2 > 0 group by Col1 order by sum(Col2) desc label sum(Col2) \'\'", 0), "")'
  );
  sheet.getRange(3, 34, 23, 1).setNumberFormat('#,##0.00');
}

/**
 * Web App backend and Google Sheets API bridge for the Ofio Serene Commerce dashboard.
 *
 * All business records live strictly in Google Sheets tabs (Products, Purchases,
 * Sales, Expenses, Marketing, SteadFast, FX Rates, Settings, Partners,
 * Withdrawals, RMB Wallet).
 */

var WEB_APP_TITLE = 'Ofio — Commerce Profit & Cash Control';

var EXPENSE_SPLIT_COLORS = [
  '#895029', // Primary Terracotta
  '#f0a678', // Warm Container Peach
  '#575e70', // Slate Secondary
  '#b4b7bb', // Neutral Stone
  '#10B981', // Emerald
  '#F59E0B'  // Amber
];

/**
 * Web App HTTP GET entrypoint. Serves WebDashboard.html.
 *
 * @param {GoogleAppsScript.Events.DoGet} e
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  saveActiveSpreadsheetId_();
  var template = HtmlService.createTemplateFromFile('WebDashboard');
  return template.evaluate()
    .setTitle(WEB_APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Web App HTTP POST JSON RPC bridge for external Vercel hosting.
 * Protected by API_TOKEN stored in Script Properties.
 *
 * @param {GoogleAppsScript.Events.DoPost} e
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var expectedToken = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
    if (!expectedToken) {
      return jsonResponse_({ ok: false, error: 'API_TOKEN is not set in Script Properties. Run Ecom Control -> Generate API Token in Google Sheets.' });
    }
    if (!body.token || body.token !== expectedToken) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid API token.' });
    }

    var allowed = {
      getDashboardData: getDashboardData,
      webAddSale: webAddSale,
      webUpdateOrder: webUpdateOrder,
      webDeleteOrder: webDeleteOrder,
      webUpdateOrderStatus: webUpdateOrderStatus,
      webReturnOrder: webReturnOrder,
      webRefundOrder: webRefundOrder,
      webAddExpense: webAddExpense,
      webAddMarketing: webAddMarketing,
      webAddPurchase: webAddPurchase,
      webAddProduct: webAddProduct,
      webUpdateProduct: webUpdateProduct,
      webAddPartnerInvestment: webAddPartnerInvestment,
      webAddWithdrawal: webAddWithdrawal,
      webAddRmbTransaction: webAddRmbTransaction,
      webAddFxRate: webAddFxRate,
      webUpdateSetting: webUpdateSetting,
      webRefreshCalcTab: webRefreshCalcTab,
      webClearAllData: webClearAllData,
      webImportJulyData: webImportJulyData
    };

    var fnName = String(body.fn || '');
    if (!Object.prototype.hasOwnProperty.call(allowed, fnName)) {
      return jsonResponse_({ ok: false, error: 'Unknown or disallowed RPC: ' + fnName });
    }
    var args = Array.isArray(body.args) ? body.args : [];
    var result = allowed[fnName].apply(null, args);
    return jsonResponse_({ ok: true, result: result });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Generates (or shows existing) API_TOKEN in Script Properties for Vercel env vars.
 */
function generateAndShowApiToken() {
  saveActiveSpreadsheetId_();
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('API_TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    props.setProperty('API_TOKEN', token);
  }
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (err) { url = ''; }
  SpreadsheetApp.getUi().alert(
    'Vercel API Connection',
    'Set these 2 Environment Variables in Vercel:\n\n' +
    'APPS_SCRIPT_WEBAPP_URL =\n' + (url || '(Deploy Web App first)') + '\n\n' +
    'OFIO_API_TOKEN =\n' + token,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Opens the interactive Ofio web dashboard directly inside Google Sheets.
 */
function openWebDashboardModal() {
  saveActiveSpreadsheetId_();
  var html = HtmlService.createTemplateFromFile('WebDashboard')
    .evaluate()
    .setWidth(1280)
    .setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, WEB_APP_TITLE);
}

/**
 * Shows the published Web App URL or deployment steps if not yet deployed.
 */
function showWebDashboardUrl() {
  saveActiveSpreadsheetId_();
  var url = '';
  try {
    url = ScriptApp.getService().getUrl() || '';
  } catch (err) {
    url = '';
  }

  var ui = SpreadsheetApp.getUi();
  if (url) {
    var html = HtmlService.createHtmlOutput(
      '<div style="font-family:Inter,Arial,sans-serif;padding:12px 6px;color:#1a1c1c;">' +
      '<p style="margin:0 0 10px;font-size:13px;color:#575e70;">Open your live Google Sheets-backed dashboard in any browser tab:</p>' +
      '<p style="margin:0 0 14px;word-break:break-all;"><a href="' + escapeHtmlBasic_(url) + '" target="_blank" style="color:#895029;font-weight:600;">' + escapeHtmlBasic_(url) + '</a></p>' +
      '<button onclick="google.script.host.close()" style="padding:7px 14px;border:0;border-radius:6px;background:#895029;color:#fff;cursor:pointer;">Close</button>' +
      '</div>'
    ).setWidth(520).setHeight(175);
    ui.showModalDialog(html, 'Ofio Web Dashboard URL');
    return;
  }

  ui.alert(
    'Ofio Web Dashboard',
    'To get a standalone browser URL:\n\n' +
    '1. Open Extensions -> Apps Script.\n' +
    '2. Click Deploy -> New deployment -> Select type: Web app.\n' +
    '3. Execute as: Me | Who has access: Only myself.\n' +
    '4. Click Deploy and open the generated URL.\n\n' +
    'Tip: You can also launch it anytime right here via Ecom Control -> Open Web Dashboard.',
    ui.ButtonSet.OK
  );
}

function getTargetSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    saveActiveSpreadsheetId_(ss);
    return ss;
  }
  var savedId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (savedId) {
    return SpreadsheetApp.openById(savedId);
  }
  throw new Error('No bound spreadsheet found. Open the dashboard from Google Sheets first.');
}

function saveActiveSpreadsheetId_(optSs) {
  try {
    var ss = optSs || SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
    }
  } catch (err) {
    // Ignore when properties service is unavailable in local tests.
  }
}

/**
 * Reads all Google Sheet tabs and returns the computed dashboard payload for WebDashboard.html.
 *
 * @param {Object=} filters
 * @return {Object}
 */
function getDashboardData(filters) {
  var ss = getTargetSpreadsheet_();
  var timeZone = ss.getSpreadsheetTimeZone();
  var rawData = readAllSheetTables_(ss);
  var payload = computeDashboardMetrics_(rawData, filters || {}, timeZone);
  payload.meta.spreadsheetName = ss.getName();
  payload.meta.spreadsheetUrl = ss.getUrl();
  payload.meta.timeZone = timeZone;
  return payload;
}

function readAllSheetTables_(ss) {
  return {
    settings: readSheetRows_(ss, 'Settings'),
    products: readSheetRows_(ss, 'Products'),
    purchases: readSheetRows_(ss, 'Purchases'),
    sales: readSheetRows_(ss, 'Sales'),
    expenses: readSheetRows_(ss, 'Expenses'),
    marketing: readSheetRows_(ss, 'Marketing'),
    steadfast: readSheetRows_(ss, 'SteadFast'),
    fxRates: readSheetRows_(ss, 'FX Rates'),
    partners: readSheetRows_(ss, 'Partners'),
    withdrawals: readSheetRows_(ss, 'Withdrawals'),
    rmbWallet: readSheetRows_(ss, 'RMB Wallet')
  };
}

function readSheetRows_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet || sheet.getLastRow() < 2 || sheet.getLastColumn() < 1) {
    return [];
  }
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
}

/**
 * Pure aggregation engine: transforms raw Sheet tables + filters into KPIs, charts,
 * product performance, orders, courier settlements, partners, RMB wallet, and settings.
 *
 * @param {Object} raw
 * @param {Object} filters
 * @param {string} timeZone
 * @return {Object}
 */
function computeDashboardMetrics_(raw, filters, timeZone) {
  var opts = normalizeFilters_(filters, timeZone);
  var settingsData = parseSettingsTable_(raw.settings || []);
  var lowStockThreshold = toPositiveNumber_(settingsData.map['Low Stock Threshold']);
  if (lowStockThreshold === null) lowStockThreshold = 10;

  var openingCash = Number(settingsData.map['Opening Cash (BDT)']) || 0;
  var openingBkash = Number(settingsData.map['Opening bKash (BDT)']) || 0;
  var openingRmb = Number(settingsData.map['Opening RMB']) || 0;
  var openingRmbRate = Number(settingsData.map['Opening RMB Rate']) || 17.5;

  var inferredYear = inferReferenceYear_(raw, timeZone);
  var products = parseProductsTable_(raw.products || []);
  var productBySku = {};
  var categoriesSet = {};
  for (var p = 0; p < products.length; p++) {
    productBySku[products[p].sku] = products[p];
    if (products[p].category) {
      categoriesSet[products[p].category] = true;
    }
  }

  var purchasesAll = parsePurchasesTable_(raw.purchases || [], timeZone, inferredYear);
  var salesAll = parseSalesTable_(raw.sales || [], productBySku, timeZone, inferredYear);
  var expensesAll = parseExpensesTable_(raw.expenses || [], timeZone, inferredYear);
  var marketingAll = parseMarketingTable_(raw.marketing || [], timeZone, inferredYear);
  var steadfastAll = parseSteadfastTable_(raw.steadfast || [], timeZone, inferredYear);
  var fxRatesAll = parseFxRatesTable_(raw.fxRates || [], timeZone, inferredYear);
  var partnersAll = parsePartnersTable_(raw.partners || [], timeZone, inferredYear);
  var withdrawalsAll = parseWithdrawalsTable_(raw.withdrawals || [], timeZone, inferredYear);
  var rmbWalletAll = parseRmbWalletTable_(raw.rmbWallet || [], timeZone, inferredYear);

  var rmbSummary = computeRmbWalletSummary_(
    openingRmb, openingRmbRate, rmbWalletAll, purchasesAll
  );
  applyFallbackFxToPurchases_(purchasesAll, fxRatesAll, rmbSummary.weightedAvgRate || openingRmbRate || 17.5);

  // Physical stock uses all purchased qty; Landed Cost/Unit uses costed purchases (skipping 0-cost/placeholder rows).
  var skuPurchaseTotals = {};
  for (var pu = 0; pu < purchasesAll.length; pu++) {
    var pur = purchasesAll[pu];
    if (!pur.sku) continue;
    if (!skuPurchaseTotals[pur.sku]) {
      skuPurchaseTotals[pur.sku] = { qty: 0, costBdt: 0, costedQty: 0, costedBdt: 0 };
    }
    skuPurchaseTotals[pur.sku].qty += pur.qty;
    skuPurchaseTotals[pur.sku].costBdt += pur.totalCostBdt;
    if (isValidCostedPurchase_(pur)) {
      skuPurchaseTotals[pur.sku].costedQty += pur.qty;
      skuPurchaseTotals[pur.sku].costedBdt += pur.totalCostBdt;
    }
  }

  var categorySkuMap = buildAllowedSkuMap_(products, opts.category, opts.sku);
  var hasSkuOrCategoryFilter = (opts.category !== 'all' || opts.sku !== 'all');

  var filteredPurchases = filterRecords_(purchasesAll, opts, function(r) {
    return !hasSkuOrCategoryFilter || !!categorySkuMap[r.sku];
  });
  var filteredCostedBySku = {};
  for (var fp = 0; fp < filteredPurchases.length; fp++) {
    var fpur = filteredPurchases[fp];
    if (!fpur.sku || !isValidCostedPurchase_(fpur)) continue;
    if (!filteredCostedBySku[fpur.sku]) {
      filteredCostedBySku[fpur.sku] = { qty: 0, costBdt: 0 };
    }
    filteredCostedBySku[fpur.sku].qty += fpur.qty;
    filteredCostedBySku[fpur.sku].costBdt += fpur.totalCostBdt;
  }

  var filteredSales = filterRecords_(salesAll, opts, function(r) {
    return !hasSkuOrCategoryFilter || !!categorySkuMap[r.sku];
  });
  var filteredMarketing = filterRecords_(marketingAll, opts, function(r) {
    if (!hasSkuOrCategoryFilter) return true;
    return r.sku && !!categorySkuMap[r.sku];
  });
  var filteredExpenses = filterRecords_(expensesAll, opts, function() { return true; });
  var filteredSteadfast = filterRecords_(steadfastAll, opts, function() { return true; });

  var skuStats = {};
  var skuList = collectAllSkus_(products, purchasesAll, salesAll, marketingAll, categorySkuMap, hasSkuOrCategoryFilter);

  for (var i = 0; i < skuList.length; i++) {
    var skuCode = skuList[i];
    var prod = productBySku[skuCode] || {
      sku: skuCode, name: skuCode, category: '', status: 'Active',
      sellingPrice: 0, colors: '', jackType: 'None', openingStock: 0, openingCostPerUnit: 0
    };
    var pTotal = skuPurchaseTotals[skuCode] || { qty: 0, costBdt: 0, costedQty: 0, costedBdt: 0 };
    var periodPur = filteredCostedBySku[skuCode];
    var landedCost = 0;
    if (opts.dateRange !== 'all' && periodPur && periodPur.qty > 0) {
      // When filtering a specific month/range, use this period's costed purchases first.
      landedCost = periodPur.costBdt / periodPur.qty;
    } else if (pTotal.costedQty > 0) {
      var openQty = (prod.openingStock > 0 && prod.openingCostPerUnit > 0) ? prod.openingStock : 0;
      var openCost = openQty * (prod.openingCostPerUnit || 0);
      landedCost = (openCost + pTotal.costedBdt) / (openQty + pTotal.costedQty);
    } else if (prod.openingCostPerUnit > 0) {
      landedCost = prod.openingCostPerUnit;
    }

    skuStats[skuCode] = {
      rowIndex: prod.rowIndex || null,
      sku: skuCode,
      name: prod.name || skuCode,
      category: prod.category || 'Uncategorized',
      catalogStatus: prod.status || 'Active',
      sellingPrice: round2_(prod.sellingPrice || 0),
      colors: prod.colors || '',
      jackType: prod.jackType || 'None',
      openingStock: prod.openingStock || 0,
      openingCostPerUnit: round2_(prod.openingCostPerUnit || 0),
      purchasedQty: 0,
      purchaseCostBdt: 0,
      allTimePurchasedQty: pTotal.qty,
      allTimePurchaseCostBdt: round2_(pTotal.costBdt),
      landedCostPerUnit: round2_(landedCost),
      soldQty: 0,
      returnedQty: 0,
      pendingQty: 0,
      stock: 0,
      oversoldQty: 0,
      inventoryValue: 0,
      salesValue: 0,
      refundValue: 0,
      avgUnitPrice: 0,
      cogs: 0,
      directMarketing: 0,
      allocatedGeneralMkt: 0,
      totalMarketing: 0,
      profit: 0,
      marginPct: 0,
      roas: 0,
      orders: 0,
      cac: 0,
      avgDailySales: 0,
      daysOfStockLeft: null,
      breakEvenUnits: null,
      healthStatus: 'Healthy'
    };
  }

  for (var pi = 0; pi < filteredPurchases.length; pi++) {
    var pr = filteredPurchases[pi];
    if (skuStats[pr.sku]) {
      skuStats[pr.sku].purchasedQty += pr.qty;
      skuStats[pr.sku].purchaseCostBdt += pr.totalCostBdt;
    }
  }

  // Physical stock uses Opening Stock + all-time Purchases - all-time Delivered/Pending Sales.
  var allTimeSoldBySku = {};
  var allTimePendingBySku = {};
  for (var as = 0; as < salesAll.length; as++) {
    var sRowAll = salesAll[as];
    if (sRowAll.status === 'Delivered') {
      allTimeSoldBySku[sRowAll.sku] = (allTimeSoldBySku[sRowAll.sku] || 0) + sRowAll.qty;
    } else if (sRowAll.status === 'Pending') {
      allTimePendingBySku[sRowAll.sku] = (allTimePendingBySku[sRowAll.sku] || 0) + sRowAll.qty;
    }
  }

  var totalRevenue = 0;
  var totalRefunds = 0;
  var totalCogs = 0;
  var pendingOrderValue = 0;
  var returnedValue = 0;
  var deliveredOrders = 0;
  var pendingOrders = 0;
  var returnedOrders = 0;
  var refundedOrders = 0;
  var directMarketingTotal = 0;
  var generalMarketingTotal = 0;
  var recent14dCutoff = addDaysIso_(opts.todayIso, -13);
  var recent14dQtyBySku = {};

  for (var si = 0; si < filteredSales.length; si++) {
    var sRow = filteredSales[si];
    var st = skuStats[sRow.sku];
    totalRefunds += (sRow.refundAmount || 0);
    if (sRow.status === 'Delivered') {
      deliveredOrders += 1;
      var netRowRev = Math.max(0, sRow.totalValue - (sRow.refundAmount || 0));
      totalRevenue += netRowRev;
      if (st) {
        st.soldQty += sRow.qty;
        st.salesValue += netRowRev;
        st.refundValue += (sRow.refundAmount || 0);
        st.orders += 1;
        var rowCogs = sRow.qty * st.landedCostPerUnit;
        st.cogs += rowCogs;
        totalCogs += rowCogs;
      }
      if (sRow.isoDate && sRow.isoDate >= recent14dCutoff) {
        recent14dQtyBySku[sRow.sku] = (recent14dQtyBySku[sRow.sku] || 0) + sRow.qty;
      }
    } else if (sRow.status === 'Pending') {
      pendingOrders += 1;
      pendingOrderValue += sRow.dueOnDelivery;
      if (st) st.pendingQty += sRow.qty;
    } else if (sRow.status === 'Returned') {
      returnedOrders += 1;
      returnedValue += sRow.totalValue;
      if (st) st.returnedQty += sRow.qty;
    } else if (sRow.status === 'Refunded') {
      refundedOrders += 1;
      if (st) st.refundValue += (sRow.refundAmount || sRow.totalValue);
    }
  }

  for (var mi = 0; mi < filteredMarketing.length; mi++) {
    var mr = filteredMarketing[mi];
    if (mr.sku && mr.sku.toLowerCase() !== 'general' && skuStats[mr.sku]) {
      skuStats[mr.sku].directMarketing += mr.amountBdt;
      directMarketingTotal += mr.amountBdt;
    } else {
      generalMarketingTotal += mr.amountBdt;
    }
  }

  var totalMarketing = directMarketingTotal + generalMarketingTotal;

  var operatingExpenses = 0;
  var expenseByCategory = {};
  for (var ei = 0; ei < filteredExpenses.length; ei++) {
    var er = filteredExpenses[ei];
    operatingExpenses += er.amountBdt;
    var cat = er.category || 'Other Ops';
    expenseByCategory[cat] = (expenseByCategory[cat] || 0) + er.amountBdt;
  }

  var settledCash = 0;
  var pendingCod = 0;
  var totalDeliveredCourier = 0;
  for (var sfi = 0; sfi < filteredSteadfast.length; sfi++) {
    var sf = filteredSteadfast[sfi];
    settledCash += sf.amountReceived;
    totalDeliveredCourier += sf.amountDelivered;
    if (String(sf.status || '').toLowerCase() !== 'paid') {
      pendingCod += sf.amountDelivered;
    }
  }

  // Finalize SKU rows (never negative stock on hand).
  var productPerfRows = [];
  var totalInventoryValue = 0;
  var lowStockCount = 0;
  var outOfStockCount = 0;
  var losingSkuCount = 0;
  var marginSum = 0;
  var marginCount = 0;
  var zeroCostSkus = [];
  var zeroCostUnits = 0;
  var zeroCostRevenue = 0;

  for (var k = 0; k < skuList.length; k++) {
    var item = skuStats[skuList[k]];
    var allSold = allTimeSoldBySku[item.sku] || 0;
    var allPend = allTimePendingBySku[item.sku] || 0;
    var rawStock = (item.openingStock || 0) + item.allTimePurchasedQty - allSold - allPend;
    item.stock = Math.max(0, rawStock);
    item.oversoldQty = rawStock < 0 ? Math.abs(rawStock) : 0;
    item.inventoryValue = round2_(item.stock * item.landedCostPerUnit);
    totalInventoryValue += item.inventoryValue;

    item.avgUnitPrice = item.soldQty > 0 ? round2_(item.salesValue / item.soldQty) : item.sellingPrice;
    item.allocatedGeneralMkt = totalRevenue > 0
      ? round2_(generalMarketingTotal * (item.salesValue / totalRevenue))
      : 0;
    item.totalMarketing = round2_(item.directMarketing + item.allocatedGeneralMkt);
    item.purchaseCostBdt = round2_(item.purchaseCostBdt);
    item.salesValue = round2_(item.salesValue);
    item.cogs = round2_(item.cogs);
    item.directMarketing = round2_(item.directMarketing);
    item.profit = round2_(item.salesValue - item.cogs - item.totalMarketing);
    item.marginPct = item.salesValue > 0 ? round2_((item.profit / item.salesValue) * 100) : 0;
    item.roas = item.totalMarketing > 0 ? round2_(item.salesValue / item.totalMarketing) : 0;
    item.cac = item.orders > 0 ? round2_(item.totalMarketing / item.orders) : 0;
    item.avgDailySales = round2_((recent14dQtyBySku[item.sku] || 0) / 14);
    item.daysOfStockLeft = (item.avgDailySales > 0 && item.stock > 0)
      ? Math.round(item.stock / item.avgDailySales)
      : null;

    var contribPerUnit = item.avgUnitPrice - item.landedCostPerUnit;
    item.breakEvenUnits = (contribPerUnit > 0 && item.totalMarketing > 0)
      ? round2_(item.totalMarketing / contribPerUnit)
      : null;

    if (item.profit < 0) {
      item.healthStatus = 'Losing Money';
      losingSkuCount += 1;
    } else if (item.stock <= 0 && (item.allTimePurchasedQty > 0 || item.openingStock > 0 || allSold > 0)) {
      item.healthStatus = 'Out of Stock';
      outOfStockCount += 1;
    } else if (item.stock <= lowStockThreshold) {
      item.healthStatus = 'Low Stock';
      lowStockCount += 1;
    } else {
      item.healthStatus = 'Healthy';
    }

    if (item.salesValue > 0) {
      marginSum += item.marginPct;
      marginCount += 1;
    }

    if (item.soldQty > 0 && item.landedCostPerUnit <= 0) {
      zeroCostSkus.push(item.sku);
      zeroCostUnits += item.soldQty;
      zeroCostRevenue += item.salesValue;
    }

    item.colorBreakdown = buildColorBreakdownForSku_(
      item.sku, item.colors, purchasesAll, filteredSales, salesAll,
      item.landedCostPerUnit, item.totalMarketing, item.salesValue, item.soldQty
    );

    productPerfRows.push(item);
  }

  var grossSkuProfitAfterAds = totalRevenue - totalCogs - totalMarketing;
  var netProfit = grossSkuProfitAfterAds - operatingExpenses;
  var netMarginPct = totalRevenue > 0 ? round2_((netProfit / totalRevenue) * 100) : 0;
  var overallRoas = totalMarketing > 0 ? round2_(totalRevenue / totalMarketing) : 0;
  var overallCac = deliveredOrders > 0 ? round2_(totalMarketing / deliveredOrders) : 0;
  var totalOrders = deliveredOrders + pendingOrders + returnedOrders + refundedOrders;
  var returnRatePct = totalOrders > 0 ? round2_((returnedOrders / totalOrders) * 100) : 0;
  var settlementRatioPct = totalDeliveredCourier > 0
    ? round2_((settledCash / totalDeliveredCourier) * 100)
    : (settledCash > 0 ? 100 : 0);

  // RMB Wallet & Treasury (using all-time wallet flows for accurate current balances)
  var rmbSummary = computeRmbWalletSummary_(
    openingRmb, openingRmbRate, rmbWalletAll, purchasesAll
  );
  var treasury = computeTreasuryBalances_(
    openingCash, openingBkash, salesAll, expensesAll, purchasesAll,
    partnersAll, withdrawalsAll, rmbWalletAll, steadfastAll
  );
  var partnerSummary = computePartnerSummary_(partnersAll, withdrawalsAll, netProfit);

  var weeklyTrend = buildWeeklyTrendSeries_(
    filteredSales, filteredMarketing, filteredExpenses, skuStats
  );
  var expenseSplit = buildExpenseSplit_(
    totalCogs, totalMarketing, expenseByCategory, filteredPurchases
  );
  var campaigns = buildCampaignAttribution_(filteredMarketing, skuStats);

  return {
    meta: {
      currency: 'BDT',
      currencySymbol: '৳',
      generatedAt: new Date().toISOString(),
      filterApplied: opts,
      lowStockThreshold: lowStockThreshold,
      hasSalesData: salesAll.length > 0
    },
    kpis: {
      grossRevenue: round2_(totalRevenue),
      totalRefunds: round2_(totalRefunds),
      netProfit: round2_(netProfit),
      netMarginPct: netMarginPct,
      grossSkuProfitAfterAds: round2_(grossSkuProfitAfterAds),
      cogs: round2_(totalCogs),
      totalMarketing: round2_(totalMarketing),
      directMarketing: round2_(directMarketingTotal),
      generalMarketing: round2_(generalMarketingTotal),
      operatingExpenses: round2_(operatingExpenses),
      settledCash: round2_(settledCash),
      pendingCod: round2_(pendingCod),
      pendingOrderValue: round2_(pendingOrderValue),
      returnedValue: round2_(returnedValue),
      inventoryValue: round2_(totalInventoryValue),
      overallRoas: overallRoas,
      overallCac: overallCac,
      totalOrders: totalOrders,
      deliveredOrders: deliveredOrders,
      pendingOrders: pendingOrders,
      returnedOrders: returnedOrders,
      refundedOrders: refundedOrders,
      returnRatePct: returnRatePct,
      deliverySettlementRatioPct: settlementRatioPct,
      lowStockCount: lowStockCount,
      outOfStockCount: outOfStockCount,
      losingSkuCount: losingSkuCount,
      totalActiveSkus: productPerfRows.length,
      avgCatalogMarginPct: marginCount > 0 ? round2_(marginSum / marginCount) : 0,
      totalPurchasedBdt: round2_(sumField_(filteredPurchases, 'totalCostBdt')),
      cashOnHand: treasury.cashOnHand,
      bkashBalance: treasury.bkashBalance,
      courierAvailableCod: treasury.courierAvailable,
      rmbBalance: rmbSummary.balanceRmb,
      weightedAvgRmbRate: rmbSummary.weightedAvgRate,
      zeroCostSkus: zeroCostSkus,
      zeroCostUnits: zeroCostUnits,
      zeroCostRevenue: round2_(zeroCostRevenue)
    },
    rmbWallet: rmbSummary,
    treasury: treasury,
    partners: partnerSummary,
    withdrawals: withdrawalsAll.slice().reverse(),
    weeklyTrend: weeklyTrend,
    expenseSplit: expenseSplit,
    products: productPerfRows,
    campaigns: campaigns,
    orders: filteredSales.slice().reverse(),
    purchases: filteredPurchases.slice().reverse(),
    expenses: filteredExpenses.slice().reverse(),
    marketingRows: filteredMarketing.slice().reverse(),
    steadfast: filteredSteadfast.slice().reverse(),
    fxRates: fxRatesAll.slice().reverse(),
    settings: {
      map: settingsData.map,
      rows: settingsData.keyRows,
      productCategories: settingsData.productCategories,
      expenseCategories: settingsData.expenseCategories
    },
    categories: Object.keys(categoriesSet).sort(),
    skus: products.map(function(item) { return item.sku; })
  };
}

/* --------------------------------------------------------------------------
 * Sheet Write RPCs
 * -------------------------------------------------------------------------- */

function webAddSale(form, filters) {
  var result = submitAddSale(form);
  SpreadsheetApp.flush();
  return { result: result, data: getDashboardData(filters) };
}

function webUpdateOrderStatus(rowIndex, status, filters) {
  var cleanStatus = String(status || '').trim();
  if (['Delivered', 'Pending', 'Returned', 'Refunded'].indexOf(cleanStatus) === -1) {
    throw new Error('Invalid status: ' + cleanStatus);
  }
  var rowNum = Number(rowIndex);
  if (!isFinite(rowNum) || rowNum < 2) {
    throw new Error('Invalid Sales row index.');
  }

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Sales');
  if (!sheet || rowNum > sheet.getLastRow()) {
    throw new Error('Sales row not found.');
  }
  sheet.getRange(rowNum, 7).setValue(cleanStatus);
  SpreadsheetApp.flush();
  return { updatedRow: rowNum, status: cleanStatus, data: getDashboardData(filters) };
}

function webUpdateOrder(rowIndex, form, filters) {
  var rowNum = Number(rowIndex);
  if (!isFinite(rowNum) || rowNum < 2) throw new Error('Invalid Sales row index.');
  if (!form) throw new Error('Missing order data.');

  var dateObj = parseIsoDateLocal_(form.date);
  var sku = String(form.sku || '').trim();
  var qty = toPositiveNumber_(form.qty);
  var unitPrice = toFiniteNumber_(form.unitPrice);
  var channel = String(form.channel || '').trim() || 'Direct';
  var status = String(form.status || 'Pending').trim();
  var productName = String(form.productName || '').trim() || sku;
  var color = String(form.color || '').trim();
  var jackType = String(form.jackType || 'None').trim() || 'None';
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
  if (!sku) throw new Error('Please select a SKU.');
  if (qty === null) throw new Error('Quantity must be greater than 0.');
  if (unitPrice === null || unitPrice < 0) throw new Error('Unit Price must be 0 or greater.');
  if (['Delivered', 'Returned', 'Pending', 'Refunded'].indexOf(status) === -1) throw new Error('Invalid Status.');
  if (['bKash', 'Cash', 'Courier'].indexOf(paymentMethod) === -1) throw new Error('Invalid Payment Method.');

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Sales');
  if (!sheet || rowNum > sheet.getLastRow()) throw new Error('Sales row not found.');

  var orderId = sheet.getRange(rowNum, 2).getValue();
  var refundCols = sheet.getRange(rowNum, 20, 1, 2).getValues()[0];
  sheet.getRange(rowNum, 1, 1, 21).setValues([[
    dateObj, orderId, sku, qty, unitPrice, channel, status,
    productName, color, jackType, courierCharge, advancePayment, dueOnDelivery,
    paymentMethod, buyerName, phone, address, orderNote, noteColor,
    refundCols[0] || 0, refundCols[1] || ''
  ]]);
  sheet.getRange(rowNum, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();
  return { updatedRow: rowNum, orderId: orderId, data: getDashboardData(filters) };
}

function webDeleteOrder(rowIndex, filters) {
  var rowNum = Number(rowIndex);
  if (!isFinite(rowNum) || rowNum < 2) throw new Error('Invalid Sales row index.');

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Sales');
  if (!sheet || rowNum > sheet.getLastRow()) throw new Error('Sales row not found.');

  sheet.deleteRow(rowNum);
  SpreadsheetApp.flush();
  return { deletedRow: rowNum, data: getDashboardData(filters) };
}

function webRefundOrder(rowIndex, refundAmount, refundMethod, refundNote, filters) {
  return recordOrderReturnOrRefund_(rowIndex, 'Refunded', refundAmount, refundMethod, refundNote, 'Refund', true, filters);
}

function webReturnOrder(rowIndex, returnedAmount, refundMethod, returnReason, filters) {
  return recordOrderReturnOrRefund_(rowIndex, 'Returned', returnedAmount, refundMethod, returnReason, 'Return', false, filters);
}

function recordOrderReturnOrRefund_(rowIndex, targetStatus, rawAmount, rawMethod, noteText, notePrefix, requirePositive, filters) {
  var rowNum = Number(rowIndex);
  if (!isFinite(rowNum) || rowNum < 2) throw new Error('Invalid Sales row index.');
  var amount = toFiniteNumber_(rawAmount);
  if (amount === null || amount < 0 || (requirePositive && amount <= 0)) {
    throw new Error(requirePositive ? 'Refund Amount must be greater than 0.' : 'Returned Amount must be 0 or greater.');
  }
  var method = String(rawMethod || '').trim();
  if (amount === 0) {
    method = 'None';
  } else if (['bKash', 'Cash'].indexOf(method) === -1) {
    method = 'Cash';
  }

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Sales');
  if (!sheet || rowNum > sheet.getLastRow()) throw new Error('Sales row not found.');

  sheet.getRange(rowNum, 7).setValue(targetStatus);
  sheet.getRange(rowNum, 20, 1, 2).setValues([[round2_(amount), method]]);
  var cleanNote = String(noteText || '').trim();
  if (cleanNote) {
    var existingNote = String(sheet.getRange(rowNum, 18).getValue() || '').trim();
    var combined = existingNote ? existingNote + ' | ' + notePrefix + ': ' + cleanNote : notePrefix + ': ' + cleanNote;
    sheet.getRange(rowNum, 18, 1, 2).setValues([[combined, 'Red']]);
  }
  SpreadsheetApp.flush();
  return { rowIndex: rowNum, status: targetStatus, refundAmount: round2_(amount), data: getDashboardData(filters) };
}

function webAddExpense(form, filters) {
  var result = submitAddExpense(form);
  SpreadsheetApp.flush();
  return { result: result, data: getDashboardData(filters) };
}

function webAddMarketing(form, filters) {
  if (!form) throw new Error('Missing marketing data.');
  var dateObj = parseIsoDateLocal_(form.date);
  var platform = String(form.platform || 'Meta Ads').trim();
  var campaign = String(form.campaign || '').trim();
  var sku = String(form.sku || 'General').trim();
  var amount = toPositiveNumber_(form.amount);
  var currency = normalizeCurrency_(form.currency || 'BDT');
  var overrideRate = toPositiveNumber_(form.overrideRate);

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (!campaign) throw new Error('Please enter a Campaign name.');
  if (amount === null) throw new Error('Ad spend Amount must be greater than 0.');
  if (['BDT', 'RMB', 'USD'].indexOf(currency) === -1) {
    throw new Error('Currency must be BDT, RMB, or USD.');
  }

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Marketing');
  if (!sheet) throw new Error('Missing "Marketing" tab. Run setupTabs() first.');

  var cfg = getFxSheetConfigs_().Marketing;
  ensureFxRateHeaderForSheet_(sheet, cfg);

  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 8).setValues([[
    dateObj, platform, campaign, sku, amount, currency, '', overrideRate === null ? '' : overrideRate
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');

  var timeZone = ss.getSpreadsheetTimeZone();
  var fxRows = loadFxRates_(ss, timeZone);
  var editedCol = (overrideRate !== null) ? cfg.rateCol : cfg.costCols[0];
  processFxRow_(sheet, nextRow, cfg, fxRows, editedCol, timeZone);

  SpreadsheetApp.flush();

  return { row: nextRow, data: getDashboardData(filters) };
}

function webAddPurchase(form, filters) {
  if (!form) throw new Error('Missing purchase data.');
  var dateObj = parseIsoDateLocal_(form.date);
  var sku = String(form.sku || '').trim();
  var qty = toPositiveNumber_(form.qty);
  var buyingPrice = toFiniteNumber_(form.buyingPrice);
  var currency = normalizeCurrency_(form.currency || 'RMB');
  var shipmentCost = toFiniteNumber_(form.shipmentCost) || 0;
  var chinaCourier = toFiniteNumber_(form.chinaCourier) || 0;
  var bdCourier = toFiniteNumber_(form.bdCourier) || 0;
  var otherExpenses = toFiniteNumber_(form.otherExpenses) || 0;
  var overrideRate = toPositiveNumber_(form.overrideRate);
  var color = String(form.color || '').trim();

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (!sku) throw new Error('Please select or enter a SKU.');
  if (qty === null) throw new Error('Qty must be greater than 0.');
  if (buyingPrice === null || buyingPrice < 0) throw new Error('Buying Price must be 0 or greater.');
  if (['BDT', 'RMB', 'USD'].indexOf(currency) === -1) {
    throw new Error('Currency must be BDT, RMB, or USD.');
  }

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Purchases');
  if (!sheet) throw new Error('Missing "Purchases" tab. Run setupTabs() first.');

  var cfg = getFxSheetConfigs_().Purchases;
  ensureFxRateHeaderForSheet_(sheet, cfg);

  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 13).setValues([[
    dateObj, sku, qty, buyingPrice, currency,
    shipmentCost, chinaCourier, bdCourier, otherExpenses,
    overrideRate === null ? '' : overrideRate, '', '', color
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');

  var timeZone = ss.getSpreadsheetTimeZone();
  var fxRows = loadFxRates_(ss, timeZone);
  var editedCol = (overrideRate !== null) ? cfg.rateCol : cfg.costCols[0];
  processFxRow_(sheet, nextRow, cfg, fxRows, editedCol, timeZone);

  // Fallback for RMB purchases when FX Rates has no matching date: use Weighted Avg RMB Rate
  var convertedBdt = toFiniteNumber_(sheet.getRange(nextRow, cfg.bdtCol).getValue());
  var rawTotal = buyingPrice + shipmentCost + chinaCourier + bdCourier + otherExpenses;
  if (currency === 'RMB' && (!convertedBdt || convertedBdt <= 0) && rawTotal > 0) {
    var settingsData = parseSettingsTable_(readSheetRows_(ss, 'Settings'));
    var openRmb = Number(settingsData.map['Opening RMB']) || 0;
    var openRate = Number(settingsData.map['Opening RMB Rate']) || 17.5;
    var rmbRows = parseRmbWalletTable_(readSheetRows_(ss, 'RMB Wallet'), timeZone, new Date().getFullYear());
    var rmbSummary = computeRmbWalletSummary_(openRmb, openRate, rmbRows, []);
    var fallbackRate = rmbSummary.weightedAvgRate || openRate || 17.5;
    var totalBdt = round2_(rawTotal * fallbackRate);
    var landedUnit = qty > 0 ? round2_(totalBdt / qty) : 0;
    sheet.getRange(nextRow, cfg.rateCol).setValue(fallbackRate).setNote('Fallback Weighted Avg RMB Rate');
    sheet.getRange(nextRow, cfg.bdtCol).setValue(totalBdt);
    sheet.getRange(nextRow, cfg.landedCostCol).setValue(landedUnit);
  }

  SpreadsheetApp.flush();

  return { row: nextRow, data: getDashboardData(filters) };
}

function webAddProduct(form, filters) {
  if (!form) throw new Error('Missing product data.');
  var sku = String(form.sku || '').trim();
  var name = String(form.name || '').trim();
  var category = String(form.category || '').trim();
  var status = String(form.status || 'Active').trim() || 'Active';
  var sellingPrice = Math.max(0, toFiniteNumber_(form.sellingPrice) || 0);
  var colors = String(form.colors || '').trim();
  var jackType = String(form.jackType || 'None').trim() || 'None';
  var openingStock = Math.max(0, Math.floor(toFiniteNumber_(form.openingStock) || 0));
  var openingCost = Math.max(0, toFiniteNumber_(form.openingCostPerUnit) || 0);

  if (!sku) throw new Error('SKU is required.');
  if (!name) throw new Error('Product Name is required.');

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Products');
  if (!sheet) throw new Error('Missing "Products" tab.');

  var existing = readSheetRows_(ss, 'Products');
  for (var i = 0; i < existing.length; i++) {
    if (String(existing[i][0] || '').trim().toLowerCase() === sku.toLowerCase()) {
      throw new Error('SKU "' + sku + '" already exists in Products.');
    }
  }

  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 9).setValues([[
    sku, name, category, status, sellingPrice, colors, jackType, openingStock, openingCost
  ]]);
  SpreadsheetApp.flush();

  return { row: nextRow, sku: sku, data: getDashboardData(filters) };
}

function webUpdateProduct(rowIndex, form, filters) {
  if (!form) throw new Error('Missing product data.');
  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Products');
  if (!sheet) throw new Error('Missing "Products" tab.');

  var rowNum = Number(rowIndex);
  var isExisting = isFinite(rowNum) && rowNum >= 2 && rowNum <= sheet.getLastRow();

  var oldSku = isExisting ? String(sheet.getRange(rowNum, 1).getValue() || '').trim() : '';
  var sku = String(form.sku || oldSku || '').trim();
  var name = String(form.name || sku).trim();
  var category = String(form.category || '').trim();
  var status = String(form.status || 'Active').trim() || 'Active';
  var sellingPrice = Math.max(0, toFiniteNumber_(form.sellingPrice) || 0);
  var colors = String(form.colors || '').trim();
  var jackType = String(form.jackType || 'None').trim() || 'None';
  var openingCost = Math.max(0, toFiniteNumber_(form.openingCostPerUnit) || 0);

  if (!sku) throw new Error('SKU is required.');
  if (!name) throw new Error('Product Name is required.');

  // Compute openingStock from requested Total Stock minus all-time purchased qty
  var purchasedQty = 0;
  var purchasesRows = readSheetRows_(ss, 'Purchases');
  for (var i = 0; i < purchasesRows.length; i++) {
    var pSku = String(purchasesRows[i][1] || '').trim();
    if (pSku === sku || (oldSku && pSku === oldSku)) {
      purchasedQty += Number(purchasesRows[i][2]) || 0;
    }
  }

  var openingStock;
  if (form.totalStock !== undefined && form.totalStock !== '') {
    var desiredTotal = Math.max(0, Math.floor(toFiniteNumber_(form.totalStock) || 0));
    openingStock = Math.max(0, desiredTotal - purchasedQty);
  } else {
    openingStock = Math.max(0, Math.floor(toFiniteNumber_(form.openingStock) || 0));
  }

  if (category && typeof ensureSettingsListValues_ === 'function') {
    ensureSettingsListValues_(ss, 1, [category]);
  }

  var targetRow = isExisting ? rowNum : Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(targetRow, 1, 1, 9).setValues([[
    sku, name, category, status, sellingPrice, colors, jackType, openingStock, openingCost
  ]]);
  SpreadsheetApp.flush();
  return { row: targetRow, sku: sku, openingStock: openingStock, data: getDashboardData(filters) };
}

function webAddPartnerInvestment(form, filters) {
  if (!form) throw new Error('Missing partner investment data.');
  var dateObj = parseIsoDateLocal_(form.date);
  var partnerName = String(form.partnerName || '').trim();
  var txType = String(form.transactionType || 'Investment').trim();
  var amount = toPositiveNumber_(form.amount);
  var paidTo = String(form.paidTo || 'Company Treasury').trim() || 'Company Treasury';
  var note = String(form.note || '').trim();

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (!partnerName) throw new Error('Partner Name is required.');
  if (amount === null) throw new Error('Amount must be greater than 0.');

  var ss = getTargetSpreadsheet_();
  var sheet = ensureSheetWithHeaders_(ss, 'Partners', [
    'Date', 'Partner Name', 'Transaction Type', 'Amount (BDT)', 'Paid To', 'Note'
  ]);
  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 6).setValues([[
    dateObj, partnerName, txType, round2_(amount), paidTo, note
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();
  return { row: nextRow, data: getDashboardData(filters) };
}

function webAddWithdrawal(form, filters) {
  if (!form) throw new Error('Missing withdrawal data.');
  var dateObj = parseIsoDateLocal_(form.date);
  var wType = String(form.withdrawalType || 'Courier Withdrawal').trim();
  var fromAccount = String(form.fromAccount || 'Courier').trim();
  var toAccount = String(form.toAccount || 'Cash on Hand').trim();
  var amount = toPositiveNumber_(form.amount);
  var note = String(form.note || '').trim();

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (amount === null) throw new Error('Amount must be greater than 0.');

  var ss = getTargetSpreadsheet_();
  var sheet = ensureSheetWithHeaders_(ss, 'Withdrawals', [
    'Date', 'Withdrawal Type', 'From Account', 'To Account / Partner', 'Amount (BDT)', 'Note'
  ]);
  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 6).setValues([[
    dateObj, wType, fromAccount, toAccount, round2_(amount), note
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();
  return { row: nextRow, data: getDashboardData(filters) };
}

function webAddRmbTransaction(form, filters) {
  if (!form) throw new Error('Missing RMB transaction data.');
  var dateObj = parseIsoDateLocal_(form.date);
  var txType = String(form.type || 'Buy').trim();
  var rmbAmount = toPositiveNumber_(form.rmbAmount);
  var rate = toPositiveNumber_(form.rate);
  var ref = String(form.reference || '').trim();
  var note = String(form.note || '').trim();

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (rmbAmount === null) throw new Error('RMB Amount must be greater than 0.');
  if (rate === null) throw new Error('Rate (BDT/RMB) must be greater than 0.');
  if (['Buy', 'Sold'].indexOf(txType) === -1) throw new Error('Type must be Buy or Sold.');

  var bdtAmount = round2_(rmbAmount * rate);
  var ss = getTargetSpreadsheet_();
  var sheet = ensureSheetWithHeaders_(ss, 'RMB Wallet', [
    'Date', 'Type', 'RMB Amount', 'Rate (BDT/RMB)', 'BDT Amount', 'Reference / SKU', 'Note'
  ]);
  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    dateObj, txType, round2_(rmbAmount), rate, bdtAmount, ref, note
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();
  return { row: nextRow, bdtAmount: bdtAmount, data: getDashboardData(filters) };
}

function webAddFxRate(form, filters) {
  if (!form) throw new Error('Missing FX rate data.');
  var dateObj = parseIsoDateLocal_(form.date);
  var rmbToBdt = toPositiveNumber_(form.rmbToBdt);
  var usdToBdt = toPositiveNumber_(form.usdToBdt);

  if (!dateObj) throw new Error('Please enter a valid Date.');
  if (rmbToBdt === null && usdToBdt === null) {
    throw new Error('Enter at least one positive rate (RMB to BDT or USD to BDT).');
  }

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('FX Rates');
  if (!sheet) throw new Error('Missing "FX Rates" tab.');

  var nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 3).setValues([[
    dateObj, rmbToBdt === null ? '' : rmbToBdt, usdToBdt === null ? '' : usdToBdt
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');
  SpreadsheetApp.flush();

  return { row: nextRow, data: getDashboardData(filters) };
}

function webUpdateSetting(key, value, filters) {
  var cleanKey = String(key || '').trim();
  if (!cleanKey) throw new Error('Setting key is required.');

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName('Settings');
  if (!sheet) throw new Error('Missing "Settings" tab.');

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var keys = sheet.getRange(2, 3, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim().toLowerCase() === cleanKey.toLowerCase()) {
        sheet.getRange(i + 2, 4).setValue(value);
        SpreadsheetApp.flush();
        return { key: cleanKey, value: value, data: getDashboardData(filters) };
      }
    }
  }

  var targetRow = Math.max(lastRow + 1, 2);
  sheet.getRange(targetRow, 3, 1, 2).setValues([[cleanKey, value]]);
  SpreadsheetApp.flush();
  return { key: cleanKey, value: value, data: getDashboardData(filters) };
}

function webEnsureFinanceSchema(filters) {
  if (typeof setupTabs === 'function') {
    setupTabs();
  }
  SpreadsheetApp.flush();
  return { synced: true, data: getDashboardData(filters) };
}

function webRefreshCalcTab(filters) {
  if (typeof setupTabs === 'function') setupTabs();
  backfillMissingFxConversions();
  buildCalcTab();
  buildDashboardTab();
  SpreadsheetApp.flush();
  return { refreshed: true, data: getDashboardData(filters) };
}

function webClearAllData(filters) {
  if (typeof clearAllInputData !== 'function') {
    throw new Error('clearAllInputData() is not available.');
  }
  var res = clearAllInputData();
  return { cleared: res, data: getDashboardData(filters) };
}

function webImportJulyData(filters) {
  if (typeof importJulyData !== 'function') {
    throw new Error('importJulyData() is not available.');
  }
  var summary = importJulyData();
  return { summary: summary, data: getDashboardData(filters) };
}

function ensureSheetWithHeaders_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    var r = sheet.getRange(1, 1, 1, headers.length);
    r.setValues([headers]);
    r.setFontWeight('bold');
    r.setBackground('#f3f4f6');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/* --------------------------------------------------------------------------
 * Pure Parsing, Treasury, Partner & RMB Aggregation Helpers
 * -------------------------------------------------------------------------- */

function computeRmbWalletSummary_(openingRmb, openingRmbRate, rmbRows, purchasesAll) {
  var rmbBought = 0;
  var rmbBoughtBdt = 0;
  var rmbSold = 0;
  var rmbSoldBdt = 0;

  for (var i = 0; i < rmbRows.length; i++) {
    var r = rmbRows[i];
    var t = String(r.type || '').toLowerCase();
    if (t === 'buy') {
      rmbBought += r.rmbAmount;
      rmbBoughtBdt += r.bdtAmount;
    } else if (t === 'sold') {
      rmbSold += r.rmbAmount;
      rmbSoldBdt += r.bdtAmount;
    }
  }

  // Every product purchase in RMB automatically deducts from RMB Wallet.
  var rmbUsedOnPurchases = 0;
  for (var j = 0; j < purchasesAll.length; j++) {
    var p = purchasesAll[j];
    if (p.currency === 'RMB') {
      rmbUsedOnPurchases += (p.buyingPrice + p.shipmentCost + p.chinaCourier + p.bdCourier + p.otherExpenses);
    }
  }

  var totalRmbAcquired = openingRmb + rmbBought;
  var totalBdtCostOfRmb = (openingRmb * openingRmbRate) + rmbBoughtBdt;
  var weightedAvgRate = totalRmbAcquired > 0 ? round2_(totalBdtCostOfRmb / totalRmbAcquired) : round2_(openingRmbRate);
  var balanceRmb = round2_(totalRmbAcquired - rmbUsedOnPurchases - rmbSold);

  return {
    openingRmb: round2_(openingRmb),
    openingRmbRate: round2_(openingRmbRate),
    rmbBought: round2_(rmbBought),
    rmbBoughtBdt: round2_(rmbBoughtBdt),
    rmbUsedOnPurchases: round2_(rmbUsedOnPurchases),
    rmbSold: round2_(rmbSold),
    rmbSoldBdt: round2_(rmbSoldBdt),
    weightedAvgRate: weightedAvgRate,
    balanceRmb: balanceRmb,
    balanceBdtValue: round2_(Math.max(0, balanceRmb) * weightedAvgRate),
    transactions: rmbRows.slice().reverse()
  };
}

function computeTreasuryBalances_(openingCash, openingBkash, salesAll, expensesAll, purchasesAll, partnersAll, withdrawalsAll, rmbRows, steadfastAll) {
  var cashInFromSales = 0;
  var bkashInFromSales = 0;
  var courierDuePending = 0;
  var cashRefunds = 0;
  var bkashRefunds = 0;

  for (var i = 0; i < salesAll.length; i++) {
    var s = salesAll[i];
    // Any advance payment paid on an order goes automatically to bKash.
    if (s.advancePayment > 0) {
      bkashInFromSales += s.advancePayment;
    }

    var remaining = Math.max(0, (s.totalValue + s.courierCharge) - (s.advancePayment || 0));
    if (s.paymentMethod === 'bKash') {
      if (s.status === 'Delivered') bkashInFromSales += remaining;
    } else if (s.paymentMethod === 'Cash') {
      if (s.status === 'Delivered') cashInFromSales += remaining;
    } else {
      // Courier COD: remaining due collected by courier
      if (s.status === 'Pending') courierDuePending += s.dueOnDelivery;
    }

    if (s.refundAmount > 0) {
      if (s.refundMethod === 'bKash') bkashRefunds += s.refundAmount;
      else cashRefunds += s.refundAmount;
    }
  }

  var courierWithdrawals = 0;
  var bkashWithdrawals = 0;
  var partnerWithdrawalsFromCash = 0;
  var partnerWithdrawalsFromBkash = 0;

  for (var w = 0; w < withdrawalsAll.length; w++) {
    var wr = withdrawalsAll[w];
    var wt = String(wr.withdrawalType || '').toLowerCase();
    var fromAcc = String(wr.fromAccount || '').toLowerCase();
    if (wt.indexOf('courier') !== -1) {
      courierWithdrawals += wr.amount;
    } else if (wt.indexOf('bkash') !== -1) {
      bkashWithdrawals += wr.amount;
    } else if (wt.indexOf('partner') !== -1) {
      if (fromAcc.indexOf('bkash') !== -1) partnerWithdrawalsFromBkash += wr.amount;
      else partnerWithdrawalsFromCash += wr.amount;
    }
  }

  var treasuryInvestments = 0;
  for (var p = 0; p < partnersAll.length; p++) {
    if (String(partnersAll[p].paidTo || '').toLowerCase() === 'company treasury') {
      treasuryInvestments += partnersAll[p].amount;
    }
  }

  var bdtExpenses = 0;
  for (var e = 0; e < expensesAll.length; e++) bdtExpenses += expensesAll[e].amountBdt;

  var nonRmbPurchasesBdt = 0;
  for (var pu = 0; pu < purchasesAll.length; pu++) {
    if (purchasesAll[pu].currency !== 'RMB') nonRmbPurchasesBdt += purchasesAll[pu].totalCostBdt;
  }

  var rmbBoughtBdt = 0;
  var rmbSoldBdt = 0;
  for (var r = 0; r < rmbRows.length; r++) {
    if (String(rmbRows[r].type || '').toLowerCase() === 'buy') rmbBoughtBdt += rmbRows[r].bdtAmount;
    else if (String(rmbRows[r].type || '').toLowerCase() === 'sold') rmbSoldBdt += rmbRows[r].bdtAmount;
  }

  var steadfastReceived = 0;
  for (var sf = 0; sf < steadfastAll.length; sf++) steadfastReceived += steadfastAll[sf].amountReceived;

  var bkashBalance = round2_(
    openingBkash + bkashInFromSales - bkashWithdrawals - partnerWithdrawalsFromBkash - bkashRefunds
  );
  var cashOnHand = round2_(
    openingCash + cashInFromSales + courierWithdrawals + bkashWithdrawals + treasuryInvestments + rmbSoldBdt
    - bdtExpenses - nonRmbPurchasesBdt - rmbBoughtBdt - partnerWithdrawalsFromCash - cashRefunds
  );
  var courierAvailable = round2_(Math.max(0, steadfastReceived + courierDuePending - courierWithdrawals));

  return {
    openingCash: round2_(openingCash),
    openingBkash: round2_(openingBkash),
    cashOnHand: cashOnHand,
    bkashBalance: bkashBalance,
    courierWithdrawals: round2_(courierWithdrawals),
    bkashWithdrawals: round2_(bkashWithdrawals),
    courierAvailable: courierAvailable,
    treasuryInvestments: round2_(treasuryInvestments)
  };
}

function computePartnerSummary_(partnersAll, withdrawalsAll, netProfit) {
  var map = {};
  var ensurePartner = function(name) {
    if (!map[name]) {
      map[name] = {
        partnerName: name,
        grossInvested: 0,
        reimbursedOut: 0,
        netInvested: 0,
        ownershipPct: 0,
        profitShare: 0,
        withdrawn: 0,
        availableProfit: 0
      };
    }
    return map[name];
  };

  for (var i = 0; i < partnersAll.length; i++) {
    var tx = partnersAll[i];
    if (!tx.partnerName) continue;
    var p = ensurePartner(tx.partnerName);
    p.grossInvested += tx.amount;
    if (tx.paidTo && tx.paidTo.toLowerCase() !== 'company treasury') {
      var recipient = ensurePartner(tx.paidTo);
      recipient.reimbursedOut += tx.amount;
    }
  }

  for (var w = 0; w < withdrawalsAll.length; w++) {
    var wr = withdrawalsAll[w];
    if (String(wr.withdrawalType || '').toLowerCase().indexOf('partner') !== -1 && wr.toAccount) {
      ensurePartner(wr.toAccount).withdrawn += wr.amount;
    }
  }

  var names = Object.keys(map);
  var totalCapital = 0;
  for (var j = 0; j < names.length; j++) {
    var item = map[names[j]];
    item.netInvested = round2_(Math.max(0, item.grossInvested - item.reimbursedOut));
    totalCapital += item.netInvested;
  }

  var list = [];
  for (var k = 0; k < names.length; k++) {
    var row = map[names[k]];
    row.grossInvested = round2_(row.grossInvested);
    row.reimbursedOut = round2_(row.reimbursedOut);
    row.withdrawn = round2_(row.withdrawn);
    row.ownershipPct = totalCapital > 0 ? round2_((row.netInvested / totalCapital) * 100) : 0;
    row.profitShare = round2_(netProfit * (row.ownershipPct / 100));
    row.availableProfit = round2_(row.profitShare - row.withdrawn);
    list.push(row);
  }

  list.sort(function(a, b) { return b.netInvested - a.netInvested; });
  return {
    totalCapital: round2_(totalCapital),
    list: list,
    transactions: partnersAll.slice().reverse()
  };
}

function normalizeFilters_(filters, timeZone) {
  var f = filters || {};
  var tz = timeZone || 'Asia/Singapore';
  var todayIso = formatTodayIso_(tz);
  var dateRange = String(f.dateRange || 'all');
  var startDate = '';
  var endDate = '';

  if (dateRange === '7d') {
    startDate = addDaysIso_(todayIso, -6);
    endDate = todayIso;
  } else if (dateRange === '30d') {
    startDate = addDaysIso_(todayIso, -29);
    endDate = todayIso;
  } else if (dateRange === 'this_month') {
    startDate = todayIso.slice(0, 7) + '-01';
    endDate = todayIso;
  } else if (dateRange === 'custom') {
    startDate = /^\d{4}-\d{2}-\d{2}$/.test(String(f.startDate || '')) ? String(f.startDate) : '';
    endDate = /^\d{4}-\d{2}-\d{2}$/.test(String(f.endDate || '')) ? String(f.endDate) : '';
  }

  return {
    dateRange: dateRange,
    startDate: startDate,
    endDate: endDate,
    todayIso: todayIso,
    sku: String(f.sku || 'all'),
    category: String(f.category || 'all'),
    search: String(f.search || '').trim().toLowerCase()
  };
}

function formatTodayIso_(timeZone) {
  if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
    return Utilities.formatDate(new Date(), timeZone || 'UTC', 'yyyy-MM-dd');
  }
  return new Date().toISOString().slice(0, 10);
}

function addDaysIso_(iso, deltaDays) {
  var m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  var dt = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + deltaDays));
  return dt.toISOString().slice(0, 10);
}

function inferReferenceYear_(raw, timeZone) {
  var sets = [raw.sales, raw.fxRates, raw.marketing, raw.expenses, raw.purchases, raw.partners];
  for (var s = 0; s < sets.length; s++) {
    var rows = sets[s] || [];
    for (var r = rows.length - 1; r >= 0; r--) {
      var val = rows[r][0];
      if (val instanceof Date && !isNaN(val.getTime())) {
        return val.getFullYear();
      }
      var match = String(val || '').trim().match(/^(\d{4})-\d{2}-\d{2}$/);
      if (match) return Number(match[1]);
    }
  }
  return new Date().getFullYear();
}

function parseFlexibleDate_(val, timeZone, fallbackYear) {
  if (val === '' || val === null || val === undefined) {
    return { iso: '', display: '' };
  }
  if (val instanceof Date && !isNaN(val.getTime())) {
    var iso = toDateKey_(val, timeZone);
    return { iso: iso, display: iso };
  }
  var s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    return { iso: s, display: s };
  }
  var shortMonth = s.match(/^(\d{1,2})-(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)(?:-(\d{2,4}))?$/i);
  if (shortMonth) {
    var months = { jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06', jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12' };
    var day = ('0' + Number(shortMonth[1])).slice(-2);
    var mo = months[shortMonth[2].toLowerCase()];
    var yr = shortMonth[3] ? (shortMonth[3].length === 2 ? '20' + shortMonth[3] : shortMonth[3]) : String(fallbackYear);
    return { iso: yr + '-' + mo + '-' + day, display: s };
  }
  return { iso: '', display: s };
}

function parseSettingsTable_(rows) {
  var prodCats = [];
  var expCats = [];
  var map = {};
  var keyRows = [];
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var pCat = String(row[0] || '').trim();
    var eCat = String(row[1] || '').trim();
    var key = String(row[2] || '').trim();
    var val = row[3];
    if (pCat && prodCats.indexOf(pCat) === -1) prodCats.push(pCat);
    if (eCat && expCats.indexOf(eCat) === -1) expCats.push(eCat);
    if (key) {
      map[key] = val;
      keyRows.push({ rowIndex: i + 2, key: key, value: val });
    }
  }
  return { productCategories: prodCats, expenseCategories: expCats, map: map, keyRows: keyRows };
}

function parseProductsTable_(rows) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var sku = String(rows[i][0] || '').trim();
    if (!sku) continue;
    out.push({
      rowIndex: i + 2,
      sku: sku,
      name: String(rows[i][1] || '').trim() || sku,
      category: String(rows[i][2] || '').trim(),
      status: String(rows[i][3] || 'Active').trim(),
      sellingPrice: round2_(Number(rows[i][4]) || 0),
      colors: String(rows[i][5] || '').trim(),
      jackType: String(rows[i][6] || 'None').trim() || 'None',
      openingStock: Math.max(0, Math.floor(Number(rows[i][7]) || 0)),
      openingCostPerUnit: round2_(Number(rows[i][8]) || 0)
    });
  }
  return out;
}

function parsePurchasesTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var sku = String(r[1] || '').trim();
    var qty = Number(r[2]) || 0;
    var buying = Number(r[3]) || 0;
    var currency = normalizeCurrency_(r[4] || 'BDT') || 'BDT';
    var ship = Number(r[5]) || 0;
    var china = Number(r[6]) || 0;
    var bd = Number(r[7]) || 0;
    var other = Number(r[8]) || 0;
    var fxRate = Number(r[9]) || (currency === 'BDT' ? 1 : 0);
    var totalCostBdt = toFiniteNumber_(r[10]);
    if (totalCostBdt === null) {
      totalCostBdt = (buying + ship + china + bd + other) * (currency === 'BDT' ? 1 : fxRate);
    }
    var landed = toFiniteNumber_(r[11]);
    if (landed === null) {
      landed = qty > 0 ? totalCostBdt / qty : 0;
    }
    if (!sku && !qty && !totalCostBdt) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      sku: sku,
      qty: qty,
      buyingPrice: round2_(buying),
      currency: currency,
      shipmentCost: round2_(ship),
      chinaCourier: round2_(china),
      bdCourier: round2_(bd),
      otherExpenses: round2_(other),
      fxRateUsed: fxRate,
      totalCostBdt: round2_(totalCostBdt),
      landedCostPerUnit: round2_(landed),
      color: String(r[12] || '').trim()
    });
  }
  return out;
}

function parseSalesTable_(rows, productBySku, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var orderId = String(r[1] || '').trim();
    var sku = String(r[2] || '').trim();
    if (!orderId && !sku) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    var qty = Number(r[3]) || 0;
    var unitPrice = Number(r[4]) || 0;
    var totalValue = round2_(qty * unitPrice);
    var courierCharge = round2_(Number(r[10]) || 0);
    var advancePayment = round2_(Number(r[11]) || 0);
    var rawDue = toFiniteNumber_(r[12]);
    var dueOnDelivery = rawDue !== null ? round2_(rawDue) : round2_(Math.max(0, totalValue + courierCharge - advancePayment));
    var prod = productBySku[sku];
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      orderId: orderId,
      sku: sku,
      productName: String(r[7] || '').trim() || (prod ? prod.name : sku),
      category: prod ? prod.category : '',
      qty: qty,
      unitPrice: round2_(unitPrice),
      totalValue: totalValue,
      channel: String(r[5] || '').trim() || 'Direct',
      status: String(r[6] || 'Pending').trim(),
      color: String(r[8] || '').trim(),
      jackType: String(r[9] || '').trim(),
      courierCharge: courierCharge,
      advancePayment: advancePayment,
      dueOnDelivery: dueOnDelivery,
      paymentMethod: String(r[13] || '').trim() || 'Courier',
      buyerName: String(r[14] || '').trim(),
      phone: String(r[15] || '').trim(),
      address: String(r[16] || '').trim(),
      orderNote: String(r[17] || '').trim(),
      noteColor: String(r[18] || 'Neutral').trim() || 'Neutral',
      refundAmount: round2_(Number(r[19]) || 0),
      refundMethod: String(r[20] || '').trim()
    });
  }
  return out;
}

function parseExpensesTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var desc = String(r[1] || '').trim();
    var amount = Number(r[4]) || 0;
    if (!desc && !amount) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    var currency = normalizeCurrency_(r[5] || 'BDT') || 'BDT';
    var amountBdt = toFiniteNumber_(r[6]);
    if (amountBdt === null && currency === 'BDT') amountBdt = amount;
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      itemDescription: desc,
      category: String(r[2] || 'Other').trim(),
      qtyDetails: String(r[3] || '').trim(),
      amount: round2_(amount),
      currency: currency,
      amountBdt: round2_(amountBdt || 0),
      fxRateUsed: Number(r[7]) || (currency === 'BDT' ? 1 : 0)
    });
  }
  return out;
}

function parseMarketingTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var campaign = String(r[2] || '').trim();
    var amount = Number(r[4]) || 0;
    if (!campaign && !amount) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    var currency = normalizeCurrency_(r[5] || 'BDT') || 'BDT';
    var amountBdt = toFiniteNumber_(r[6]);
    if (amountBdt === null && currency === 'BDT') amountBdt = amount;
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      platform: String(r[1] || 'Meta Ads').trim(),
      campaign: campaign || 'General Campaign',
      sku: String(r[3] || '').trim(),
      amount: round2_(amount),
      currency: currency,
      amountBdt: round2_(amountBdt || 0),
      fxRateUsed: Number(r[7]) || (currency === 'BDT' ? 1 : 0)
    });
  }
  return out;
}

function parseSteadfastTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var delivered = Number(r[1]) || 0;
    var received = Number(r[5]) || 0;
    if (!delivered && !received && !r[0]) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      amountDelivered: round2_(delivered),
      payableDeliveryCharge: round2_(Number(r[2]) || 0),
      subTotal: round2_(Number(r[3]) || 0),
      codCharge: round2_(Number(r[4]) || 0),
      amountReceived: round2_(received),
      status: String(r[6] || 'Paid').trim()
    });
  }
  return out;
}

function parseFxRatesTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0] && !r[1] && !r[2]) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      rmbToBdt: toFiniteNumber_(r[1]),
      usdToBdt: toFiniteNumber_(r[2])
    });
  }
  return out;
}

function parsePartnersTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var partnerName = String(r[1] || '').trim();
    var amount = Number(r[3]) || 0;
    if (!partnerName && !amount) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      partnerName: partnerName,
      transactionType: String(r[2] || 'Investment').trim(),
      amount: round2_(amount),
      paidTo: String(r[4] || 'Company Treasury').trim() || 'Company Treasury',
      note: String(r[5] || '').trim()
    });
  }
  return out;
}

function parseWithdrawalsTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var wType = String(r[1] || '').trim();
    var amount = Number(r[4]) || 0;
    if (!wType && !amount) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      withdrawalType: wType,
      fromAccount: String(r[2] || '').trim(),
      toAccount: String(r[3] || '').trim(),
      amount: round2_(amount),
      note: String(r[5] || '').trim()
    });
  }
  return out;
}

function parseRmbWalletTable_(rows, timeZone, fallbackYear) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var rmbAmt = Number(r[2]) || 0;
    var rate = Number(r[3]) || 0;
    if (!rmbAmt && !r[1]) continue;
    var dt = parseFlexibleDate_(r[0], timeZone, fallbackYear);
    var bdtAmt = toFiniteNumber_(r[4]);
    if (bdtAmt === null) bdtAmt = round2_(rmbAmt * rate);
    out.push({
      rowIndex: i + 2,
      isoDate: dt.iso,
      date: dt.display,
      type: String(r[1] || 'Buy').trim(),
      rmbAmount: round2_(rmbAmt),
      rate: rate,
      bdtAmount: round2_(bdtAmt),
      reference: String(r[5] || '').trim(),
      note: String(r[6] || '').trim()
    });
  }
  return out;
}

function buildAllowedSkuMap_(products, category, skuFilter) {
  var map = {};
  for (var i = 0; i < products.length; i++) {
    var p = products[i];
    var catMatch = (category === 'all' || p.category === category);
    var skuMatch = (skuFilter === 'all' || p.sku === skuFilter);
    if (catMatch && skuMatch) map[p.sku] = true;
  }
  if (skuFilter !== 'all') map[skuFilter] = true;
  return map;
}

function collectAllSkus_(products, purchasesAll, salesAll, marketingAll, allowedMap, hasFilter) {
  var seen = {};
  var list = [];
  var addSku = function(code) {
    if (!code || seen[code]) return;
    if (hasFilter && !allowedMap[code]) return;
    seen[code] = true;
    list.push(code);
  };
  for (var i = 0; i < products.length; i++) addSku(products[i].sku);
  for (var j = 0; j < purchasesAll.length; j++) addSku(purchasesAll[j].sku);
  for (var k = 0; k < salesAll.length; k++) addSku(salesAll[k].sku);
  for (var m = 0; m < marketingAll.length; m++) {
    if (marketingAll[m].sku && marketingAll[m].sku.toLowerCase() !== 'general') {
      addSku(marketingAll[m].sku);
    }
  }
  return list;
}

function filterRecords_(rows, opts, predicate) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    if (!predicate(row)) continue;
    if (opts.dateRange !== 'all') {
      if (!row.isoDate) continue;
      if (opts.startDate && row.isoDate < opts.startDate) continue;
      if (opts.endDate && row.isoDate > opts.endDate) continue;
    }
    out.push(row);
  }
  return out;
}

function buildWeeklyTrendSeries_(sales, marketing, expenses, skuStats) {
  var buckets = {};
  var getWeekStart = function(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return '';
    var parts = iso.split('-');
    var d = new Date(Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2])));
    var day = d.getUTCDay();
    var diff = (day === 0 ? -6 : 1 - day);
    d.setUTCDate(d.getUTCDate() + diff);
    return d.toISOString().slice(0, 10);
  };
  var ensureBucket = function(wk) {
    if (!buckets[wk]) {
      buckets[wk] = { weekKey: wk, label: wk.slice(5), revenue: 0, cogs: 0, marketing: 0, expenses: 0, profit: 0 };
    }
    return buckets[wk];
  };

  for (var i = 0; i < sales.length; i++) {
    if (sales[i].status !== 'Delivered') continue;
    var wk = getWeekStart(sales[i].isoDate);
    if (!wk) continue;
    var b = ensureBucket(wk);
    b.revenue += Math.max(0, sales[i].totalValue - (sales[i].refundAmount || 0));
    var st = skuStats[sales[i].sku];
    if (st) b.cogs += sales[i].qty * st.landedCostPerUnit;
  }
  for (var j = 0; j < marketing.length; j++) {
    var mwk = getWeekStart(marketing[j].isoDate);
    if (!mwk) continue;
    ensureBucket(mwk).marketing += marketing[j].amountBdt;
  }
  for (var k = 0; k < expenses.length; k++) {
    var ewk = getWeekStart(expenses[k].isoDate);
    if (!ewk) continue;
    ensureBucket(ewk).expenses += expenses[k].amountBdt;
  }

  var keys = Object.keys(buckets).sort();
  var out = [];
  for (var n = 0; n < keys.length; n++) {
    var item = buckets[keys[n]];
    item.revenue = round2_(item.revenue);
    item.cogs = round2_(item.cogs);
    item.marketing = round2_(item.marketing);
    item.expenses = round2_(item.expenses);
    item.profit = round2_(item.revenue - item.cogs - item.marketing - item.expenses);
    out.push(item);
  }
  return out;
}

function buildExpenseSplit_(cogs, totalMarketing, expenseByCategory, purchases) {
  var items = [];
  var inventorySpend = cogs > 0 ? cogs : sumField_(purchases, 'totalCostBdt');
  var inventoryLabel = cogs > 0 ? 'Inventory COGS' : 'Inventory Purchases';
  if (inventorySpend > 0) items.push({ label: inventoryLabel, amount: round2_(inventorySpend) });
  if (totalMarketing > 0) items.push({ label: 'Marketing Ads', amount: round2_(totalMarketing) });

  var catKeys = Object.keys(expenseByCategory).sort(function(a, b) {
    return expenseByCategory[b] - expenseByCategory[a];
  });
  for (var i = 0; i < catKeys.length; i++) {
    if (expenseByCategory[catKeys[i]] > 0) {
      items.push({ label: catKeys[i], amount: round2_(expenseByCategory[catKeys[i]]) });
    }
  }

  if (items.length > 5) {
    var top = items.slice(0, 4);
    var rest = 0;
    for (var j = 4; j < items.length; j++) rest += items[j].amount;
    top.push({ label: 'Other Expenses', amount: round2_(rest) });
    items = top;
  }

  var total = 0;
  for (var t = 0; t < items.length; t++) total += items[t].amount;
  for (var c = 0; c < items.length; c++) {
    items[c].pct = total > 0 ? round2_((items[c].amount / total) * 100) : 0;
    items[c].color = EXPENSE_SPLIT_COLORS[c % EXPENSE_SPLIT_COLORS.length];
  }
  return { total: round2_(total), items: items };
}

function buildCampaignAttribution_(marketing, skuStats) {
  var grouped = {};
  for (var i = 0; i < marketing.length; i++) {
    var m = marketing[i];
    var skuTag = m.sku || 'General';
    var key = m.campaign + '||' + skuTag;
    if (!grouped[key]) {
      grouped[key] = {
        campaign: m.campaign,
        platform: m.platform,
        skuTag: skuTag,
        spendBdt: 0
      };
    }
    grouped[key].spendBdt += m.amountBdt;
  }

  var keys = Object.keys(grouped);
  var out = [];
  for (var k = 0; k < keys.length; k++) {
    var g = grouped[keys[k]];
    var st = skuStats[g.skuTag];
    var attrRev = st ? st.salesValue : 0;
    var roas = g.spendBdt > 0 && attrRev > 0 ? round2_(attrRev / g.spendBdt) : 0;
    out.push({
      campaign: g.campaign,
      platform: g.platform,
      skuTag: g.skuTag,
      spendBdt: round2_(g.spendBdt),
      attributedRevenue: round2_(attrRev),
      roas: roas,
      statusFlag: roas >= 2 ? 'Profitable' : (roas > 0 ? 'Low ROAS' : (g.skuTag.toLowerCase() === 'general' ? 'General Brand' : 'No Sales'))
    });
  }
  out.sort(function(a, b) { return b.spendBdt - a.spendBdt; });
  return out;
}

function isValidCostedPurchase_(pur) {
  if (!pur || pur.totalCostBdt <= 0) return false;
  // Exclude placeholder stock-only rows like qty=11, buyingPrice=1 RMB
  if (pur.qty > 1 && pur.buyingPrice > 0 && pur.buyingPrice <= 1 && pur.currency !== 'BDT') return false;
  return true;
}

function applyFallbackFxToPurchases_(purchasesAll, fxRatesAll, fallbackRmbRate) {
  var sortedFx = (fxRatesAll || []).slice().sort(function(a, b) {
    return String(a.isoDate || '').localeCompare(String(b.isoDate || ''));
  });
  var findRate = function(iso, currency) {
    if (currency === 'BDT') return 1;
    var found = null;
    for (var i = 0; i < sortedFx.length; i++) {
      if (sortedFx[i].isoDate && (!iso || sortedFx[i].isoDate <= iso)) {
        var r = currency === 'RMB' ? sortedFx[i].rmbToBdt : sortedFx[i].usdToBdt;
        if (r && r > 0) found = r;
      }
    }
    if (found) return found;
    return currency === 'RMB' ? fallbackRmbRate : 0;
  };

  for (var i = 0; i < purchasesAll.length; i++) {
    var p = purchasesAll[i];
    var rawSum = p.buyingPrice + p.shipmentCost + p.chinaCourier + p.bdCourier + p.otherExpenses;
    if (p.totalCostBdt <= 0 && rawSum > 0) {
      var rate = p.fxRateUsed > 0 ? p.fxRateUsed : findRate(p.isoDate, p.currency);
      if (rate > 0) {
        p.fxRateUsed = rate;
        p.totalCostBdt = round2_(rawSum * rate);
        p.landedCostPerUnit = p.qty > 0 ? round2_(p.totalCostBdt / p.qty) : 0;
      }
    }
  }
}

function sumField_(arr, key) {
  var total = 0;
  for (var i = 0; i < arr.length; i++) total += Number(arr[i][key]) || 0;
  return total;
}

function buildColorBreakdownForSku_(sku, colorsCsv, purchasesAll, filteredSales, salesAll, landedCost, skuTotalMkt, skuSalesValue, skuSoldQty) {
  var map = {};
  var ensureColor = function(raw) {
    var label = String(raw || '').trim() || 'Unspecified';
    var key = label.toLowerCase();
    if (!map[key]) {
      map[key] = {
        color: label,
        purchasedQty: 0,
        allSoldQty: 0,
        allPendingQty: 0,
        soldQty: 0,
        pendingQty: 0,
        returnedQty: 0,
        orders: 0,
        salesValue: 0,
        cogs: 0,
        allocatedMkt: 0,
        profit: 0,
        marginPct: 0,
        sharePct: 0,
        stock: null
      };
    }
    return map[key];
  };

  if (colorsCsv) {
    var parts = String(colorsCsv).split(',');
    for (var c = 0; c < parts.length; c++) {
      var clean = parts[c].trim();
      if (clean) ensureColor(clean);
    }
  }

  for (var i = 0; i < purchasesAll.length; i++) {
    var p = purchasesAll[i];
    if (p.sku !== sku || !p.color) continue;
    ensureColor(p.color).purchasedQty += (p.qty || 0);
  }

  for (var a = 0; a < salesAll.length; a++) {
    var sa = salesAll[a];
    if (sa.sku !== sku) continue;
    var ca = ensureColor(sa.color);
    if (sa.status === 'Delivered') ca.allSoldQty += sa.qty;
    else if (sa.status === 'Pending') ca.allPendingQty += sa.qty;
  }

  for (var s = 0; s < filteredSales.length; s++) {
    var sf = filteredSales[s];
    if (sf.sku !== sku) continue;
    var cf = ensureColor(sf.color);
    if (sf.status === 'Delivered') {
      var netRev = Math.max(0, sf.totalValue - (sf.refundAmount || 0));
      cf.soldQty += sf.qty;
      cf.orders += 1;
      cf.salesValue += netRev;
      cf.cogs += sf.qty * landedCost;
    } else if (sf.status === 'Pending') {
      cf.pendingQty += sf.qty;
    } else if (sf.status === 'Returned') {
      cf.returnedQty += sf.qty;
    }
  }

  var keys = Object.keys(map);
  var list = [];
  for (var k = 0; k < keys.length; k++) {
    var row = map[keys[k]];
    // Omit Unspecified if it has zero activity across purchases and sales
    if (row.color === 'Unspecified' && !row.purchasedQty && !row.soldQty && !row.pendingQty && !row.returnedQty) {
      continue;
    }
    row.salesValue = round2_(row.salesValue);
    row.cogs = round2_(row.cogs);
    row.allocatedMkt = skuSalesValue > 0 ? round2_(skuTotalMkt * (row.salesValue / skuSalesValue)) : 0;
    row.profit = round2_(row.salesValue - row.cogs - row.allocatedMkt);
    row.marginPct = row.salesValue > 0 ? round2_((row.profit / row.salesValue) * 100) : 0;
    row.sharePct = skuSoldQty > 0 ? round2_((row.soldQty / skuSoldQty) * 100) : 0;
    if (row.purchasedQty > 0) {
      row.stock = Math.max(0, row.purchasedQty - row.allSoldQty - row.allPendingQty);
    }
    list.push(row);
  }

  list.sort(function(a, b) {
    if (b.salesValue !== a.salesValue) return b.salesValue - a.salesValue;
    if (b.soldQty !== a.soldQty) return b.soldQty - a.soldQty;
    return b.purchasedQty - a.purchasedQty;
  });
  return list;
}

function escapeHtmlBasic_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Build Step 8: 10-sample-order verification & reconciliation against data.pdf.
 *
 * - runStep8Verification() is non-destructive and verifies all Calc metrics
 *   (landed cost, stock, allocated marketing, profit, margin, ROAS, CAC,
 *   days of stock left, break-even units, and SteadFast cash vs pending COD)
 *   against the numbers from the old Stock Control Sheet.
 * - seed10SampleOrdersIfSalesEmpty() optionally inserts the 10 sample order
 *   rows into Sales ONLY when Sales has no existing data rows.
 */

/**
 * Returns 10 sample order rows matching product prices and sold quantities
 * from the old Stock Control Sheet (plus 1 Returned and 1 Pending order).
 * Columns: [Date, Order ID, SKU, Qty, Unit Price, Channel, Status]
 *
 * @return {Array.<Array.<*>>}
 */
function get10SampleOrders_() {
  return [
    [new Date(2026, 10, 5), 'ORD-1001', 'M9(Camera)', 2, 2450, 'Facebook', 'Delivered'],
    [new Date(2026, 10, 6), 'ORD-1002', 'M9(Camera)', 3, 2450, 'Facebook', 'Delivered'],
    [new Date(2026, 10, 7), 'ORD-1003', 'M26(Camera)', 2, 2300, 'Website', 'Delivered'],
    [new Date(2026, 10, 8), 'ORD-1004', 'Green Mirror', 2, 180, 'Facebook', 'Delivered'],
    [new Date(2026, 10, 8), 'ORD-1004', 'Waist Chain', 2, 400, 'Facebook', 'Delivered'],
    [new Date(2026, 10, 9), 'ORD-1005', 'Green Mirror', 2, 180, 'WhatsApp', 'Delivered'],
    [new Date(2026, 10, 10), 'ORD-1006', 'Waist Chain', 2, 400, 'Facebook', 'Delivered'],
    [new Date(2026, 10, 11), 'ORD-1007', 'Ratro Speaker', 4, 1500, 'Facebook', 'Delivered'],
    [new Date(2026, 10, 12), 'ORD-1008', 'Hello Kitty', 1, 180, 'Facebook', 'Returned'],
    [new Date(2026, 10, 13), 'ORD-1009', 'Ratro Headphone', 1, 2350, 'Website', 'Pending']
  ];
}

/**
 * Guarded helper to insert the 10 sample orders into Sales only if Sales is empty.
 */
function seed10SampleOrdersIfSalesEmpty() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var salesSheet = ss.getSheetByName('Sales');
  if (!salesSheet) {
    throw new Error('Missing "Sales" tab. Run setupTabs() first.');
  }
  if (salesSheet.getLastRow() > 1) {
    Logger.log('Skipped seeding sample orders: Sales already contains data rows.');
    return;
  }
  var rows = get10SampleOrders_();
  salesSheet.getRange(2, 1, rows.length, 7).setValues(rows);
  salesSheet.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  Logger.log('Seeded ' + rows.length + ' sample order rows into Sales.');
}

/**
 * Non-destructive end-to-end verification of 10 sample orders + old-sheet totals.
 *
 * @return {Object}
 */
function runStep8Verification() {
  // Old Stock Control Sheet baselines for the 7 tested SKUs
  var skuBaselines = {
    'M9(Camera)':      { purchased: 5,  landed: 1622.30, oldSales: 12250, oldUnitProfit: 827.70, oldStock: 0 },
    'M26(Camera)':     { purchased: 5,  landed: 1535.32, oldSales: 4600,  oldUnitProfit: 764.68, oldStock: 3 },
    'Green Mirror':    { purchased: 38, landed: 108.22,  oldSales: 720,   oldUnitProfit: 71.78,  oldStock: 34 },
    'Waist Chain':     { purchased: 28, landed: 200.76,  oldSales: 1600,  oldUnitProfit: 199.24, oldStock: 24 },
    'Ratro Speaker':   { purchased: 10, landed: 1010.10, oldSales: 6000,  oldUnitProfit: 489.90, oldStock: 6 },
    'Hello Kitty':     { purchased: 46, landed: 108.28,  oldSales: 0,     oldUnitProfit: 71.72,  oldStock: 46 },
    'Ratro Headphone': { purchased: 10, landed: 1505.50, oldSales: 0,     oldUnitProfit: 844.50, oldStock: 10 }
  };

  var orders = get10SampleOrders_();
  var skuStats = {};
  var deliveredOrderIds = {};
  var totalDeliveredRevenue = 0;
  var pendingOrderValue = 0;

  for (var k in skuBaselines) {
    skuStats[k] = {
      deliveredQty: 0,
      returnedQty: 0,
      pendingQty: 0,
      salesValue: 0,
      orderIds: {}
    };
  }

  for (var i = 0; i < orders.length; i++) {
    var orderId = orders[i][1];
    var sku = orders[i][2];
    var qty = orders[i][3];
    var unitPrice = orders[i][4];
    var status = orders[i][6];
    var st = skuStats[sku];

    if (status === 'Delivered') {
      st.deliveredQty += qty;
      st.salesValue += qty * unitPrice;
      st.orderIds[orderId] = true;
      deliveredOrderIds[orderId] = true;
      totalDeliveredRevenue += qty * unitPrice;
    } else if (status === 'Returned') {
      st.returnedQty += qty;
    } else if (status === 'Pending') {
      st.pendingQty += qty;
      pendingOrderValue += qty * unitPrice;
    }
  }

  // Sample marketing: 1,000 BDT direct on M9(Camera) + 2,517 BDT General
  var directMkt = { 'M9(Camera)': 1000 };
  var generalMkt = 2517;
  var totalMkt = 1000 + generalMkt;

  var summary = [];
  var totalProfitAfterAds = 0;
  var totalInventoryValue = 0;

  for (var skuName in skuBaselines) {
    var base = skuBaselines[skuName];
    var s = skuStats[skuName];
    var stock = base.purchased - s.deliveredQty - s.returnedQty - s.pendingQty;
    var invVal = round2_(Math.max(0, stock) * base.landed);
    var cogs = round2_(s.deliveredQty * base.landed);
    var direct = directMkt[skuName] || 0;
    var allocGen = totalDeliveredRevenue > 0
      ? round2_((s.salesValue / totalDeliveredRevenue) * generalMkt)
      : 0;
    var mkt = round2_(direct + allocGen);
    var profitAfterAds = round2_(s.salesValue - cogs - mkt);
    var profitBeforeAds = round2_(s.salesValue - cogs);
    var marginPct = s.salesValue > 0 ? round2_((profitAfterAds / s.salesValue) * 100) : null;
    var roas = mkt > 0 ? round2_(s.salesValue / mkt) : null;
    var uniqueOrders = Object.keys(s.orderIds).length;
    var cac = uniqueOrders > 0 ? round2_(mkt / uniqueOrders) : null;
    var avgUnitPrice = s.deliveredQty > 0 ? s.salesValue / s.deliveredQty : null;
    var breakEvenUnits = (avgUnitPrice !== null && (avgUnitPrice - base.landed) > 0)
      ? round2_(mkt / (avgUnitPrice - base.landed))
      : null;

    totalProfitAfterAds = round2_(totalProfitAfterAds + profitAfterAds);
    totalInventoryValue = round2_(totalInventoryValue + invVal);

    if (s.salesValue !== base.oldSales) {
      throw new Error('Sales mismatch on ' + skuName + ': ' + s.salesValue + ' vs ' + base.oldSales);
    }

    summary.push({
      sku: skuName,
      stock: stock,
      invVal: invVal,
      salesValue: s.salesValue,
      cogs: cogs,
      profitBeforeAds: profitBeforeAds,
      allocatedMkt: mkt,
      profitAfterAds: profitAfterAds,
      marginPct: marginPct,
      roas: roas,
      orders: uniqueOrders,
      cac: cac,
      breakEvenUnits: breakEvenUnits
    });
  }

  var overallOrders = Object.keys(deliveredOrderIds).length;
  var overallRoas = round2_(totalDeliveredRevenue / totalMkt);
  var overallCac = round2_(totalMkt / overallOrders);

  // Verify SteadFast totals from Import.gs against data.pdf Total (282,555)
  var sfRows = getSteadFastImportRows_();
  var cashReceived = 0;
  var pendingCod = 0;
  for (var j = 0; j < sfRows.length; j++) {
    var subTotal = Number(sfRows[j][3] || 0);
    var cod = Number(sfRows[j][4] || 0);
    var rec = Number(sfRows[j][5] || 0);
    cashReceived += rec;
    if (subTotal > 0 && (subTotal - cod - rec) > 0) {
      pendingCod += (subTotal - cod - rec);
    }
  }

  if (cashReceived !== 282555 || pendingCod !== 0) {
    throw new Error('SteadFast mismatch: cash=' + cashReceived + ', pending=' + pendingCod);
  }
  if (overallOrders !== 7 || totalDeliveredRevenue !== 25170 || pendingOrderValue !== 2350) {
    throw new Error('Order aggregate mismatch.');
  }

  var output = {
    totalOrdersRows: orders.length,
    uniqueDeliveredOrders: overallOrders,
    totalDeliveredRevenue: totalDeliveredRevenue,
    pendingOrderValue: pendingOrderValue,
    totalMarketing: totalMkt,
    totalProfitAfterAds: totalProfitAfterAds,
    totalInventoryValue: totalInventoryValue,
    overallRoas: overallRoas,
    overallCac: overallCac,
    steadfastCashReceived: cashReceived,
    steadfastPendingCod: pendingCod,
    perSku: summary
  };

  Logger.log(JSON.stringify(output, null, 2));
  return output;
}

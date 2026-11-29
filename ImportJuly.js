/**
 * Bulk importer for the July Operations & Sales Management PDFs.
 *
 * Clears any previous sample/old rows via clearAllInputData(), ensures all
 * tabs/columns exist via setupTabs(), and writes the complete July dataset
 * across Products, FX Rates, RMB Wallet, Partners, SteadFast, Purchases,
 * Marketing, Expenses, and Sales (ORD-0001 to ORD-0105).
 */

function importJulyDataWithPrompt() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.alert(
    'Import July Data',
    'This will reset existing input rows and import the complete July dataset (105 orders, 50 expense/purchase/boost rows, 4 partners, 5 RMB buys, 3 SteadFast payouts). Continue?',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) return;
  var summary = importJulyData();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'July imported: ' + summary.sales + ' orders, ' + summary.purchases + ' purchases, ' + summary.partners + ' partners.',
    'Ecom Control',
    6
  );
}

/**
 * Replaces current input rows with the complete July dataset and rebuilds Calc/Dashboard.
 *
 * @return {Object} Counts of imported rows per tab.
 */
function importJulyData() {
  var ss = getTargetSpreadsheet_();
  if (typeof setupTabs === 'function') setupTabs();
  if (typeof clearAllInputData === 'function') clearAllInputData();

  ensureSettingsListValues_(ss, 1, ['Camera', 'Audio', 'Accessories', 'Headphones', 'Footwear', 'General']);
  ensureSettingsListValues_(ss, 2, ['Delivery', 'Travel', 'Packaging', 'Utilities', 'Other']);
  setSettingKeyValue_(ss, 'Opening bKash (BDT)', 228);

  var products = getJulyProducts_();
  writeRows_(ss, 'Products', products);

  var fxRates = getJulyFxRates_();
  writeRows_(ss, 'FX Rates', fxRates, { 1: 'yyyy-mm-dd' });

  var rmbRows = getJulyRmbWallet_();
  writeRows_(ss, 'RMB Wallet', rmbRows, { 1: 'yyyy-mm-dd' });

  var partnerRows = getJulyPartners_();
  writeRows_(ss, 'Partners', partnerRows, { 1: 'yyyy-mm-dd' });

  var steadfastRows = getJulySteadfast_();
  writeRows_(ss, 'SteadFast', steadfastRows, { 1: 'yyyy-mm-dd' });

  var purchaseRows = getJulyPurchases_();
  writeRows_(ss, 'Purchases', purchaseRows, { 1: 'yyyy-mm-dd' });

  var marketingRows = getJulyMarketing_();
  writeRows_(ss, 'Marketing', marketingRows, { 1: 'yyyy-mm-dd' });

  var expenseRows = getJulyExpenses_();
  writeRows_(ss, 'Expenses', expenseRows, { 1: 'yyyy-mm-dd' });

  var salesRows = getJulySales_();
  writeRows_(ss, 'Sales', salesRows, { 1: 'yyyy-mm-dd' });

  if (typeof buildCalcTab === 'function') buildCalcTab();
  if (typeof buildDashboardTab === 'function') buildDashboardTab();
  SpreadsheetApp.flush();

  return {
    products: products.length,
    fxRates: fxRates.length,
    rmbWallet: rmbRows.length,
    partners: partnerRows.length,
    steadfast: steadfastRows.length,
    purchases: purchaseRows.length,
    marketing: marketingRows.length,
    expenses: expenseRows.length,
    sales: salesRows.length
  };
}

function writeRows_(ss, sheetName, rows, dateCols) {
  if (!rows || !rows.length) return;
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;
  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  if (dateCols && dateCols[1]) {
    sheet.getRange(2, 1, rows.length, 1).setNumberFormat(dateCols[1]);
  }
}

function setSettingKeyValue_(ss, key, value) {
  var sheet = ss.getSheetByName('Settings');
  if (!sheet || sheet.getLastRow() < 2) return;
  var keys = sheet.getRange(2, 3, sheet.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < keys.length; i++) {
    if (String(keys[i][0] || '').trim().toLowerCase() === key.toLowerCase()) {
      sheet.getRange(i + 2, 4).setValue(value);
      return;
    }
  }
}

function ensureSettingsListValues_(ss, col, items) {
  var sheet = ss.getSheetByName('Settings');
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  var existing = {};
  var writeRow = 2;
  if (lastRow >= 2) {
    var vals = sheet.getRange(2, col, lastRow - 1, 1).getValues();
    for (var i = 0; i < vals.length; i++) {
      var v = String(vals[i][0] || '').trim();
      if (v) {
        existing[v.toLowerCase()] = true;
        writeRow = i + 3;
      }
    }
  }
  for (var j = 0; j < items.length; j++) {
    if (!existing[items[j].toLowerCase()]) {
      sheet.getRange(writeRow, col).setValue(items[j]);
      existing[items[j].toLowerCase()] = true;
      writeRow += 1;
    }
  }
}

function d_(iso) {
  var p = iso.split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

function getJulyProducts_() {
  return [
    ['LK007', 'LK007 Camera', 'Camera', 'Active', 2700, 'Pink, White, Black, Purple', 'None', 1, 1493.89],
    ['M9', 'M9 Camera', 'Camera', 'Active', 2450, 'Red, Black', 'None', 1, 1622.30],
    ['M26', 'M26 Camera', 'Camera', 'Active', 2300, 'Pink, White', 'None', 0, 1535.32],
    ['MP3', 'MP3 Player', 'Audio', 'Active', 2300, 'White, Pink, Black, Silver', '3.5mm', 0, 1587.00],
    ['Hello Kitty', 'Hello Kitty Mirror', 'Accessories', 'Active', 180, 'Pink', 'None', 0, 108.28],
    ['Green Mirror', 'Green Mirror', 'Accessories', 'Active', 180, 'Green', 'None', 0, 108.22],
    ['Waist Chain', 'Waist Chain', 'Accessories', 'Active', 400, 'Golden, Silver', 'None', 0, 200.76],
    ['Ratro Speaker', 'Retro Speaker', 'Audio', 'Active', 1500, 'Green, White, Black', 'Wireless', 0, 1010.10],
    ['Ratro Headphone', 'Retro Headphone', 'Headphones', 'Active', 2350, 'Grey/Black, Silver', 'Wireless', 0, 1505.50],
    ['Sliding Camera', 'Sliding Camera', 'Camera', 'Active', 4500, 'Butterfly, Pink 32GB', 'None', 2, 0],
    ['Ballet Flats', 'Ballet Flats', 'Footwear', 'Active', 2950, 'Black', 'None', 0, 1820.00],
    ['Mutrain', 'Mutrain', 'General', 'Active', 3160, '', 'None', 0, 3160.00],
    ['OB-001', 'OB Product', 'General', 'Active', 2000, 'Black, Pink', 'None', 1, 0],
    ['DGH-001', 'DGH Product', 'General', 'Active', 0, 'Pink', 'None', 0, 0]
  ];
}

function getJulyFxRates_() {
  return [
    [d_('2026-06-18'), 18.91, 124.00],
    [d_('2026-07-07'), 19.00, 124.00],
    [d_('2026-07-09'), 19.00, 124.00],
    [d_('2026-07-12'), 18.83, 124.00],
    [d_('2026-07-13'), 18.83, 124.00],
    [d_('2026-07-14'), 19.00, 124.00],
    [d_('2026-07-18'), 19.00, 125.00],
    [d_('2026-07-21'), 19.00, 124.50],
    [d_('2026-07-22'), 18.90, 124.50]
  ];
}

function getJulyRmbWallet_() {
  return [
    [d_('2026-06-18'), 'Buy', 2115, 18.91, 40000, '', 'Initial RMB purchase'],
    [d_('2026-07-07'), 'Buy', 700, 19.00, 13300, '', 'July RMB buy @ 19'],
    [d_('2026-07-12'), 'Buy', 600, 18.83, 11300, '', 'July RMB buy @ 18.83'],
    [d_('2026-07-14'), 'Buy', 300, 19.00, 5700, '', 'July RMB buy @ 19'],
    [d_('2026-07-22'), 'Buy', 1200, 18.90, 22690, '', 'July RMB buy @ 18.90']
  ];
}

function getJulyPartners_() {
  return [
    [d_('2026-07-01'), 'Misbah Uddin Ridoy', 'Investment', 50000, 'Company Treasury', 'Initial capital'],
    [d_('2026-07-01'), 'Nizam Uddin Sifat', 'Investment', 40000, 'Company Treasury', 'Initial capital'],
    [d_('2026-07-01'), 'Mubassir Mahmud Raad', 'Investment', 40000, 'Company Treasury', 'Initial capital'],
    [d_('2026-07-01'), 'Mesbah Uddin Raihan', 'Investment', 42140, 'Company Treasury', 'Initial capital']
  ];
}

function getJulySteadfast_() {
  return [
    [d_('2026-07-11'), 5240, 230, 5010, 50, 4960, 'Paid'],
    [d_('2026-07-25'), 39660, 2842, 36818, 368, 36450, 'Paid'],
    [d_('2026-07-28'), 59560, 3285, 56275, 562, 55713, 'Paid']
  ];
}

function getJulyPurchases_() {
  return [
    [d_('2026-07-01'), 'LK007', 10, 790, 'RMB', 0, 0, 0, 0, 18.91, 14938.90, 1493.89],
    [d_('2026-07-01'), 'M9', 5, 338, 'RMB', 0, 0, 0, 0, 18.91, 6391.58, 1278.32],
    [d_('2026-07-01'), 'M26', 5, 315, 'RMB', 0, 0, 0, 0, 18.91, 5956.65, 1191.33],
    [d_('2026-07-01'), 'Waist Chain', 30, 2662, 'BDT', 3071, 0, 0, 0, 1, 5733, 191.10],
    [d_('2026-07-01'), 'Ratro Speaker', 10, 3818, 'BDT', 6203, 0, 0, 0, 1, 10021, 1002.10],
    [d_('2026-07-01'), 'Hello Kitty', 50, 1620, 'BDT', 3000, 0, 0, 0, 1, 4620, 92.40],
    [d_('2026-07-01'), 'Green Mirror', 40, 1298, 'BDT', 3000, 0, 0, 0, 1, 4298, 107.45],
    [d_('2026-07-01'), 'MP3', 10, 15040, 'BDT', 0, 0, 0, 0, 1, 15040, 1504.00],
    [d_('2026-07-05'), 'MP3', 0, 0, 'BDT', 4810, 0, 0, 0, 1, 4810, 0],
    [d_('2026-07-07'), 'LK007', 10, 790, 'RMB', 0, 0, 0, 0, 19.00, 15010, 1501.00],
    [d_('2026-07-07'), 'Ratro Headphone', 10, 580, 'RMB', 0, 0, 0, 0, 19.00, 11020, 1102.00],
    [d_('2026-07-09'), 'Ratro Headphone', 0, 0, 'BDT', 0, 570, 0, 0, 1, 570, 0],
    [d_('2026-07-13'), 'MP3', 5, 300, 'RMB', 0, 0, 0, 0, 19.00, 5700, 1140.00],
    [d_('2026-07-13'), 'MP3', 10, 600, 'RMB', 0, 0, 0, 0, 18.83, 11300, 1130.00],
    [d_('2026-07-19'), 'MP3', 0, 0, 'BDT', 2560, 0, 0, 0, 1, 2560, 0],
    [d_('2026-07-21'), 'MP3', 0, 0, 'BDT', 0, 0, 150, 0, 1, 150, 0],
    [d_('2026-07-22'), 'MP3', 20, 1200, 'RMB', 0, 0, 0, 0, 18.90, 22690, 1134.50],
    [d_('2026-07-23'), 'LK007', 0, 0, 'BDT', 3730, 0, 0, 0, 1, 3730, 0],
    [d_('2026-07-23'), 'M9', 10, 12927, 'BDT', 0, 0, 0, 0, 1, 12927, 1292.70],
    [d_('2026-07-25'), 'LK007', 0, 0, 'BDT', 1100, 0, 0, 0, 1, 1100, 0],
    [d_('2026-07-25'), 'MP3', 20, 22800, 'BDT', 0, 0, 0, 0, 1, 22800, 1140.00],
    [d_('2026-07-26'), 'LK007', 0, 0, 'BDT', 1010, 0, 0, 0, 1, 1010, 0],
    [d_('2026-07-27'), 'Mutrain', 3, 9480, 'BDT', 0, 0, 0, 0, 1, 9480, 3160.00],
    [d_('2026-07-30'), 'Ratro Headphone', 0, 0, 'BDT', 3465, 0, 0, 0, 1, 3465, 0],
    [d_('2026-07-30'), 'Ballet Flats', 1, 1820, 'BDT', 0, 0, 0, 0, 1, 1820, 1820.00],
    [d_('2026-07-31'), 'LK007', 0, 0, 'BDT', 150, 0, 0, 0, 1, 150, 0]
  ];
}

function getJulyMarketing_() {
  return [
    [d_('2026-07-09'), 'Meta Ads', 'Boost (10$)', 'General', 10, 'USD', 1240, 124],
    [d_('2026-07-13'), 'Meta Ads', 'Boost (10$)', 'General', 10, 'USD', 1240, 124],
    [d_('2026-07-18'), 'Meta Ads', 'Boost (20$)', 'General', 20, 'USD', 2500, 125],
    [d_('2026-07-21'), 'Meta Ads', 'Boost (20$)', 'General', 20, 'USD', 2490, 124.5],
    [d_('2026-07-30'), 'Meta Ads', 'Boost (20$)', 'General', 2500, 'BDT', 2500, 1]
  ];
}

function getJulyExpenses_() {
  return [
    [d_('2026-07-01'), 'Bin Number', 'Other', '', 200, 'BDT', 200, 1],
    [d_('2026-07-05'), 'Steadfast Charge--Mesbah', 'Delivery', '', 200, 'BDT', 200, 1],
    [d_('2026-07-05'), 'M9-M26-MP4 Travel Cost--Mesbah', 'Travel', '', 150, 'BDT', 150, 1],
    [d_('2026-07-09'), 'Rikshaw bhara', 'Travel', '', 50, 'BDT', 50, 1],
    [d_('2026-07-09'), 'Poly+Tape+Shuta', 'Packaging', '', 520, 'BDT', 520, 1],
    [d_('2026-07-09'), 'Marker', 'Packaging', '2 pcs', 60, 'BDT', 60, 1],
    [d_('2026-07-09'), 'Light', 'Utilities', '1', 250, 'BDT', 250, 1],
    [d_('2026-07-09'), 'Bubble Rap', 'Packaging', 'One Roll', 1550, 'BDT', 1550, 1],
    [d_('2026-07-09'), 'CNG Fare', 'Travel', '', 200, 'BDT', 200, 1],
    [d_('2026-07-16'), 'LK Parcel Delivery', 'Delivery', '1', 250, 'BDT', 250, 1],
    [d_('2026-07-24'), 'LK007 Steadfast Charge--Mesbah', 'Delivery', '', 200, 'BDT', 200, 1],
    [d_('2026-07-27'), 'LK007 Steadfast Charge--Mesbah', 'Delivery', '', 200, 'BDT', 200, 1]
  ];
}

function mapProductCodeToSku_(code) {
  var c = String(code || '').toUpperCase();
  if (c.indexOf('LK') !== -1) return 'LK007';
  if (c.indexOf('M9') !== -1) return 'M9';
  if (c.indexOf('M26') !== -1) return 'M26';
  if (c.indexOf('MP3') !== -1) return 'MP3';
  if (c.indexOf('WC') !== -1) return 'Waist Chain';
  if (c.indexOf('MR') !== -1) return 'Green Mirror';
  if (c.indexOf('SP') !== -1) return 'Ratro Speaker';
  if (c.indexOf('H1') !== -1) return 'Ratro Headphone';
  if (c.indexOf('SL') !== -1) return 'Sliding Camera';
  if (c.indexOf('BF') !== -1) return 'Ballet Flats';
  if (c.indexOf('OB') !== -1) return 'OB-001';
  if (c.indexOf('DGH') !== -1) return 'DGH-001';
  return code;
}

function mapPaymentMethod_(pm) {
  var s = String(pm || '').toLowerCase();
  if (s.indexOf('bkash') !== -1) return 'bKash';
  if (s.indexOf('cash') !== -1 || s.indexOf('ucb') !== -1) return 'Cash';
  return 'Courier';
}

function getJulySales_() {
  // Compact tuple: [isoDate, orderId, rawProdId, qty, color, unitPrice, courierCharge, paid, due, rawStatus, paymentMethod, buyer, phone, address, note, noteColor, refundAmt]
  var raw = [
    ['2026-06-25','ORD-0001','#WC001',1,'Golden',0,0,0,0,'Returned','Courier','Eliza','01869-126011','Ladies Hostel 2, Sylhet Osmani Medical College','Canceled','Red',0],
    ['2026-06-25','ORD-0002','#LK-001',1,'white',2700,130,0,2830,'Delivered','Courier','Mehzabin','1722187934','Denish, Thakurgaon','','Neutral',0],
    ['2026-06-27','ORD-0003','#DGH-001',1,'pink',0,0,0,0,'Returned','Courier','Tasmia Haque','1821333678','Uttarkhan, Dhaka, Chanpara medical road','Canceled','Red',0],
    ['2026-06-29','ORD-0004','#LK-002',1,'pink',2700,130,0,2830,'Delivered','Courier','Iffat Ara Hossain','1766633463','324,Monipurghat, Batrish,Sadar,KISHORGANJ','Commission: 100','Amber',0],
    ['2026-06-30','ORD-0005','#LK-003',1,'Black',0,0,0,0,'Returned','Courier','Haider','01718-404545','Sylhet, south surma, Lalabazar','Canceled','Red',0],
    ['2026-07-01','ORD-0006','#OB-001',1,'black',0,0,0,0,'Returned','Courier','Tuly','1752713961','Rupayan Premier, 1/1, Shahjahan road','Canceled','Red',0],
    ['2026-07-01','ORD-0007','#MP3-001',1,'white',2300,130,0,2430,'Delivered','Courier','Ayaz','01919-720310','24/3, nibras, dr goli, west malibagh, Dhaka','Commission: 100','Amber',0],
    ['2026-07-02','ORD-0008','#M9-001',1,'Red',2380,130,2510,0,'Delivered','Courier','Asifur Rahman','1956160181','ishan nagar math, Dhamrai, Dhaka','','Neutral',0],
    ['2026-07-02','ORD-0009','#WC-002',1,'golden',400,115,515,0,'Delivered','Courier','Rodosi jannat','1617181220','house no 4, block-e, road 3, mirpur 2','','Neutral',0],
    ['2026-07-03','ORD-0010','#Lk-004',1,'pink',2700,130,0,2830,'Delivered','Courier','Saraf Wamia Unaisa','1750284607','Btv er pichoner Goli, TV tower road','','Neutral',0],
    ['2026-07-04','ORD-0011','#Lk-005',1,'pink',2700,130,0,2830,'Delivered','Courier','ainun','1726671488','Mirpur 11 kalshi adorsonogor','Commission: 150','Amber',0],
    ['2026-07-04','ORD-0012','#Lk-006',1,'pink',2700,130,0,2830,'Delivered','Courier','jinia jafrin joha','1723330951','simlabazar, sarishabari, jamalpur','Commission: 150','Amber',0],
    ['2026-07-06','ORD-0013','#Lk-007',1,'Black',2700,130,0,2830,'Delivered','Courier','Uttam Roy','1733000199','uttara sector 11, Road 10, house 30','Commission: 150','Amber',0],
    ['2026-07-06','ORD-0014','#Mp3-002',1,'white',2300,130,0,2430,'Delivered','Courier','sami','1623217231','Dhaka nikunja-2 road-7 house-6','','Neutral',0],
    ['2026-07-09','ORD-0015','#M9-002',1,'Red',2300,130,2430,0,'Delivered','Courier','Haider','01718-404545','Rupayan Premier, 1/1, Shahjahan road','Commission: 100','Amber',0],
    ['2026-07-09','ORD-0016','#M9-003',1,'Red',2450,130,2580,0,'Delivered','Courier','Rasha','1898723726','Autapara, Iswardi, Pabna','Commission: 100','Amber',0],
    ['2026-07-10','ORD-0017','#M9-004',1,'Red',2500,130,2630,0,'Pending','bKash','nujhat isra','1890701190','Armed Forces Medical College, Dhaka cantonment','','Neutral',0],
    ['2026-07-10','ORD-0018','#MP3-003 & 004',2,'Black and White',2300,130,130,4600,'Delivered','bKash','Tahsina Rahman Maliha','1552459204','ECB Chattar, Cantonment Thana, Dhaka','','Neutral',0],
    ['2026-07-10','ORD-0019','#MP3-005',1,'pink',2300,130,2430,0,'Delivered','Courier','Zara','1866008361','18/3 moneswar road, zigatola, dhaka','Commission: 150','Amber',0],
    ['2026-07-10','ORD-0020','#H1-001',1,'Grey/black',2350,130,2350,130,'Delivered','Courier','Nur','1615-317378','Munshi Bari, Zigatola, Dhanmondi','Commission: 150','Amber',0],
    ['2026-07-11','ORD-0021','#Lk-008',1,'Purple',2700,130,0,2830,'Delivered','Courier','Rishita','1632789537','uttar nilkhet staff quarter, DU','Commission: 100','Amber',0],
    ['2026-07-11','ORD-0022','#MR-001-004',4,'Green',175,0,700,0,'Delivered','bKash','Mesbah','1581245407','Abdur Para','20 tk discount','Blue',0],
    ['2026-07-11','ORD-0023','#MP3-006',1,'pink',2300,130,0,2430,'Refunded','bKash','Sameena Noor','1681187712','House-7, road-5, block-i, Banani, Dhaka','Exchange Req / MP3 Refund','Red',2430],
    ['2026-07-11','ORD-0024','#WC-003-5',3,'golden',373.33,130,1250,0,'Delivered','Courier','asfi','1977515391','11/5, block-d, genda savar dhaka','','Neutral',0],
    ['2026-07-13','ORD-0025','#MP3-007',1,'Silver',2300,130,130,2300,'Delivered','Courier','Laboni rahman','1718697342','Flat b2, building 50, mirpur 7','','Neutral',0],
    ['2026-07-13','ORD-0026','#WC-006',1,'golden',400,80,0,480,'Delivered','Courier','Naisa ahsan','1840549777','lovely homes, chandgaon R/A, Chattogram','','Neutral',0],
    ['2026-07-14','ORD-0027','#WC-007 & 008',2,'Golden & Silver',400,130,0,930,'Delivered','Courier','Tafriha Neha','1756326278','Level-1, Bay\'s galleria, Gulshan-1','','Neutral',0],
    ['2026-07-14','ORD-0028','#LK-009',1,'pink',2700,130,0,2830,'Delivered','Courier','Raya','1676349047','Mirpur-6, Officers govt. quarter','','Neutral',0],
    ['2026-07-14','ORD-0029','#MP3-008',1,'Black',2300,130,0,2430,'Delivered','Courier','Nusrat Jahan','1757311747','master koloni mosjid, Madaripur sadar','','Neutral',0],
    ['2026-07-14','ORD-0030','#MP3-009',1,'Black/white',0,0,0,0,'Returned','Courier','Mahmud','1820833306','Mohammadpur chaad uddan','Canceled','Red',0],
    ['2026-07-14','ORD-0031','#MP3-010',1,'White',2300,130,130,2300,'Delivered','bKash','Sanjarah','1647381458','House 88, section 12, Mirpur','','Neutral',0],
    ['2026-07-14','ORD-0032','#MP3-011',1,'white',2300,130,2300,130,'Delivered','bKash','Rafia','1732965892','494/ B, Malibagh, Dhaka 1217','Knock before dispatching','Amber',0],
    ['2026-07-14','ORD-0033','#MP3-012',1,'Black',2300,130,0,2430,'Delivered','Courier','Mishkatul Haque','01968-949715','Housing section: 1','','Neutral',0],
    ['2026-07-14','ORD-0034','#MP3-013',1,'White/Black',2300,130,700,1730,'Pending','bKash','Irfan khan sabbir','1707865590','Halishahar, Chattogram','','Neutral',0],
    ['2026-07-14','ORD-0035','#MP3-014',1,'White',2300,130,2430,0,'Delivered','bKash','Mohammad Mashfiq','1730295249','114, Shantibag, Dhaka-1217','','Neutral',0],
    ['2026-07-14','ORD-0036','#MP3-015',1,'pink',2300,130,0,2430,'Delivered','Courier','Nubala Nafahat','1558102104','advanced policetown, Savar, Dhaka','Delivery on Jul 30-5 Aug','Amber',0],
    ['2026-07-14','ORD-0037','#M9-005',1,'Red',2400,130,0,2530,'Delivered','Courier','Marjia','1961231556','road:21 block:c section:12 Mirpur','','Neutral',0],
    ['2026-07-15','ORD-0038','#MP3-016',1,'pink',2300,130,0,2430,'Delivered','Courier','Nusrat jahan navila','1882537931','105-F/12 bashundhara R/A, Dhaka','','Neutral',0],
    ['2026-07-15','ORD-0039','#MP3-017',1,'pink',2200,130,0,2330,'Delivered','Courier','MD Risan','1700959004','House #126, Bashundhara, Dhaka','','Neutral',0],
    ['2026-07-15','ORD-0040','#WC-009',1,'Golden',450,120,0,570,'Delivered','Courier','Mubain Maisuna','1610051978','Patuakhali sabujbag mor, Barisal','','Neutral',0],
    ['2026-07-15','ORD-0041','#SP-001 & 002',2,'White and black',1300,130,0,2730,'Delivered','Courier','Adhora Banik Joye','1716822679','Vatikhana Chandra para, Barishal','','Neutral',0],
    ['2026-07-15','ORD-0042','#MP3-018',1,'White',2300,130,0,2430,'Delivered','Courier','Sidratul Muntaha','1575622044','Mohammadpur, Bosila, Robi Raj Tower','','Neutral',0],
    ['2026-07-16','ORD-0043','#WC-010',1,'Golden',450,115,0,565,'Delivered','Courier','Ratri','1716602459','jatrabari, soniakhra','','Neutral',0],
    ['2026-07-16','ORD-0044','#MP3-019',1,'pink',2300,130,0,2430,'Delivered','Courier','Raina adittri','1311022390','Mirpur 12 DOHS','','Neutral',0],
    ['2026-07-16','ORD-0045','#MP3-020',1,'pink',2300,130,0,2430,'Delivered','Courier','alif','1313583132','House-79 Road-12 Sector-13 Uttara','Delivery must be on office hour, July 16','Amber',0],
    ['2026-07-16','ORD-0046','#OB-002',1,'pink',2000,130,0,2130,'Delivered','Courier','Israt Tamanna','1769195555','Gazipur, Modhumita, turag housing','','Neutral',0],
    ['2026-07-17','ORD-0047','#MP3-021',1,'Black',2300,130,0,2430,'Delivered','Courier','Nizu','1749245295','305,47 Neptune heights, Ramna Dhaka','','Neutral',0],
    ['2026-07-17','ORD-0048','#SP-004',1,'Green',1050,0,1050,0,'Delivered','bKash','Mesbah','1581245407','Abdur Para','','Neutral',0],
    ['2026-07-17','ORD-0049','#SP-003',1,'Green',1023,0,1023,0,'Delivered','bKash','Tafhim','1619122348','Shorif mansion, Chittagong','','Neutral',0],
    ['2026-07-17','ORD-0050','#MP3-022',1,'Black',2300,130,2430,0,'Delivered','bKash','Fahim','1627279174','1171no house, kazipara, kafrul, Dhaka','','Neutral',0],
    ['2026-07-17','ORD-0051','#MP3-023',1,'Silver',2300,130,0,2430,'Delivered','Courier','Rawan Sultana','1898919427','Tairunnessa medical college, Gazipur','','Neutral',0],
    ['2026-07-17','ORD-0052','#MP3-024',1,'Silver',2300,130,0,2430,'Delivered','Courier','Sabinta','1625194677','singair, Manikganj','','Neutral',0],
    ['2026-07-18','ORD-0053','#MP3-025',1,'Silver',2300,130,0,2430,'Pending','Courier','Taring nane','1827741808','Mohammad bag, kodomtoli, dhaka','Dispatch on 18th july','Amber',0],
    ['2026-07-18','ORD-0054','#MP3-026',1,'pink',2300,130,0,2430,'Delivered','Courier','robin','1624929612','mirpur bazar','','Neutral',0],
    ['2026-07-18','ORD-0055','#MP3-027',1,'Black',2300,130,0,2430,'Delivered','Courier','mahi','1719636402','joyag bazer sonaimuri noakhali','','Neutral',0],
    ['2026-07-19','ORD-0056','#MP3-028',1,'Black',2300,130,0,2430,'Pending','Courier','safi','1928722746','banasree rampura block-c road-17','','Neutral',0],
    ['2026-07-20','ORD-0057','#MP3-029',1,'silver',0,0,0,0,'Returned','Courier','Rithi','1723752122','Mugda, Dhaka-atish dipankar road','Canceled','Red',0],
    ['2026-07-20','ORD-0058','#MP3-030',1,'Black',2300,130,0,2430,'Pending','Courier','Ayesha','1732039826','Vatara thanar samne, Dhaka','','Neutral',0],
    ['2026-07-21','ORD-0059','#MP3-031',1,'White',2300,130,0,2430,'Pending','Courier','Tawsif Bin Nasir','1347200391','55, Road-04, Aftabnagar, Dhaka','','Neutral',0],
    ['2026-07-21','ORD-0060','#MP3-032',1,'White',0,0,0,0,'Returned','Courier','Alimul Islam','1985145565','Mirpur DOHS road 10','Canceled / Delivery after 12 Aug','Red',0],
    ['2026-07-21','ORD-0061','#MP3-033',1,'White',2300,130,0,2430,'Pending','Courier','Sumi islam','1611666476','Bashundhara R/A, D block, House 454','','Neutral',0],
    ['2026-07-21','ORD-0062','#MP3-034',1,'White',2300,130,0,2430,'Pending','Courier','Mortuza Kashem','1730300333','House 28/1, road-6, dhanmondi, dhaka','','Neutral',0],
    ['2026-07-21','ORD-0063','#MP3-035',1,'Black',2300,130,0,2430,'Pending','Courier','Tajwar Farhad','1728489808','Fishari link road, Kishorganj','','Neutral',0],
    ['2026-07-21','ORD-0064','#MP3-036',1,'White',2300,130,0,2430,'Pending','Courier','Zuhayer Anjum','1876155808','57 house, west Shewrapara, Dhaka','','Neutral',0],
    ['2026-07-22','ORD-0065','#MP3-037',1,'Black',2300,130,0,2430,'Pending','bKash','Mitua','1833382766','Dhaka','','Neutral',0],
    ['2026-07-22','ORD-0066','#MP3-038',1,'Black',2300,130,0,2430,'Delivered','Courier','Afia','1405093815','Munshigonj, sreenagar, sholaghar Bazar','','Neutral',0],
    ['2026-07-22','ORD-0067','#WC-012',1,'Golden',450,80,0,530,'Delivered','Courier','Jhumur','1817774072','Ctg, 88 Panchlish, flat C-12','','Neutral',0],
    ['2026-07-22','ORD-0068','#SL-001',1,'Butterfly',4500,130,1350,3280,'Delivered','Courier','Dua','1919852434','2 No Newtown, Sadar, Dinajpur','Delivery before Aug 10','Amber',0],
    ['2026-07-23','ORD-0069','#M9-006',1,'Red',2500,130,0,2630,'Pending','Courier','Fahim','1722840900','Narayanganj araihazar panchrukhi','Gift a makeup mirror','Blue',0],
    ['2026-07-23','ORD-0070','#MP3-039',1,'pink',2300,130,0,2430,'Pending','Courier','Tasfia','1766501814','Thana: Burichang','','Neutral',0],
    ['2026-07-23','ORD-0071','#MP3-040',1,'pink',2300,130,430,2000,'Delivered','Courier','joti','1745174344','Gorosthan Road','','Neutral',0],
    ['2026-07-24','ORD-0072','#M26-003',1,'pink',2000,130,0,2130,'Pending','Courier','Shafa','1309996231','Chattogram/Cumilla','Exchange Req','Amber',0],
    ['2026-07-24','ORD-0073','#LK-010',1,'pink',2700,130,0,2830,'Delivered','Courier','মামুন','1682653232','43/10-C shamibag, tikatoli, dhaka','','Neutral',0],
    ['2026-07-24','ORD-0074','#LK-011',1,'white',2700,130,0,2830,'Delivered','Courier','Nuzhat Jahan','1904925861','Sornali Garden, mirpur 13','','Neutral',0],
    ['2026-07-24','ORD-0075','#SL-002',1,'Pink 32 gb butterfly',6000,130,2000,4130,'Pending','Cash','Saikat','1602474997','Daffodil Int. Univ, Ashulia, Savar','','Neutral',0],
    ['2026-07-24','ORD-0076','#MP3-041',1,'White',2300,130,0,2430,'Pending','Courier','Redwan Karim Adil','1715996714','House# 50, Merul Badda, Dhaka','','Neutral',0],
    ['2026-07-24','ORD-0077','#MP3-042',1,'White',2300,130,0,2430,'Pending','Courier','Jerin','1731916149','Barishal sadar, bot-tola','','Neutral',0],
    ['2026-07-24','ORD-0078','#MP3-043',1,'White',2300,130,0,2430,'Pending','Courier','Ahanaf Abrar','1613005991','plot 59,1&2 Kamal soroni, Dhaka 1216','','Neutral',0],
    ['2026-07-24','ORD-0079','#MP3-044',1,'White',2300,130,0,2430,'Pending','Courier','Miraz','1918017454','Kajla adrsha road, Zatrabari, Dhaka-1236','','Neutral',0],
    ['2026-07-24','ORD-0080','#MP3-045',1,'White',2300,130,0,2430,'Pending','Courier','Mahi Islam','1829358011','Uttara-10, Rajabari mosjid','','Neutral',0],
    ['2026-07-24','ORD-0081','#H1-002',1,'Silver',2350,130,0,2480,'Pending','Courier','Zaheen','1613334030','Mohammadpur nobody housing','','Neutral',0],
    ['2026-07-25','ORD-0082','#MP3-046',1,'Silver',2350,130,0,2480,'Pending','Courier','Bushra','1917586926','Gulshan 2 road 42 house 31','','Neutral',0],
    ['2026-07-25','ORD-0083','#MP3-047',1,'Silver',2350,130,0,2480,'Pending','Courier','adrita','1710191948','sector 12 road 5 house 25 Uttara','','Neutral',0],
    ['2026-07-25','ORD-0084','#MP3-048',1,'Silver',2350,130,0,2480,'Pending','Courier','Tamjid sami','1332119321','3/3 south begun Bari, Tejgaon','','Neutral',0],
    ['2026-07-25','ORD-0085','#MP3-049',1,'Silver',2350,130,0,2480,'Pending','Courier','Mohd Affan','1326847957','Ad-din Akij Medical College, Khulna','','Neutral',0],
    ['2026-07-26','ORD-0086','#MP3-050',1,'Silver',2000,130,0,2130,'Pending','Courier','Jafnun Fatema','1601100840','village-Damdama','','Neutral',0],
    ['2026-07-26','ORD-0087','#MP3-051',1,'Black',2300,130,0,2430,'Pending','Courier','dip','1874493651','Dhaka, north Badda, Cha-48/A','','Neutral',0],
    ['2026-07-26','ORD-0088','#MP3-052',1,'Silver',2300,130,0,2430,'Pending','Courier','Nahid mollah','1811018266','road 1 sector 18 Rajuk uttara','','Neutral',0],
    ['2026-07-26','ORD-0089','#BF-001',1,'Black',2950,130,800,2280,'Pending','bKash','Rowshan Aqsa','1340764477','Fsrel Rahmaniah tower','','Neutral',0],
    ['2026-07-27','ORD-0090','#LK-012',1,'Black',2800,130,500,2430,'Pending','bKash','fowziya','1777085141','House 26, Road 07, Niketan, Gulshan','','Neutral',0],
    ['2026-07-27','ORD-0091','#MP3-053',1,'White',2300,130,0,2430,'Pending','Courier','Jahin bin rokib','1944957235','Mohilla college road, Rajshahi','','Neutral',0],
    ['2026-07-27','ORD-0092','#MP3-054',1,'Silver flower',2300,130,0,2430,'Pending','Courier','Tashdid Ashrar','1684293525','Chauddagram, Cumilla','','Neutral',0],
    ['2026-07-27','ORD-0093','#MP3-055',1,'White',2300,130,0,2430,'Pending','Courier','Sunjida syed','1844020100','1195, malibagh Chowdhury para, dhaka','','Neutral',0],
    ['2026-07-27','ORD-0094','#WC-014',1,'Silver',380,130,0,510,'Delivered','Courier','Priya Bhuiya','1811112181','baunia bazar, road-114/1, dhaka-1230','','Neutral',0],
    ['2026-07-27','ORD-0095','#LK-013',1,'White',2800,130,0,2930,'Pending','Courier','Eshtiak Alam Shovon','1318762088','Rampura banasree B block Road 5/1','','Neutral',0],
    ['2026-07-29','ORD-0096','#WC-015',1,'Golden',370,120,0,490,'Delivered','Courier','Farzana Faria','1305501940','ashulia, baipail, buri bazar','','Neutral',0],
    ['2026-07-29','ORD-0097','#MP3-057&058',2,'White',2300,130,0,4730,'Pending','Courier','Asna zameen','1331513404','Dhaka national medical college, sutrapur','','Neutral',0],
    ['2026-07-29','ORD-0098','#MP3-059',1,'White',2300,130,0,2430,'Pending','Courier','jeba','1722549759','Firoz Filling station, Narayanganj','','Neutral',0],
    ['2026-07-31','ORD-0099','#M9-007',1,'Black',0,0,0,0,'Returned','Courier','Mredad mahmud','1584110074','house no 4, section 12, mirpur','Canceled','Red',0],
    ['2026-07-31','ORD-0100','#H1-003',1,'silver',2350,130,0,2480,'Pending','Courier','Rakib','1680008868','Bhuiya para, Al sabah, Naraynganj','','Neutral',0],
    ['2026-07-31','ORD-0101','#H1-004 & MP3-063',2,'Silver & White',2375,0,500,4250,'Pending','Courier','Sahil','1841780334','suvadda Uttar para, Keranigonj Dhaka','','Neutral',0],
    ['2026-07-31','ORD-0102','#MP3-061',1,'Silver',2300,130,0,2430,'Pending','Courier','Fairuz Maliha Lam','1919681886','Khalkul para, Magura Sadar','','Neutral',0],
    ['2026-07-31','ORD-0103','#MP3-062',1,'Black',2300,130,0,2430,'Pending','Courier','yasin','1635713972','Halishahar housing society','','Neutral',0],
    ['2026-07-31','ORD-0104','#MP3-060',1,'Black',2300,130,0,2430,'Pending','Courier','porshi','1788755556','Vhaluka Mymensingh','','Neutral',0],
    ['2026-07-31','ORD-0105','#WC-016',1,'Golden',400,115,0,515,'Pending','Courier','Ikra Rahman','1979063269','72/18, Shantinibash, Demra, Dhaka','','Neutral',0]
  ];

  var out = [];
  for (var i = 0; i < raw.length; i++) {
    var r = raw[i];
    var sku = mapProductCodeToSku_(r[2]);
    var prodName = r[2] + ' (' + sku + ')';
    out.push([
      d_(r[0]),       // A: Date
      r[1],           // B: Order ID
      sku,            // C: SKU
      r[3],           // D: Qty
      r[5],           // E: Unit Price
      'Facebook',     // F: Channel
      r[9],           // G: Status
      prodName,       // H: Product Name
      r[4],           // I: Color
      'None',         // J: Jack Type
      r[6],           // K: Courier Charge
      r[7],           // L: Advance Payment
      r[8],           // M: Due on Delivery
      r[10],          // N: Payment Method
      r[11],          // O: Buyer Name
      r[12],          // P: Phone
      r[13],          // Q: Address
      r[14],          // R: Order Note
      r[15],          // S: Note Color
      r[16],          // T: Refund Amount
      r[16] > 0 ? 'bKash' : '' // U: Refund Method
    ]);
  }
  return out;
}

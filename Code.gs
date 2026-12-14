/**
 * SHASHIKANT STOCK LIVE SYSTEM
 * Google Apps Script backend
 *
 * Setup:
 * 1. Open script.google.com and create a project.
 * 2. Add this file as Code.gs and add index.html.
 * 3. Run setupStockSystem() once and authorize.
 * 4. Deploy > New deployment > Web app.
 *
 * Note: GOOGLEFINANCE is delayed/limited and does not provide MCX futures.
 * MCX/Crude/Dhan live quotes require a licensed broker/data feed integration.
 */

const APP_CONFIG = {
  title: 'SHASHIKANT STOCK LIVE SYSTEM',
  refreshSeconds: 60,
  sheets: {
    signals: 'Live_Signals',
    commodities: 'Commodities_Global_Live',
    usImpact: 'US_Market_Impact',
    chart: 'Company_Dropdown_Chart'
  }
};

function doGet(e) {
  if (e && (e.parameter.api === '1' || e.parameter.format === 'json')) {
    return ContentService.createTextOutput(JSON.stringify(getDashboardData()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle(APP_CONFIG.title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Stock Live System')
    .addItem('Setup / Repair Dashboard Sheets', 'setupStockSystem')
    .addItem('Refresh Market Formulas', 'refreshMarketFormulas')
    .addToUi();
}

function setupStockSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from a Google Spreadsheet, or set a spreadsheet ID.');

  setupSignalsSheet_(ss);
  setupCommoditiesSheet_(ss);
  setupUsImpactSheet_(ss);
  setupChartSheet_(ss);
  SpreadsheetApp.flush();
  return 'Dashboard sheets are ready.';
}

function setupSignalsSheet_(ss) {
  const sh = getOrCreateSheet_(ss, APP_CONFIG.sheets.signals);
  sh.clear();
  const rows = [
    ['Symbol', 'GoogleFinance Symbol', 'LTP', 'Previous Close', 'Change %', 'Signal', 'Stop Loss', 'Target 1', 'Target 2', 'Updated At'],
    ['NIFTY 50', 'INDEXNSE:NIFTY_50', '', '', '', '', '', '', '', ''],
    ['BANK NIFTY', 'INDEXNSE:BANKNIFTY', '', '', '', '', '', '', '', ''],
    ['RELIANCE', 'NSE:RELIANCE', '', '', '', '', '', '', '', ''],
    ['HDFCBANK', 'NSE:HDFCBANK', '', '', '', '', '', '', '', ''],
    ['ICICIBANK', 'NSE:ICICIBANK', '', '', '', '', '', '', '', ''],
    ['SBIN', 'NSE:SBIN', '', '', '', '', '', '', '', ''],
    ['INFY', 'NSE:INFY', '', '', '', '', '', '', '', ''],
    ['TCS', 'NSE:TCS', '', '', '', '', '', '', '', ''],
    ['ITC', 'NSE:ITC', '', '', '', '', '', '', '', ''],
    ['TATAMOTORS', 'NSE:TATAMOTORS', '', '', '', '', '', '', '', '']
  ];
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  for (let r = 2; r <= rows.length; r++) {
    sh.getRange(r, 3).setFormula('=IFERROR(GOOGLEFINANCE(B' + r + ',"price"),"")');
    sh.getRange(r, 4).setFormula('=IFERROR(GOOGLEFINANCE(B' + r + ',"closeyest"),"")');
    sh.getRange(r, 5).setFormula('=IFERROR((C' + r + '/D' + r + '-1)*100,"")');
    sh.getRange(r, 6).setFormula('=IF(OR(C' + r + '="",D' + r + '=""),"WAIT",IF(E' + r + '>0.35,"BUY",IF(E' + r + '<-0.35,"SELL","HOLD")))');
    sh.getRange(r, 7).setFormula('=IF(C' + r + '="","",ROUND(C' + r + '*0.99,2))');
    sh.getRange(r, 8).setFormula('=IF(C' + r + '="","",ROUND(C' + r + '*1.01,2))');
    sh.getRange(r, 9).setFormula('=IF(C' + r + '="","",ROUND(C' + r + '*1.02,2))');
    sh.getRange(r, 10).setValue(new Date());
  }
  styleSheet_(sh, rows[0].length);
  sh.getRange('C2:D').setNumberFormat('#,##0.00');
  sh.getRange('E2:E').setNumberFormat('0.00"%"');
}

function setupCommoditiesSheet_(ss) {
  const sh = getOrCreateSheet_(ss, APP_CONFIG.sheets.commodities);
  sh.clear();
  const rows = [
    ['Instrument', 'Market', 'Symbol / Feed', 'LTP', 'Change %', 'Feed Status', 'Updated At'],
    ['GOLD', 'MCX', 'Dhan API required', '', '', 'CONNECT BROKER FEED', ''],
    ['SILVER', 'MCX', 'Dhan API required', '', '', 'CONNECT BROKER FEED', ''],
    ['CRUDE OIL', 'MCX', 'Dhan API required', '', '', 'CONNECT BROKER FEED', ''],
    ['NATURAL GAS', 'MCX', 'Dhan API required', '', '', 'CONNECT BROKER FEED', ''],
    ['BRENT CRUDE', 'GLOBAL', 'External market feed required', '', '', 'CONNECT DATA FEED', ''],
    ['WTI CRUDE', 'GLOBAL', 'External market feed required', '', '', 'CONNECT DATA FEED', ''],
    ['GOLD SPOT', 'GLOBAL', 'External market feed required', '', '', 'CONNECT DATA FEED', '']
  ];
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  styleSheet_(sh, rows[0].length);
}

function setupUsImpactSheet_(ss) {
  const sh = getOrCreateSheet_(ss, APP_CONFIG.sheets.usImpact);
  sh.clear();
  const rows = [
    ['US Market Instrument', 'GoogleFinance Symbol', 'LTP', 'Previous Close', 'Change %', 'India Impact'],
    ['S&P 500', 'INDEXSP:.INX', '', '', '', ''],
    ['NASDAQ', 'INDEXNASDAQ:IXIC', '', '', '', ''],
    ['DOW JONES', 'INDEXDJX:.DJI', '', '', '', ''],
    ['US 10Y Yield', '', '', '', '', 'Manual / feed required'],
    ['DOLLAR INDEX', '', '', '', '', 'Manual / feed required'],
    ['VIX', 'INDEXCBOE:VIX', '', '', '', '']
  ];
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  for (let r = 2; r <= 4; r++) {
    sh.getRange(r, 3).setFormula('=IFERROR(GOOGLEFINANCE(B' + r + ',"price"),"")');
    sh.getRange(r, 4).setFormula('=IFERROR(GOOGLEFINANCE(B' + r + ',"closeyest"),"")');
    sh.getRange(r, 5).setFormula('=IFERROR((C' + r + '/D' + r + '-1)*100,"")');
    sh.getRange(r, 6).setFormula('=IF(E' + r + '="","WAIT",IF(E' + r + '>0.5,"POSITIVE BIAS",IF(E' + r + '<-0.5,"NEGATIVE BIAS","NEUTRAL")))');
  }
  sh.getRange(7, 3).setFormula('=IFERROR(GOOGLEFINANCE(B7,"price"),"")');
  sh.getRange(7, 4).setFormula('=IFERROR(GOOGLEFINANCE(B7,"closeyest"),"")');
  sh.getRange(7, 5).setFormula('=IFERROR((C7/D7-1)*100,"")');
  sh.getRange(7, 6).setFormula('=IF(E7="","WAIT",IF(E7>0.5,"RISK-OFF WATCH",IF(E7<-0.5,"RISK-ON WATCH","NEUTRAL")))');
  styleSheet_(sh, rows[0].length);
}

function setupChartSheet_(ss) {
  const sh = getOrCreateSheet_(ss, APP_CONFIG.sheets.chart);
  sh.clear();
  sh.getRange(1, 1, 1, 4).setValues([['Selected Company', 'GoogleFinance Symbol', 'Date', 'Close']]);
  sh.getRange('A2:B2').setValues([['RELIANCE', 'NSE:RELIANCE']]);
  sh.getRange('C2').setFormula('=IFERROR(INDEX(GOOGLEFINANCE(B2,"close",TODAY()-30,TODAY()),,1),"")');
  sh.getRange('D2').setFormula('=IFERROR(INDEX(GOOGLEFINANCE(B2,"close",TODAY()-30,TODAY()),,2),"")');
  styleSheet_(sh, 4);
}

function refreshMarketFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No active spreadsheet found.');
  setupSignalsSheet_(ss);
  setupUsImpactSheet_(ss);
  SpreadsheetApp.flush();
  return 'Market formulas refreshed.';
}

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No active spreadsheet is linked to this Apps Script project.');
  return {
    title: APP_CONFIG.title,
    updatedAt: new Date().toISOString(),
    refreshSeconds: APP_CONFIG.refreshSeconds,
    signals: readSheetObjects_(ss, APP_CONFIG.sheets.signals),
    commodities: readSheetObjects_(ss, APP_CONFIG.sheets.commodities),
    usImpact: readSheetObjects_(ss, APP_CONFIG.sheets.usImpact)
  };
}

function readSheetObjects_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getDisplayValues();
  const headers = values.shift();
  return values.filter(row => row.some(cell => cell !== '')).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function styleSheet_(sh, columns) {
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, columns)
    .setBackground('#14243a')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sh.autoResizeColumns(1, columns);
}

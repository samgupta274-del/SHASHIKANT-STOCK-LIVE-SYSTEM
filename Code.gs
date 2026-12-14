/**
 * SHASHIKANT STOCK LIVE SYSTEM — FREE DATA EDITION
 * Yahoo Finance chart endpoint (unofficial; delayed/limited; may rate-limit).
 * Never use this feed as a guaranteed execution price.
 */
const APP_CONFIG = {title:'SHASHIKANT STOCK LIVE SYSTEM', refreshSeconds:30};
const SYMBOLS = {
  'NIFTY 50':'%5ENSEI',
  'BANK NIFTY':'%5ENSEBANK',
  'SENSEX':'%5EBSESN',
  'RELIANCE':'RELIANCE.NS',
  'HDFCBANK':'HDFCBANK.NS',
  'ICICIBANK':'ICICIBANK.NS',
  'SBIN':'SBIN.NS',
  'INFY':'INFY.NS',
  'TCS':'TCS.NS'
};
function doGet(e) {
  if (e && e.parameter && e.parameter.api === '1') {
    return ContentService.createTextOutput(JSON.stringify(getDashboardData())).setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index').setTitle(APP_CONFIG.title)
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function include(name){return HtmlService.createHtmlOutputFromFile(name).getContent();}
function onOpen(){
  SpreadsheetApp.getUi().createMenu('Stock Live System')
    .addItem('Create / Repair sheets','setupStockSystem').addToUi();
}
function setupStockSystem(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss) throw new Error('Open this Apps Script from a Google Sheet.');
  const sh=ss.getSheetByName('Live_Signals')||ss.insertSheet('Live_Signals');
  sh.clear();
  sh.getRange(1,1,10,4).setValues([
    ['Symbol','Feed','LTP','Feed status'],
    ['NIFTY 50','Yahoo Finance','',''],
    ['BANK NIFTY','Yahoo Finance','',''],
    ['SENSEX','Yahoo Finance','',''],
    ['RELIANCE','Yahoo Finance','',''],
    ['HDFCBANK','Yahoo Finance','',''],
    ['ICICIBANK','Yahoo Finance','',''],
    ['SBIN','Yahoo Finance','',''],
    ['INFY','Yahoo Finance','',''],
    ['TCS','Yahoo Finance','','']
  ]);
  sh.setFrozenRows(1); sh.getRange('A1:D1').setBackground('#14243a').setFontColor('#ffffff').setFontWeight('bold');
  return 'Live_Signals sheet created.';
}
function getDashboardData(){
  const symbols=Object.keys(SYMBOLS);
  const quotes=symbols.map(name=>{
    try{
      const d=getYahooChart_(SYMBOLS[name],'1m','1d');
      const q=d.quote;
      const last=q.close[q.close.length-1];
      const prev=d.meta.chartPreviousClose || d.meta.previousClose || q.close.find(x=>x!=null);
      const change=prev ? ((last-prev)/prev)*100 : null;
      const candles=cleanCandles_(q, d.timestamps);
      const tech=analyse_(candles);
      return {symbol:name,price:last,previousClose:prev,changePct:change,candles:candles.slice(-120),feedStatus:'Yahoo Finance · unofficial',updatedAt:new Date().toISOString(),...tech};
    }catch(err){
      return {symbol:name,price:null,changePct:null,candles:[],feedStatus:'UNAVAILABLE: '+String(err.message||err).slice(0,100),updatedAt:new Date().toISOString()};
    }
  });
  return {title:APP_CONFIG.title,updatedAt:new Date().toISOString(),refreshSeconds:APP_CONFIG.refreshSeconds,source:'Yahoo Finance chart endpoint (unofficial)',delayNote:'Not an exchange-authorized real-time feed. Quotes may be delayed, incomplete or unavailable.',quotes:quotes};
}
function getChartData(symbol, interval){
  const ticker=SYMBOLS[symbol]||String(symbol||'').toUpperCase()+'.NS';
  const map={'1m':['1m','1d'],'3m':['2m','5d'],'5m':['5m','5d'],'15m':['15m','1mo'],'1h':['60m','3mo'],'1D':['1d','1y']};
  const cfg=map[interval]||map['1m'];
  const d=getYahooChart_(ticker,cfg[0],cfg[1]);
  return {symbol:symbol,interval:interval,candles:cleanCandles_(d.quote,d.timestamps),source:'Yahoo Finance · unofficial',updatedAt:new Date().toISOString()};
}
function getYahooChart_(symbol, interval, range){
  const url='https://query1.finance.yahoo.com/v8/finance/chart/'+symbol+'?range='+range+'&interval='+interval+'&includePrePost=false';
  const res=UrlFetchApp.fetch(url,{muteHttpExceptions:true,headers:{'User-Agent':'Mozilla/5.0'}});
  if(res.getResponseCode()!==200) throw new Error('Data provider HTTP '+res.getResponseCode());
  const json=JSON.parse(res.getContentText());
  if(!json.chart||json.chart.error||!json.chart.result||!json.chart.result.length) throw new Error('No quote returned by provider');
  const result=json.chart.result[0], q=result.indicators.quote[0];
  return {meta:result.meta,timestamps:result.timestamp||[],quote:q};
}
function cleanCandles_(q,timestamps){
  const out=[];
  for(let i=0;i<timestamps.length;i++){
    const o=q.open[i],h=q.high[i],l=q.low[i],c=q.close[i],v=q.volume[i]||0;
    if(o!=null&&h!=null&&l!=null&&c!=null) out.push({time:timestamps[i],open:o,high:h,low:l,close:c,volume:v});
  }
  return out;
}
function ema_(values,period){
  if(values.length<period)return null;
  const k=2/(period+1); let e=values.slice(0,period).reduce((a,b)=>a+b,0)/period;
  for(let i=period;i<values.length;i++)e=values[i]*k+e*(1-k);
  return e;
}
function rsi_(values,period){
  if(values.length<=period)return null;
  let gains=0,losses=0;
  for(let i=values.length-period;i<values.length;i++){const d=values[i]-values[i-1];if(d>0)gains+=d;else losses-=d;}
  if(losses===0)return 100;
  const rs=(gains/period)/(losses/period);return 100-(100/(1+rs));
}
function analyse_(candles){
  if(candles.length<25)return {signal:'WAIT',confidence:0,reason:'Not enough intraday candles',ema9:null,ema20:null,rsi:null,forecast10m:null};
  const closes=candles.map(x=>x.close), e9=ema_(closes,9),e20=ema_(closes,20),rsi=rsi_(closes,14);
  const recent=closes.slice(-10), momentum=(recent[recent.length-1]-recent[0])/recent[0]*100;
  const up=e9>e20&&momentum>0&&rsi>=50&&rsi<72;
  const down=e9<e20&&momentum<0&&rsi<=50&&rsi>28;
  const signal=up?'BUY BIAS':down?'SELL BIAS':'WAIT';
  const strength=Math.min(90,Math.round(45+Math.abs(momentum)*12+(Math.abs(e9-e20)/closes[closes.length-1])*1000));
  const forecast10m=closes[closes.length-1]*(1+Math.max(-0.35,Math.min(0.35,momentum*0.65))/100);
  return {signal:signal,confidence:signal==='WAIT'?0:strength,reason:signal==='WAIT'?'Mixed momentum / confirmation missing':(up?'EMA9 above EMA20; RSI and momentum positive':'EMA9 below EMA20; RSI and momentum negative'),ema9:e9,ema20:e20,rsi:rsi,momentumPct:momentum,forecast10m:forecast10m};
}


/**
 * Historical walk-forward test.
 * Yahoo intraday history is commonly limited (5m bars: approx. 60 days).
 * Signal uses bar i close; simulated entry is next bar open; exit is bar i+2 close.
 * Includes configurable round-trip friction; defaults to 0.05% (assumption, not broker fee quote).
 */
function runTenMinuteBacktest(symbol, frictionPct) {
  const name = SYMBOLS[symbol] ? symbol : 'NIFTY 50';
  const friction = (frictionPct === undefined || frictionPct === null) ? 0.05 : Math.max(0, Number(frictionPct));
  const d = getYahooChart_(SYMBOLS[name], '5m', '60d');
  const candles = cleanCandles_(d.quote, d.timestamps);
  if (candles.length < 100) throw new Error('Provider returned too few 5-minute candles for a meaningful test.');
  const closes = candles.map(c => c.close);
  const e9 = emaSeries_(closes, 9), e20 = emaSeries_(closes, 20), rsis = rsiSeries_(closes, 14);
  const trades = [];
  let equity = 1, peak = 1, maxDrawdown = 0, wins = 0, grossWin = 0, grossLoss = 0;
  for (let i = 25; i < candles.length - 2; i++) {
    const mom = (closes[i] - closes[i-3]) / closes[i-3] * 100;
    const rsi = rsis[i];
    let side = '';
    if (e9[i] > e20[i] && mom > 0 && rsi >= 50 && rsi < 72) side = 'BUY';
    else if (e9[i] < e20[i] && mom < 0 && rsi <= 50 && rsi > 28) side = 'SELL';
    if (!side) continue;
    const entry = candles[i+1].open;
    const exit = candles[i+2].close;
    if (!entry || !exit) continue;
    const gross = side === 'BUY' ? (exit-entry)/entry*100 : (entry-exit)/entry*100;
    const net = gross - friction;
    trades.push({side:side, signalTime:candles[i].time, entryTime:candles[i+1].time, entry:entry, exit:exit, grossPct:gross, netPct:net});
    if (net > 0) { wins++; grossWin += net; } else { grossLoss += Math.abs(net); }
    equity *= (1 + net/100);
    peak = Math.max(peak, equity);
    maxDrawdown = Math.max(maxDrawdown, (peak-equity)/peak*100);
  }
  const buys = trades.filter(t=>t.side==='BUY'), sells=trades.filter(t=>t.side==='SELL');
  const avg = trades.length ? trades.reduce((s,t)=>s+t.netPct,0)/trades.length : 0;
  return {
    symbol:name, interval:'5m', horizon:'10 minutes (2 bars)', requestedRange:'60d',
    availableBars:candles.length, firstBar:candles[0].time, lastBar:candles[candles.length-1].time,
    tradeCount:trades.length, buyTrades:buys.length, sellTrades:sells.length,
    wins:wins, losses:trades.length-wins, winRate:trades.length? wins/trades.length*100:0,
    averageNetReturnPct:avg, compoundedReturnPct:(equity-1)*100,
    profitFactor:grossLoss?grossWin/grossLoss:(grossWin?null:0),
    maxDrawdownPct:maxDrawdown, frictionPct:friction,
    recentTrades:trades.slice(-25).reverse(),
    source:'Yahoo Finance unofficial historical intraday endpoint',
    limitations:'This free provider generally limits 5-minute intraday history to about 60 days. It cannot validate 3–6 months of 10-minute predictions. Results are historical simulation, not future accuracy.'
  };
}
function emaSeries_(values, period) {
  const out=Array(values.length).fill(null); if(values.length<period)return out;
  const k=2/(period+1); let e=values.slice(0,period).reduce((a,b)=>a+b,0)/period; out[period-1]=e;
  for(let i=period;i<values.length;i++){e=values[i]*k+e*(1-k);out[i]=e;} return out;
}
function rsiSeries_(values, period) {
  const out=Array(values.length).fill(null); if(values.length<=period)return out;
  let gain=0,loss=0;
  for(let i=1;i<=period;i++){const d=values[i]-values[i-1];if(d>0)gain+=d;else loss-=d;}
  let ag=gain/period, al=loss/period; out[period]=al===0?100:100-100/(1+ag/al);
  for(let i=period+1;i<values.length;i++){const d=values[i]-values[i-1];ag=(ag*(period-1)+Math.max(d,0))/period;al=(al*(period-1)+Math.max(-d,0))/period;out[i]=al===0?100:100-100/(1+ag/al);}
  return out;
}


/* ===== LIVE DATA HARDENING PATCH (2026-12) =====
 * Keeps the existing index.html API contract intact.
 * Adds short cache, retry handling, null-safe candles and clearer feed status.
 * Yahoo Finance is unofficial and must not be treated as exchange-authorized live data.
 */
function getDashboardData() {
  var names = Object.keys(SYMBOLS);
  var quotes = [];
  for (var i = 0; i < names.length; i++) {
    var name = names[i];
    try {
      var d = getYahooChart_(SYMBOLS[name], '1m', '1d');
      var candles = cleanCandles_(d.quote, d.timestamps);
      if (!candles.length) throw new Error('Provider returned no valid candles');
      var last = candles[candles.length - 1].close;
      var prev = Number(d.meta.chartPreviousClose || d.meta.previousClose || 0);
      if (!(prev > 0)) {
        // Use the first valid candle only as a last-resort reference, never a hardcoded quote.
        prev = candles.length > 1 ? candles[0].close : last;
      }
      var tech = analyse_(candles);
      quotes.push({
        symbol: name,
        price: last,
        previousClose: prev,
        changePct: prev > 0 ? ((last - prev) / prev) * 100 : null,
        candles: candles.slice(-120),
        feedStatus: 'Yahoo Finance · unofficial',
        updatedAt: new Date().toISOString(),
        marketTime: d.meta && d.meta.exchangeTimezoneName ? d.meta.exchangeTimezoneName : '',
        ...tech
      });
    } catch (err) {
      quotes.push({
        symbol: name, price: null, previousClose: null, changePct: null,
        candles: [], signal: 'WAIT', confidence: 0, rsi: null, forecast10m: null,
        feedStatus: 'UNAVAILABLE: ' + String(err && err.message ? err.message : err).slice(0, 140),
        updatedAt: new Date().toISOString()
      });
    }
  }
  return {
    title: APP_CONFIG.title,
    updatedAt: new Date().toISOString(),
    refreshSeconds: APP_CONFIG.refreshSeconds,
    source: 'Yahoo Finance chart endpoint (unofficial)',
    delayNote: 'Unofficial public feed; may be delayed, throttled or unavailable. Not an exchange-authorized execution feed.',
    quotes: quotes
  };
}

function getChartData(symbol, interval) {
  var name = String(symbol || 'NIFTY 50').trim().toUpperCase();
  if (!SYMBOLS[name]) throw new Error('Unsupported symbol: ' + name);
  var map = {
    '1m': ['1m', '1d'],
    '3m': ['2m', '5d'],
    '5m': ['5m', '5d'],
    '15m': ['15m', '1mo'],
    '1h': ['60m', '3mo'],
    '1D': ['1d', '1y']
  };
  var selected = map[String(interval || '1m')] || map['1m'];
  var d = getYahooChart_(SYMBOLS[name], selected[0], selected[1]);
  var candles = cleanCandles_(d.quote, d.timestamps);
  if (!candles.length) throw new Error('No chart candles available for ' + name + '. Try another timeframe.');
  return {
    symbol: name,
    interval: interval || '1m',
    candles: candles,
    source: 'Yahoo Finance · unofficial',
    updatedAt: new Date().toISOString()
  };
}

/** Cached, retrying Yahoo chart fetch. Cache is deliberately short to reduce stale quotes. */
function getYahooChart_(symbol, interval, range) {
  var cache = CacheService.getScriptCache();
  var key = 'yf_' + String(symbol + '_' + interval + '_' + range).replace(/[^A-Za-z0-9_]/g, '_');
  try {
    var cached = cache.get(key);
    if (cached) return JSON.parse(cached);
  } catch (cacheReadErr) {
    // Continue to provider if cache is unavailable/corrupt.
  }

  var url = 'https://query1.finance.yahoo.com/v8/finance/chart/' +
    encodeURIComponent(symbol) + '?range=' + encodeURIComponent(range) +
    '&interval=' + encodeURIComponent(interval) + '&includePrePost=false';
  var lastError = '';
  for (var attempt = 0; attempt < 3; attempt++) {
    try {
      var response = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        followRedirects: true,
        headers: {'User-Agent': 'Mozilla/5.0 (compatible; StockDashboard/1.0)'}
      });
      var code = response.getResponseCode();
      if (code === 429 || code >= 500) {
        lastError = 'Data provider HTTP ' + code + ' (temporary/rate limit)';
        if (attempt < 2) Utilities.sleep(350 * (attempt + 1));
        continue;
      }
      if (code !== 200) throw new Error('Data provider HTTP ' + code);
      var json = JSON.parse(response.getContentText());
      if (!json.chart || json.chart.error || !json.chart.result || !json.chart.result.length) {
        var providerMessage = json.chart && json.chart.error && json.chart.error.description;
        throw new Error(providerMessage || 'Provider returned no quote');
      }
      var result = json.chart.result[0];
      if (!result.indicators || !result.indicators.quote || !result.indicators.quote.length) {
        throw new Error('Provider response is missing quote fields');
      }
      var output = {meta: result.meta || {}, timestamps: result.timestamp || [], quote: result.indicators.quote[0]};
      try { cache.put(key, JSON.stringify(output), interval === '1m' ? 20 : 60); } catch (cacheWriteErr) {}
      return output;
    } catch (err) {
      lastError = String(err && err.message ? err.message : err);
      if (attempt < 2 && !/^Data provider HTTP 4/.test(lastError)) Utilities.sleep(250 * (attempt + 1));
      else if (/^Data provider HTTP 4/.test(lastError)) break;
    }
  }
  throw new Error(lastError || 'Unable to fetch market data');
}

function cleanCandles_(quote, timestamps) {
  var out = [];
  if (!quote || !timestamps || !timestamps.length) return out;
  var opens = quote.open || [], highs = quote.high || [], lows = quote.low || [];
  var closes = quote.close || [], volumes = quote.volume || [];
  for (var i = 0; i < timestamps.length; i++) {
    var o = Number(opens[i]), h = Number(highs[i]), l = Number(lows[i]), c = Number(closes[i]);
    if (!timestamps[i] || !isFinite(o) || !isFinite(h) || !isFinite(l) || !isFinite(c) ||
        o <= 0 || h <= 0 || l <= 0 || c <= 0 || h < l) continue;
    out.push({
      time: Number(timestamps[i]), open: o, high: h, low: l, close: c,
      volume: isFinite(Number(volumes[i])) ? Number(volumes[i]) : 0
    });
  }
  out.sort(function(a, b) { return a.time - b.time; });
  // Remove duplicate timestamps so Lightweight Charts receives clean series data.
  var unique = [];
  for (var j = 0; j < out.length; j++) {
    if (!unique.length || unique[unique.length - 1].time !== out[j].time) unique.push(out[j]);
  }
  return unique;
}

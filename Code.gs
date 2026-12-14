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

'use strict';
// The result is a serial in the workbook's own epoch. The change and every
// contribution are intervals. Never display those intervals as dates of 1900.
function changeCalendarAddress(item){
  const a=item.earlierType??item.earlier?.kind,b=item.currentType??item.later?.kind;
  return (item.kind==='formula'||item.kind==='result')&&a===b&&(a==='date'||a==='time');
}
function changeCalendarLabel(data,value,interval=false){
  const negative=value<0,amount=Math.abs(value),date=data.resultType==='date'&&!interval;
  const sign=negative?'−':interval&&amount?'+':'';
  const raw=String(Number(amount.toPrecision(10)))+' d';
  if(interval&&Number.isInteger(amount))return sign+amount+(amount===1?' day':' days');
  if(date&&(negative||!amount&&data.dateSystem==='1900'))return 'Serial '+value;
  const ms=Math.round(amount*86400000);
  if(!Number.isSafeInteger(ms)||!ms&&amount)return sign+raw;
  const days=Math.floor(ms/86400000),within=ms%86400000;
  const pad=n=>String(n).padStart(2,'0');
  const hours=pad(Math.floor((date||interval?within:ms)/3600000));
  const seconds=ms%60000?':'+pad(Math.floor(ms/1000)%60)+(ms%1000?'.'+String(ms%1000).padStart(3,'0'):''):'';
  const clock=hours+':'+pad(Math.floor(ms/60000)%60)+seconds;
  if(!date)return sign+(interval&&days?days+'d ':'')+clock;
  if(!days&&data.dateSystem==='1900')return 'Serial '+value;
  const point=worksheetCalendar(days,data.dateSystem==='1904');
  if(!point)return 'Serial '+value;
  return point.y+'-'+pad(point.m)+'-'+pad(point.d)+(within?' '+clock:'');
}
// A prefilled goal must have exactly the same effect as the raw serial.
// Only use a human-readable default if it round-trips without rounding.
function changeCalendarEntry(data,value){
  if(data.resultType){
    const label=changeCalendarLabel(data,value).replace(/^−/,'-');
    try{if(changeCalendarGoal(data,label)===value)return label}catch{}
  }
  return String(value);
}
function changeResultStyle(sheet,x,y,data){
  if(!data.resultType)return;
  const key=ref(x,y),time=data.resultType==='time';
  const mask=time?'[h]:mm:ss':'yyyy-mm-dd hh:mm:ss';
  sheet.styles[key]={...sheet.styles[key],format:time?'duration':'datetime',numFmt:mask};
  sheet.widths[x]=Math.max(sheet.widths[x]||0,time?146:192);
}

// Tell Excel and Calc these differences are signed counts of days. Leaving
// the cells on General can cause a date subtraction to inherit a clock mask.
function changeIntervalStyle(sheet,x,y){
  const key=ref(x,y);
  sheet.styles[key]={...sheet.styles[key],numFmt:'0.00########" d";-0.00########" d";0" d"'};
  sheet.widths[x]=Math.max(sheet.widths[x]||0,143);
}

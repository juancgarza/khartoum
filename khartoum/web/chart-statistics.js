"use strict";
const trendTypes=[['','None'],['linear','Linear'],['exp','Exponential'],['log','Logarithmic'],['poly','Polynomial'],['power','Power'],['movingAvg','Moving average']];
const errorBarTypes=[['','None'],['stdErr','Standard error'],['percentage','Percentage'],['stdDev','Standard deviation'],['fixedVal','Fixed amount'],['cust','Custom ranges']];
function allowsStatistics(p){
  return ['column','line','area','bar','scatter','bubble','combo'].includes(p.kind);
}
function validateChartStatistics(p){
  if(!p.analysis)return;
  if(!Array.isArray(p.analysis)||p.analysis.length>16||!allowsStatistics(p))throw Error('Invalid chart analysis settings.');
  for(const entry of p.analysis){
    if(!entry)continue;
    if(!trendTypes.some(([key])=>key===entry.trend)||!errorBarTypes.some(([key])=>key===entry.errors))
      throw Error('Unknown trendline or error bar type.');
    if(entry.trend==='poly'&&(!Number.isInteger(entry.order)||entry.order<2||entry.order>6))
      throw Error('Use a polynomial order from 2 to 6.');
    if(entry.trend==='movingAvg'&&(!Number.isInteger(entry.period)||entry.period<2||entry.period>255))
      throw Error('Use a moving average period from 2 to 255.');
    if([entry.forward,entry.backward].some(v=>v!=null&&(!Number.isFinite(v)||v<0||v>10000)))
      throw Error('Use a projection between 0 and 10,000.');
    if(entry.intercept!=null&&(!Number.isFinite(entry.intercept)||entry.trend==='exp'&&entry.intercept<=0))
      throw Error('Use a numeric intercept. An exponential intercept must be positive.');
    if(entry.errors){
      if(!['both','plus','minus'].includes(entry.direction))throw Error('Choose both, positive or negative errors.');
      if(!['stdErr','cust'].includes(entry.errors)&&(!Number.isFinite(entry.amount)||entry.amount<0))
        throw Error('Error amounts must be zero or greater.');
      if(entry.errors==='cust')for(const key of ['plus','minus']){
        if(entry.direction!=='both'&&entry.direction!==key)continue;
        if(typeof entry[key]!=='string'||!entry[key].trim()||entry[key].length>2048)
          throw Error('Select a custom error range for each enabled direction.');
      }
    }
  }
}
// Use a temporary Blood sheet so that the QR fit, variances and moving
// windows share their implementation with the user's worksheet formulas.
// A chart operation never changes the workbook or its calculation clock.
function trendFit(config,xs,ys){
  const {trend,errors}=config;
  const points=xs.map((x,j)=>[x,ys[j]]).filter(p=>p.every(Number.isFinite));
  const n=points.length;
  if(!n)return {};
  const result={},sheet=new BloodWorkbook(['Trend']);
  const set=(x,y,v)=>sheet.setUserInput(0,y+1,x+1,String(v));
  const get=(x,y)=>{
    const cell=sheet.getCell(0,y+1,x+1);
    return cell?.type===1?+cell.text:null;
  };
  const logY=['exp','power'].includes(trend),logX=['log','power'].includes(trend);
  const order=trend==='poly'?config.order:1,period=config.period;
  const fixed=['linear','poly','exp'].includes(trend)&&config.intercept!=null;
  const shift=fixed?(logY?Math.log(config.intercept):config.intercept):0;
  const fit=trend&&trend!=='movingAvg'&&n>=order+Number(!fixed)&&points.every(([x,y])=>(!logX||x>0)&&(!logY||y>0));
  const first=Math.min(...points.map(p=>p[0])),last=Math.max(...points.map(p=>p[0]));
  // Normalize polynomial predictors to keep sixth powers of large serial
  // dates from destroying precision. Expand back only for the equation.
  const mid=trend==='poly'&&!fixed?(first+last)/2:0;
  const scale=trend==='poly'?Math.max(1,last-mid,mid-first):1;
  for(const [j,[x,y]] of points.entries()){
    set(0,j,y);
    if(fit){
      set(1,j,logY?'=LN(A'+(j+1)+')-'+shift:y-shift);
      const u=logX?Math.log(x):(x-mid)/scale;
      for(let k=1;k<=order;k++)set(k+1,j,u**k);
    }
    if(trend==='movingAvg'&&j>=period-1)set(2,j,'=AVERAGE(A'+(j-period+2)+':A'+(j+1)+')');
  }
  if(fit)set(9,0,'=LINEST(B1:B'+n+',C1:'+col(order+1)+n+','+(fixed?'FALSE':'TRUE')+',TRUE)');
  if(errors==='stdErr'||errors==='stdDev')set(8,0,'=STDEV.S(A1:A'+n+')'+(errors==='stdErr'?'/SQRT('+n+')':''));
  sheet.evaluate();
  if(errors==='stdErr'||errors==='stdDev')result.deviation=get(8,0);
  if(!trend)return result;
  if(trend==='movingAvg'){
    result.points=points.slice(period-1).map(([x],j)=>[x,get(2,j+period-1)]).filter(p=>Number.isFinite(p[1]));
    return result;
  }
  const coeff=seq(order+1).map(j=>get(9+order-j,0));
  if(!fit||!coeff.every(Number.isFinite))return result;
  coeff[0]+=shift;
  result.rsq=get(9,2);
  const raw=coeff.slice();
  if(mid||scale!==1){
    raw.fill(0);
    for(let j=0;j<=order;j++){
      let choose=1;
      for(let k=0;k<=j;k++){
        raw[k]+=coeff[j]*choose*(-mid)**(j-k)/scale**j;
        choose=choose*(j-k)/(k+1);
      }
    }
  }
  result.coefficients=raw;
  result.predict=x=>{
    const u=logX?Math.log(x):(x-mid)/scale;
    let v=0;
    for(let k=order;k>=0;k--)v=v*u+coeff[k];
    return logY?Math.exp(v):v;
  };
  const start=first-(config.backward||0),end=last+(config.forward||0);
  const steps=trend==='linear'?1:96;
  result.points=seq(steps+1).map(j=>{
    const x=start+j/steps*(end-start);return [x,result.predict(x)];
  }).filter(p=>p.every(Number.isFinite));
  return result;
}
function trendCaption(config,result){
  const {trend,equation,r2}=config,c=result.coefficients;
  const digits=x=>String(+x.toPrecision(5));
  const pieces=[];
  if(c&&equation){
    const sign=n=>n<0?' − ':' + ';
    let text;
    if(trend==='exp')text=digits(Math.exp(c[0]))+' e^('+digits(c[1])+'x)';
    else if(trend==='power')text=digits(Math.exp(c[0]))+' x^'+digits(c[1]);
    else{
      text='';
      for(let j=c.length-1;j>=0;j--){
        if(c[j]===0)continue;
        const power=trend==='log'&&j?' ln(x)':j>1?'x^'+j:j?'x':'';
        text+=(text?sign(c[j]):c[j]<0?'−':'')+digits(Math.abs(c[j]))+power;
      }
    }
    pieces.push('y = '+(text||'0'));
  }
  if(r2&&Number.isFinite(result.rsq))pieces.push('R² = '+digits(result.rsq));
  return pieces.join('    ');
}
function chartErrorRange(text,index){
  const {i,range}=sourceArea(text,index);
  const [l,t,r,d]=range;
  if(l!==r&&t!==d||Math.max(r-l,d-t)>=4096)throw Error('Select one row or column with up to 4,096 error values.');
  const data=seq(Math.max(r-l,d-t)+1).map(j=>{
    const c=model.getCell(i,t+1+(l===r?j:0),l+1+(t===d?j:0));
    return c?.type===1?Math.abs(+c.text):0;
  });
  return {sheet:book.sheets[i],range,data};
}
function chartAnalysis(p,data,k,tab){
  const config=p.analysis?.[k];
  if(!config)return;
  const series=data.series[k];
  const result=trendFit(config,series.xData||data.xData,series.data);
  result.caption=trendCaption(config,result);
  if(!config.errors)return result;
  const side=(key,v,i)=>{
    if(config.direction!=='both'&&config.direction!==key)return 0;
    if(config.errors==='cust')return result[key]?.data[(series.indices||data.indices)[i]]||0;
    if(config.errors==='percentage')return Math.abs(v)*config.amount/100;
    if(config.errors==='stdDev')return (result.deviation||0)*config.amount;
    if(config.errors==='stdErr')return result.deviation||0;
    return config.amount;
  };
  if(config.errors==='cust')for(const key of ['plus','minus']){
    if(config.direction!=='both'&&config.direction!==key)continue;
    try{result[key]=chartErrorRange(config[key],book.sheets.indexOf(tab))}catch{}
  }
  result.errors=series.data.map((v,i)=>v==null?null:[v-side('minus',v,i),v+side('plus',v,i)]);
  result.caps=config.caps!==false;
  return result;
}

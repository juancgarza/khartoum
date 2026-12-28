"use strict";
function writeChartStatistics(ser,config,result,bar){
  if(!config)return;
  if(config.trend){
    const trend=chartTag(ser,'trendline');
    chartTag(trend,'trendlineType',config.trend);
    if(config.trend==='poly')chartTag(trend,'order',config.order);
    if(config.trend==='movingAvg')chartTag(trend,'period',config.period);
    else{
      if(config.forward)chartTag(trend,'forward',config.forward);
      if(config.backward)chartTag(trend,'backward',config.backward);
      if(config.intercept!=null)chartTag(trend,'intercept',config.intercept);
      chartTag(trend,'dispRSqr',Number(!!config.r2));
      chartTag(trend,'dispEq',Number(!!config.equation));
    }
  }
  if(config.errors){
    const errors=chartTag(ser,'errBars');
    chartTag(errors,'errDir',bar?'x':'y');
    chartTag(errors,'errBarType',config.direction);
    chartTag(errors,'errValType',config.errors);
    chartTag(errors,'noEndCap',+(config.caps===false));
    for(const key of ['plus','minus']){
      if(config.errors!=='cust'||config.direction!=='both'&&config.direction!==key)continue;
      const src=result?.[key];
      if(!src)throw Error('Fix the custom error range before exporting the chart.');
      chartCache(chartTag(errors,key),src.sheet,src.range,src.data,true);
    }
    if(config.amount!=null)chartTag(errors,'val',config.amount);
  }
}
function readChartStatistics(ser,bar,warnings){
  const val=(el,key)=>attr(child(el,key),'val');
  const trends=childrenNamed(ser,'trendline'),bars=childrenNamed(ser,'errBars');
  const trend=trends[0],errors=bars.find(el=>!val(el,'errDir')||val(el,'errDir')===(bar?'x':'y'));
  if(trends.length>1||bars.length>Number(!!errors))warnings?.add('extra trendlines or error bars');
  if(!trend&&!errors)return null;
  const out={trend:val(trend,'trendlineType'),errors:val(errors,'errValType')};
  if(out.trend==='poly')out.order=+val(trend,'order')||2;
  if(out.trend==='movingAvg')out.period=+val(trend,'period')||2;
  else if(out.trend){
    out.forward=+val(trend,'forward');out.backward=+val(trend,'backward');
    if(child(trend,'intercept'))out.intercept=+val(trend,'intercept');
    out.r2=flag(child(trend,'dispRSqr'),'val');out.equation=flag(child(trend,'dispEq'),'val');
  }
  if(out.errors){
    out.direction=val(errors,'errBarType')||'both';
    out.caps=!flag(child(errors,'noEndCap'),'val');
    if(out.errors==='cust'){
      for(const key of ['plus','minus']){
        const text=firstTag(child(errors,key),'f')?.textContent;
        if(text&&!text.includes('['))out[key]=text;
      }
    }else if(out.errors!=='stdErr')out.amount=+(val(errors,'val')||1);
  }
  try{
    validateChartStatistics({kind:'line',analysis:[out]});
    return out;
  }catch{warnings?.add('unsupported chart analysis options');return null}
}

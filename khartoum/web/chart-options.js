"use strict";
function plotOptions(original,update){
  const panel=element('details','chart-options'),title=element('summary','','Series and axes');
  const list=element('div','chart-series'),axes=element('div','chart-titles');
  const titles=['Horizontal','Vertical','Secondary'].map((k,i)=>{
    const key=['xTitle','yTitle','secondaryTitle'][i];
    const field=textInput(k+' axis title',original[key]||'');field.maxLength=160;
    const row=labelled(k+' axis',[field]);axes.append(row);
    return {row,field,key};
  });
  let palette=original.palette;
  const colors=original.seriesColors?.slice()||[],settings=original.combo?.slice()||[];
  const reset=action('Reset colors',()=>{colors.length=0;signature='';update()});
  let signature='',kind;
  panel.append(title,list,axes,reset);
  function read(p){
    const count=chartShape(p).series;
    if(palette!==p.palette){colors.length=0;palette=p.palette}
    delete p.combo;delete p.seriesColors;
    if(p.kind==='combo'&&count>1&&count<=16){
      const config=comboSeries({...p,combo:settings},count);
      p.combo=config;
    }
    if(colors.some(Boolean))p.seriesColors=colors.slice(0,count);
    const axis=!isRoundPlot(p.kind)&&!treePlot(p)&&p.kind!=='funnel'&&chartKind(p.kind).family!=='radar';
    for(const {row,field,key} of titles){
      row.hidden=!axis||key==='secondaryTitle'&&!p.combo?.some(c=>c.secondary);
      delete p[key];if(!row.hidden&&field.value.trim())p[key]=field.value.trim();
    }
  }
  function show(p,data){
    panel.hidden=isRoundPlot(p.kind)||treePlot(p);
    list.hidden=reset.hidden=surfacePlot(p);
    if(kind!==p.kind&&p.kind==='combo')panel.open=true;
    kind=p.kind;
    const key=JSON.stringify([p.kind,palette,...data.series.map(s=>s.name)]);
    if(key===signature)return;
    signature=key;list.replaceChildren();
    const combo=p.kind==='combo',config=comboSeries(p,data.series.length);
    title.textContent=combo?'Combination and axes':'Series and axes';
    for(const [j,series] of data.series.entries()){
      const color=textInput('Series '+(j+1)+' color',series.color,'color');
      color.oninput=()=>{colors[j]=color.value};
      const row=group(color,element('strong','',series.name));
      if(combo){
        const type=selectInput('Series '+(j+1)+' chart type',comboKinds,config[j].kind);
        const right=checkBox('Secondary axis',config[j].secondary);
        right.el.setAttribute('aria-label','Series '+(j+1)+' secondary axis');
        type.oninput=right.el.oninput=()=>settings[j]={kind:type.value,secondary:right.el.checked};
        row.append(type,right.row);
      }
      list.append(row);
    }
  }
  return {panel,read,show,drop(i){colors.splice(i,1);signature=''}};
}

function plotAnalysisOptions(original,update){
  const box=element('details','chart-options chart-analysis');
  const series=selectInput('Analysis series',[]),trend=selectInput('Trendline',trendTypes);
  const order=selectInput('Polynomial order',seq(5).map(j=>j+2),2);
  const period=textInput('Moving average period','2','number');
  const equation=checkBox('Show equation'),r2=checkBox('Show R²');
  const forward=textInput('Forward','0','number'),back=textInput('Backward','0','number');
  const intercept=textInput('Fixed intercept','','number');
  const errors=selectInput('Error bars',errorBarTypes);
  const direction=selectInput('Direction',[['both','Both'],['plus','Plus'],['minus','Minus']]);
  const amount=textInput('Amount','1','number'),caps=checkBox('End caps',true);
  const plus=textInput('Positive errors'),minus=textInput('Negative errors');
  for(const input of [amount,forward,back,intercept])input.step='any';
  const count=labelled('Period',[period]),power=labelled('Order',[order]);
  const fit=group(labelled('Forward',[forward]),labelled('Backward',[back]),labelled('Intercept',[intercept]));
  const label=group(equation.row,r2.row);
  const side=labelled('Direction',[direction]),size=labelled('Amount',[amount]);
  const ranges=group(labelled('Positive errors',[plus]),labelled('Negative errors',[minus]));
  box.append(element('summary','','Trendlines and error bars'),group(labelled('Series',[series]),labelled('Trendline',[trend]),power,count),
    fit,label,group(labelled('Error bars',[errors]),side,size,caps.row),ranges);
  const entries=structuredClone(original.analysis||[]);
  let names='';
  function display(){
    count.hidden=trend.value!=='movingAvg';power.hidden=trend.value!=='poly';
    label.hidden=fit.hidden=!trend.value||!count.hidden;
    intercept.parentNode.hidden=!['linear','poly','exp'].includes(trend.value);
    side.hidden=caps.row.hidden=!errors.value;ranges.hidden=errors.value!=='cust';
    plus.parentNode.hidden=direction.value==='minus';minus.parentNode.hidden=direction.value==='plus';
    size.hidden=!errors.value||errors.value==='stdErr'||errors.value==='cust';
  }
  function load(){
    const e=entries[+series.value]||{};
    trend.value=e.trend||'';order.value=e.order||2;period.value=e.period||2;
    forward.value=e.forward||0;back.value=e.backward||0;intercept.value=e.intercept??'';
    equation.el.checked=!!e.equation;r2.el.checked=!!e.r2;
    errors.value=e.errors||'';direction.value=e.direction||'both';amount.value=e.amount??1;caps.el.checked=e.caps!==false;
    plus.value=e.plus||'';minus.value=e.minus||'';
    display();
  }
  box.oninput=e=>{
    if(e.target===series){load();return}
    if(e.target===errors)amount.value=errors.value==='percentage'?5:1;
    display();
    const o={trend:trend.value,errors:errors.value};
    if(!power.hidden)o.order=+order.value;
    if(!count.hidden)o.period=+period.value;
    if(!fit.hidden){
      Object.assign(o,{forward:+forward.value,backward:+back.value,equation:equation.el.checked,r2:r2.el.checked});
      if(!intercept.parentNode.hidden&&intercept.value!=='')o.intercept=+intercept.value;
    }
    if(o.errors){
      Object.assign(o,{direction:direction.value,caps:caps.el.checked});
      if(!size.hidden)o.amount=+amount.value;
      if(o.errors==='cust')for(const [key,field] of [['plus',plus],['minus',minus]])
        if(!field.parentNode.hidden)o[key]=field.value.trim().replace(/^=/,'');
    }
    entries[+series.value]=o.trend||o.errors?o:null;
  };
  function read(p){
    const count=chartShape(p).series;
    const selection=entries.slice(0,p.kind==='bubble'?count/2:count);
    delete p.analysis;
    box.hidden=!allowsStatistics(p);
    if(!box.hidden&&selection.some(Boolean))p.analysis=selection;
    for(const [i,entry] of (p.analysis||[]).entries()){
      if(entry?.errors==='cust')for(const k of ['plus','minus'])if(entry[k]){
        const r=chartErrorRange(entry[k],book.index);
        if(r.data.length!==(p.pairs?vectorLength(p.pairs[i].range):chartShape(p).points))throw Error('The custom error range needs one value per chart point.');
      }
    }
  }
  function show(p,data){
    const key=JSON.stringify(data.series.map(s=>s.name));
    if(names!==key){
      names=key;const j=series.selectedIndex;
      series.replaceChildren();
      for(const [i,s] of data.series.entries())series.add(new Option(s.name,i));
      series.selectedIndex=Math.max(0,Math.min(j,data.series.length-1));load();
    }
    for(const [j,g] of data.series.entries())if(p.analysis?.[j]?.trend&&!g.analysis?.points?.length){
      if(!data.categories.length)continue;
      throw Error('Cannot fit '+g.name+'. Check the number of points and use positive values for logarithms.');
    }
  }
  return {box,read,show,drop(i){entries.splice(i,1);names=''}};
}

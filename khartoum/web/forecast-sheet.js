"use strict";
// Source cells remain ordinary references. Each distinct timestamp gets
// one row, including when its readings were scattered across the source.
const forecastRollups=['AVERAGE','COUNT','COUNTA','MAX','MEDIAN','MIN','SUM'];
function forecastColumn(text){
  const {i,range}=sourceArea(text),[l,t,r,d]=range;
  if(l!==r)throw Error('Use one column for each source range.');
  safeArea(...range);
  const tab=book.sheets[i],prefix=quoteSheet(tab.name)+'!';
  const first=model.getCell(i,t+1,l+1);
  const start=t+Number(first?.type===2&&!Number.isFinite(+first.text));
  const label=start>0?model.getCell(i,start,l+1):null;
  return {i,x:l,start,end:d,length:d-start+1,label:label?.type===2?label.text:'',
    cell:j=>model.getCell(i,start+1+j,l+1),
    address:j=>prefix+absolute(l,start+j),
    format:tab.styles[ref(l,start)]||{}};
}
function forecastCadence(times,style){
  const dates=times.map(v=>v>=0&&(book.date1904||v>=1)?worksheetCalendar(v):null);
  const minGap=times.slice(1).reduce((step,x,i)=>Math.min(step,x-times[i]),Infinity);
  const months=Math.round(minGap/30.4375);
  const calendar=months>0&&dates.every(d=>d&&d.H===0&&d.M===0&&d.S===0);
  let end=false,monthly=false;
  if(calendar){
    end=dates.every(d=>new Date(Date.UTC(d.y,d.m,0)).getUTCDate()===d.d);
    monthly=(end||dates.every(d=>d.d===dates[0].d))&&
      dates.every(d=>((d.y-dates[0].y)*12+d.m-dates[0].m)%months===0);
  }
  const dated=monthly||style.format==='date'||style.format==='datetime'||style.numFmt&&Codec.SSF.is_date(style.numFmt);
  const format=monthly?{numFmt:months===12?'yyyy':'mmm yyyy'}:dated?{numFmt:minGap<1?'mmm d hh:mm':'mmm d, yy'}:{};
  const label=monthly?({1:'Monthly',3:'Quarterly',6:'Half-yearly',12:'Annual'}[months]||'Every '+months+' months'):
    dated&&minGap===7?'Weekly':dated&&minGap===1?'Daily':'Step '+Number(minGap.toPrecision(6));
  return {label,format,dated,next:(anchor,k)=>monthly?
    '='+ (end?'EOMONTH':'EDATE')+'('+anchor+','+(months*k)+')':
    '='+anchor+'+'+k+'*$H$14'};
}
function forecastRows(x,y,aggregation,fill){
  if(x.length!==y.length)throw Error('Timeline and values need the same number of entries.');
  const groups=new Map();
  for(let j=0;j<x.length;j++){
    const a=x.cell(j),b=y.cell(j);
    if(!a&&!b)continue;
    if(a?.type!==1)throw Error('Enter a date or number in '+x.address(j).replaceAll('$','')+'.');
    if(b?.type===16||b&&b.type!==1&&b.text!==''&&aggregation!==3)
      throw Error('Check the value in '+y.address(j).replaceAll('$','')+'.');
    const time=+a.text;
    if(!groups.has(time))groups.set(time,{time,x:x.address(j),refs:[],observed:false});
    const slot=groups.get(time);
    slot.refs.push(y.address(j));
    if(b?.type===1||b?.text&&aggregation===3)slot.observed=true;
  }
  const rows=[...groups.values()].sort((a,b)=>a.time-b.time);
  if(rows.length<2)throw Error('Select at least two distinct times.');
  if(fill&&(!rows[0].observed||!rows.at(-1).observed))
    throw Error('Start and end with an observation, or choose zero for missing values.');
  const fn=forecastRollups[aggregation-1];
  for(const row of rows){
    const args=row.refs.join(',');
    if(row.refs.length>255||args.length>3900)throw Error('Summarize duplicate entries before forecasting this series.');
    const value=row.refs.length>1||aggregation===2||aggregation===3?fn+'('+args+')':args;
    row.formula=aggregation===2||aggregation===3?'='+value:'=IF(COUNT('+args+'),'+value+','+(fill?'""':'0')+')';
  }
  return rows;
}

function makeForecast(settings){
  const {timeline,observations,periods,holdout,cycle,confidence,fill,aggregation,stats,kind}=settings;
  if(!Number.isInteger(periods)||periods<1||periods>4094)throw Error('Forecast at least one period.');
  if(!Number.isInteger(cycle)||cycle<0||cycle>8760)throw Error('Choose a whole cycle length from 2 to 8,760.');
  if(confidence!==null&&!(confidence>0&&confidence<1))throw Error('Confidence must be greater than 0% and less than 100%.');
  const dates=forecastColumn(timeline),values=forecastColumn(observations);
  if(dates.i===values.i&&dates.x===values.x&&dates.start===values.start)throw Error('Choose different timeline and value columns.');
  const groups=forecastRows(dates,values,aggregation,fill),n=groups.length;
  if(!Number.isInteger(holdout)||holdout<0||holdout>n-2)throw Error('Keep at least two observations for the model.');
  if(n+periods>4096)throw Error('The chart can show 4,096 historical and future points combined.');
  const count=n-holdout;
  if(fill&&!groups[count-1].observed)throw Error('Start the forecast immediately after an observed value.');
  if(cycle>=2&&count*7<10*(cycle+1))throw Error('Use a shorter cycle or more historical observations.');
  const cadence=forecastCadence(groups.map(g=>g.time),dates.format);
  const bounds=confidence!==null,header=14,first=header+2,cut=first+count-1,last=first+n-1,end=last+periods;
  const label=(values.label||'Values').trim().slice(0,40),sheetName=uniqueName('Forecast');
  const dest=sheet(sheetName),inks={ink:'#271e25',wine:'#5a1729',red:'#b61435',paper:'#fffaf7',blush:'#fbe8ed',pink:'#fad7e0',white:'#ffffff'};
  const {ink,wine,red,paper,blush,pink,white}=inks;
  Object.assign(dest,{widths:{0:136,1:124,2:128,3:126,4:126,5:14,6:164,7:120},heights:{0:43,12:26,13:38,14:32},
    merges:[],notes:{},hideGrid:true,freezeRows:1,print:{orientation:'landscape',fit:'width',grid:false}});
  const body={color:ink,bg:paper,size:12},dark={...body,color:white,bg:ink,bold:true,align:'left'};
  const numericStyle=values.format.numFmt||values.format.format&&values.format.format!=='general'?
    {format:values.format.format,numFmt:values.format.numFmt,decimals:values.format.decimals}:{format:'number',decimals:2};
  function cell(x,y,value,style={},to=x){
    put(dest,x,y,String(value));
    if(to>x)dest.merges.push([x,y,to,y]);
    for(let i=x;i<=to;i++)dest.styles[ref(i,y)]={...style};
  }
  const span='$B$'+first+':$B$'+cut+',$A$'+first+':$A$'+cut;
  const controls=',$H$2,'+fill+',1';
  const stat=i=>'=FORECAST.ETS.STAT('+span+','+i+controls+')';
  const range='A'+(cut+1)+':A'+end;
  const point='=FORECAST.ETS('+range+','+span+controls+')';
  cell(0,0,'Forecast',{...dark,bg:red,size:22},1);
  cell(2,0,'  '+label+'   /   '+cadence.label,{...dark,size:14},4);
  cell(6,0,'Model settings',{...dark,bg:wine,size:15},7);
  for(let j=1;j<12;j++)dest.heights[j]=26;
  function setting(row,key,value,style={},edit=false){
    cell(6,row-1,key,{...body,bg:edit?blush:paper});
    cell(7,row-1,value,{...body,align:'right',bold:true,bg:edit?pink:paper,color:edit?red:wine,...style});
  }
  setting(2,'Seasonality',cycle,{},true);
  setting(3,'Confidence',bounds?confidence:'Off',bounds?{format:'percent'}:{},bounds);
  setting(4,'Cycle length','=IF(H2=1,FORECAST.ETS.SEASONALITY('+span+','+fill+',1),H2)');
  setting(5,'Training points',count);
  dest.notes.H2='Enter 1 to detect a cycle, 0 for trend only, or a whole number from 2 to 8,760.';
  if(bounds)dest.notes.H3='Enter a percentage, such as 90%, to change the confidence bounds.';
  dest.validations=[{range:[7,1,7,1],kind:'whole',op:'between',first:0,second:8760,allowBlank:false}];
  if(bounds)dest.validations.push({range:[7,2,7,2],kind:'number',op:'between',first:0.000001,second:0.999999,allowBlank:false});
  cell(6,5,stats?'Forecast statistics':'Source',{...dark,bg:wine},7);
  if(stats){
    const labels=['Alpha · level','Beta · trend','Gamma · season','MASE','SMAPE','Mean absolute error','RMSE'];
    const help=['Level smoothing','Trend smoothing','Seasonal smoothing','Mean absolute scaled error',
      'Symmetric mean absolute percentage error','Mean absolute error','Root mean square error'];
    labels.forEach((key,i)=>{
      setting(i+7,key,stat(i+1),i===4?{format:'percent',decimals:2}:i>4?numericStyle:{numFmt:'0.0000'});
      dest.notes['G'+(i+7)]=help[i];
    });
  }else{
    setting(7,'Worksheet','='+excelString(book.sheets[values.i].name));
    setting(8,'Time values',n);
    setting(9,'Duplicate rows',dates.length-n);
    setting(10,'Combine using',forecastRollups[aggregation-1]);
    setting(11,'Fill gaps',fill?'Average':'Zero');
    setting(12,'Test periods',holdout);
    setting(13,'Future periods',periods);
  }
  setting(14,'Timeline step',stat(8),{numFmt:'0.00'});
  const bar={...dark,size:11,bg:wine,align:'center'};
  const big={...body,...numericStyle,size:18,bold:true,align:'center'};
  cell(0,12,'LATEST',bar);
  cell(0,13,'=B'+last,big);
  cell(1,12,'NEXT PERIOD',{...bar,bg:red},2);
  cell(1,13,'=C'+(last+1),{...big,color:red,bg:blush},2);
  cell(3,12,holdout?'TEST MAE':'IN '+periods+' PERIOD'+(periods===1?'':'S'),bar,4);
  cell(3,13,holdout?'=AVERAGE(ABS(C'+(cut+1)+':C'+last+'-B'+(cut+1)+':B'+last+'))':'=C'+end,big,4);
  const headers=[cadence.dated?'Date':'Time','Actual','Forecast',...(bounds?['Lower','Upper']:[])];
  headers.forEach((title,i)=>cell(i,header,title,{...dark,bg:i===2?red:ink,align:i?'right':'left'}));
  for(let j=0;j<n+periods;j++){
    const row=first+j,lastTraining=row===cut;
    const bg=lastTraining?pink:j>=n?blush:j%2?paper:white;
    const base={...body,bg,align:'right'},number={...base,...numericStyle};
    cell(0,row-1,j<n?'='+groups[j].x:cadence.next('$A$'+last,j-n+1),{...base,...cadence.format,align:'left'});
    cell(1,row-1,j<n?groups[j].formula:'',{...number,bold:true});
    cell(2,row-1,lastTraining&&kind==='line'?'=B'+row:row===cut+1?point:'',{...number,color:red,bold:true});
    if(bounds){
      const forecasts='C'+(cut+1)+':C'+end;
      cell(3,row-1,lastTraining&&kind==='line'?'=B'+row:row===cut+1?
        '='+forecasts+'-FORECAST.ETS.CONFINT('+range+','+span+',$H$3'+controls+')':'',{...number,color:wine});
      cell(4,row-1,lastTraining&&kind==='line'?'=B'+row:row===cut+1?
        '=2*'+forecasts+'-D'+(cut+1)+':D'+end:'',{...number,color:wine});
    }
  }
  cell(6,header,holdout?'Test and forecast':'Upcoming periods',{...dark,bg:red},7);
  for(let row=cut+1;row<=end;row++){
    const index=header+row-cut;
    const base={...body,bg:index%2?paper:white};
    cell(6,index,'=A'+row,{...base,...cadence.format,align:'left'});
    cell(7,index,'=C'+row,{...base,...numericStyle,color:row>last?red:wine,bold:true});
  }
  dest.plots=[{...defaultPlot,x:0,y:1,width:630,height:275,kind,palette:'Forecast',title:'',
    l:0,t:header,r:bounds&&kind==='line'?4:2,d:end-1}];
  return {dest,cut,last,end,n,periods,holdout,cadence,label,numericStyle,bounds};
}

// Evaluate the exact destination sheet in isolation, including its
// spill formulas. Creating it commits a single, undoable workbook edit.
function previewForecast(draft){
  const {dest,cut,end}=draft,i=model.tabs.length,test=previewModel();
  test.tabs[i]=dest.name;
  test.styles[i]=dest.styles;
  dest.rows.forEach((row,y)=>row.forEach((v,x)=>{if(v)test.setUserInput(i,y+1,x+1,v)}));
  test.evaluate();
  const get=(x,row)=>test.getCell(i,row,x+1);
  for(const [x,row] of [[2,cut+1],[2,end],[7,4],...(draft.bounds?[[3,cut+1],[4,end]]:[])]){
    const item=get(x,row);
    if(item?.type!==1)throw Error((item?.text||'No forecast')+' · Check the time intervals, numeric observations and missing entries. Up to 30% may be missing.');
  }
  const plot=dest.plots[0],data=plotData(dest,plot,true,null,test,i);
  const display=(x,row)=>renderedValue(get(x,row).text,+get(x,row).text,dest.styles[ref(x,row-1)]);
  return {plot,data,next:display(2,draft.last+1),until:display(0,end),detected:+get(7,4).text,
    result:display(3,14)};
}

function forecastPanel(){
  const table=tableAt(),area=table?tableBody(table):analysisArea();
  let [l,t,r,d]=area;
  if(l===r&&r+1<maxCols)r++;
  const timeline=textInput('Timeline range',selectionAddress([l,t,l,d]));
  const obs=textInput('Values range',selectionAddress([r,t,r,d]));
  function whole(label,val,min,max){
    const el=textInput(label,val,'number');el.min=min;el.max=max;el.step='1';return el;
  }
  const periods=whole('Future periods','6',1,4094),holdout=whole('Test periods','0',0,4094);
  const confidence=textInput('Confidence percent','95','number');
  confidence.min='0.01';confidence.max='99.99';confidence.step='any';
  const levels=selectInput('Seasonality',[[1,'Detect automatically'],[0,'Trend only'],[-1,'Set cycle length']],1);
  const period=whole('Cycle length','12',2,8760),manual=labelled('Cycle length',[period]);
  const kind=selectInput('Chart type',[['line','Line'],['column','Column']],'line');
  const aggregate=selectInput('Combine duplicates',forecastRollups.map((op,j)=>[j+1,op]),1);
  const fill=selectInput('Missing values',[[1,'Average of neighbors'],[0,'Zero']],1);
  const bounds=checkBox('Confidence interval',true),stats=checkBox('Show statistics',true);
  const preview=element('div','forecast-chart'),summary=element('div','forecast-summary');
  const options=element('details','forecast-details');
  let valid=null,timer;
  const p=panel('Forecast sheet','Create sheet',()=>{
    clearTimeout(timer);
    if(!valid)refresh();
    if(!valid)return false;
    const {dest,cut}=valid;
    add(dest);select(0,0);
    notice('Forecast from C'+(cut+1)+' · Edit H2 for seasonality'+(valid.bounds?' and H3 for confidence.':'.'));
  });
  p.dialog.classList.add('forecast-panel');
  p.dialog.addEventListener('close',()=>clearTimeout(timer));
  summary.setAttribute('aria-live','polite');
  function refresh(){
    clearTimeout(timer);
    manual.hidden=levels.value!=='-1';period.disabled=manual.hidden;
    confidence.disabled=!bounds.el.checked;
    valid=null;p.ok.disabled=true;p.message.textContent='';
    summary.replaceChildren();preview.replaceChildren();
    try{
      if(!manual.hidden&&period.valueAsNumber<2)throw Error('Choose a cycle length of at least 2.');
      const draft=makeForecast({timeline:timeline.value,observations:obs.value,
        periods:periods.valueAsNumber,holdout:holdout.valueAsNumber,kind:kind.value,
        cycle:manual.hidden?+levels.value:period.valueAsNumber,
        confidence:bounds.el.checked?confidence.valueAsNumber/100:null,
        aggregation:+aggregate.value,fill:+fill.value,stats:stats.el.checked});
      const result=previewForecast(draft);
      preview.append(plotSVG(result.plot,result.data,Math.min(568,Math.max(300,innerWidth-62)),210));
      const card=(label,value)=>{
        const box=element('div');box.append(element('small','',label),element('b','',value));summary.append(box);
      };
      card('Next period',result.next);
      card(draft.holdout?'Test MAE':'Through '+result.until,result.result);
      card('Cycle length',result.detected||'No cycle');
      valid=draft;p.ok.disabled=false;
    }catch(error){p.message.textContent=error.message}
  }
  options.append(element('summary','','More options'),
    group(labelled('Missing values',[fill]),labelled('Combine duplicates',[aggregate])),
    group(labelled('Test periods',[holdout]),stats.row),
    element('small','','Reserve the last observations to compare forecasts with known values. Test MAE is their mean absolute error.'));
  p.content.append(preview,summary,group(labelled('Timeline',[timeline]),labelled('Values',[obs])),
    group(labelled('Future periods',[periods]),labelled('Chart type',[kind])),
    group(labelled('Seasonality',[levels]),manual),
    group(bounds.row,confidence,element('span','','%')),options);
  p.content.addEventListener('input',()=>{
    clearTimeout(timer);p.ok.disabled=true;valid=null;timer=setTimeout(refresh,120);
  });
  p.content.addEventListener('change',refresh);
  refresh();p.open(periods);
}

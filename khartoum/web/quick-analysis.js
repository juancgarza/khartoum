"use strict";
// The selection describes the source. A draft can be discarded without
// touching the worksheet, history or manual calculation state.
function quickSelection(){
  if(groupedSheets().length)throw Error('Ungroup worksheets to run Quick Analysis.');
  if(activeBand()||activeAreas()||current().chartSheet)throw Error('Select one rectangular block of cells.');
  const chosen=rect(),single=chosen[0]===chosen[2]&&chosen[1]===chosen[3];
  const range=single?regionAround():chosen,[l,t,r,d]=range;
  safeArea(...range);
  const cell=(x,y)=>model.getCell(book.index,y+1,x+1);
  let header=false,labels=false,numeric=false,filled=false,hidden=false;
  let firstNumber=false,firstColumnNumber=false;
  for(let y=t;y<=d;y++){
    if(gridState.y.hidden(y))hidden=true;
    for(let x=l;x<=r;x++){
      const value=cell(x,y);
      if(!value)continue;
      filled=true;
      if(value.type===1){
        numeric=true;
        if(y===t)firstNumber=true;
        if(x===l&&y>t)firstColumnNumber=true;
      }
      if(y===t&&value.type===2)header=true;
      if(x===l&&(t===d||y>t)&&value.type===2)labels=true;
    }
  }
  if(!filled||l===r&&t===d)throw Error('Select two or more cells with data.');
  // A title at the top of a label column alone need not mean there is a
  // header row. Numeric data in the rest of that row should stay included.
  const table=tableAt(l,t);
  const whole=table?.range.every((v,i)=>v===range[i]);
  header=t<d&&(whole?table.header!==false:header&&!firstNumber);
  labels=r>l&&labels&&!firstColumnNumber;
  const end=whole&&table.totals?d-1:d;
  return {range,end,cell,table:whole?table:null,numeric,hidden,header,labels};
}
function quickBody(source,header,labels){
  const [l,t,r]=source.range;
  const data=[l+Number(labels),t+Number(header),r,source.end];
  safeArea(...data);
  return {...source,data,header,labels};
}
function quickRule({data},type){
  const format=(bg,color)=>({fill:{color:bg},font:{color,b:true}});
  const styles={
    DataBar:{min:'AutoMin',max:'AutoMax',minLength:0,maxLength:96,axis:'automatic',
      positive_color:'#109f86',negative_color:'#ea3e5d',is_gradient:true,show_value:true},
    ColorScale:{thresholds:[{cfvo:'Min',color:'#fa9a9b'},{cfvo:{Percentile:50},color:'#ffe5ac'},{cfvo:'Max',color:'#72d7b2'}]},
    IconSet:{family:'3Arrows',thresholds:[0,33,67].map(Percent=>({cfvo:{Percent},is_strict:false})),show_value:true},
    AboveAverage:{format:format('#b0ecd5','#065740')},
    Top10:{rank:10,percent:true,format:format('#ffdc96','#68410a')},
    DuplicateValues:{format:format('#ffc7ce','#891429')}
  };
  return {range:data,rule:{type,...styles[type]}};
}
function quickChartDraft({range:[l,t,r],end,labels,header,data},kind){
  const horizontal=data[1]===end&&data[0]!==r;
  const p=proposeChart([l,t,r,end],kind);
  p.byRow=horizontal||r-l>15&&end-t<=15;
  p.category=p.byRow?header:labels;
  p.header=p.byRow?labels:header;
  const series=chartShape(p).series;
  p.legend=series>1||isRoundPlot(kind);
  if(kind==='pie'&&series>1)p.fields=p.category?[0,1]:[0];
  validatePlot(p);
  const output=plotData(current(),p);
  if(!output.series.some(g=>g.data.some(n=>n!==null)))throw Error('Choose a range with visible numbers.');
  return {p,output};
}
// Both totals and sparklines can run down the columns or across the rows.
// Validate the entire output even when only a few of the results are shown.
function quickDestination([l,t,r,d],below){
  const range=below?[l,d+1,r,d+1]:[r+1,t,r+1,d];
  safeArea(...range,4096);
  const s=current();
  for(let y=range[1];y<=range[3];y++)for(let x=range[0];x<=range[2];x++){
    const id=ref(x,y);
    if(raw(x,y)!==''||model.getCell(book.index,y+1,x+1)||sparkAt(x,y)||mergeAt(x,y)||
      s.notes?.[id]||s.threads?.[id]||s.links?.[id]||s.pictures?.[id]||tableAt(x,y)||pivotAt(x,y)||whatIfAt(x,y))
      throw Error('Make room at '+id+' or change the output direction.');
    requireWritable(s,x,y);
  }
  return range;
}
function quickTotals({data},kind,below,visible){
  const [l,t,r,d]=data,range=quickDestination(data,below);
  const count=below?r-l+1:d-t+1;
  const aggregate=(op,address)=>visible?'SUBTOTAL('+({SUM:109,AVERAGE:101,COUNTA:103}[op])+','+address+')':op+'('+address+')';
  const full=absolute(l,t)+':'+absolute(r,d);
  const entries=seq(count).map(j=>{
    const x=below?l+j:r+1,y=below?d+1:t+j;
    const area=below?[x,t,x,d]:[l,y,r,y];
    const part=selectionAddress(area);
    const op=['share','running'].includes(kind)?'SUM':kind;
    const addr=kind==='running'?absolute(l,t)+':'+ref(area[2],area[3]):part;
    const formula=aggregate(op,addr)+(kind==='share'?'/'+aggregate('SUM',full):'');
    const st=sheetCellStyle(current(),area[0],area[1]);
    const code=kind==='share'?'0.0%':kind==='COUNTA'?'#,##0':typeAsText(area[0],area[1])?'':decimalFormat(st);
    return {i:book.index,x,y,formula,code};
  });
  return {range,entries};
}
function quickWriteTotals({range,entries}){
  change(()=>{
    for(const {x,y,formula,code} of entries){
      const style=editCellStyle(current(),x,y);
      if(code||typeAsText(x,y))Object.assign(style,{numFmt:code,format:code?'custom':'general',decimals:null});
      style.bold=true;
      set(x,y,'='+formula);
    }
  });
  selectRect(range,true);
}
function quickSpark({data},kind,below){
  const range=quickDestination(data,below);
  const series=sparkSeries(selectionAddress(data),selectionAddress(range),below);
  const g=sparkGroup({kind,series,weight:1.6,negative:true,last:kind==='line',displayXAxis:true});
  checkSparkGroup(g,current().name);
  return {g,range};
}
function quickPivot(source,row,metric,op){
  if(!source.header)throw Error('Select a header row for the PivotTable.');
  const origin={sheet:current().name,range:source.range,table:source.table?.name};
  const {headings}=pivotSource({source:origin});
  const spec={name:nextPivotName(),source:origin,rowFields:[headings[row]],colFields:[],
    values:[pivotValue(headings[metric],op)],totals:true,pages:[],subtotals:true,expand:false};
  return buildPivotLayout(spec);
}

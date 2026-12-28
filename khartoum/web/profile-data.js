'use strict';
// The query editor, standalone worksheet command and headless tools use the
// same typed snapshot. An engine result has counts and source row numbers.
// The caller chooses which labels, if any, to display beside those counts.
function profileType(info){
  const labels=[['numbers','Number'],['dates','Date'],['times','Time'],['texts','Text'],['booleans','Logical']];
  const found=labels.filter(([key])=>info[key]);
  return found.length>1?'Mixed':found[0]?.[1]||'—';
}
function profileColumns(frame,ignoreCase=false){
  transformShape(frame);
  const {memory,blood_alloc,blood_free,profile_data:calculate_workbook}=engine;
  const data=JSON.stringify({frame,ignore_case:ignoreCase});
  if(new TextEncoder().encode(data).length>32*1024*1024)throw Error('Use less than 32 MiB of data for one profile.');
  return JSON.parse(runBloodWorkbook({memory,blood_alloc,blood_free,calculate_workbook},data,0));
}
function profileQuerySource(frame,title,selected,onRow){
  const {cols,rows}=transformShape(frame);
  return {title,i:null,columns:frame.columns,available:rows,capacity:rows,
    selected:Math.max(0,frame.columns.indexOf(selected)),onRow,
    read:count=>({frame:count>=rows?frame:{columns:frame.columns,cells:frame.cells.slice(0,cols*count)}})};
}
// Work in original coordinates. Hidden and filtered rows stay out of
// both the statistics and the row numbers offered for navigation.
function profileSheetSource(i,range,{header=true,table,selected,calc=model}={}){
  const s=book.sheets[i];
  if(!s||s.hidden||s.chartSheet)throw Error('Choose a visible worksheet.');
  const [l,t,r,d]=table?tableBody(table):range;
  const first=table?t:t+Number(header);
  if(r-l+1>256)throw Error('Select up to 256 columns to profile.');
  const excludedX=new Set(hiddenAxis(s,'x')),excludedY=new Set(hiddenGridRows(s,i));
  const xs=seq(r-l+1).map(j=>l+j).filter(x=>!excludedX.has(x));
  if(!xs.length)throw Error('Select at least one visible column.');
  let available=Math.max(0,d-first+1);
  for(const y of excludedY)if(y>=first&&y<=d)available--;
  const capacity=Math.min(50000,Math.floor(blockLimit/xs.length)-1);
  function check(x,y){
    if(concealedCell(s,x,y)||!selectableCell(s,x,y))throw Error('Choose a range without concealed or restricted cells.');
  }
  const columns=transformColumns(xs.map(x=>{
    if(table){
      if(table.header!==false){
        const y=table.range[1];check(x,y);
        if(excludedY.has(y))return col(x);
      }
      return table.columns[x-l].name;
    }
    if(!header||excludedY.has(t))return col(x);
    check(x,t);
    return calc.getCell(i,t+1,x+1)?.text||col(x);
  }));
  const title=table?.name||sheetPrefix(s.name)+selectionAddress(range);
  function read(count){
    if(!Number.isSafeInteger(count)||count<0||count>capacity)throw Error('Choose fewer rows or columns.');
    const rows=[],cells=[];
    let chars=0;
    for(let y=first;y<=d&&rows.length<count;y++){
      if(excludedY.has(y))continue;
      rows.push(y);
      for(const x of xs){
        check(x,y);
        const v=transformCell(book,calc,i,x,y);
        chars+=v.length;
        if(chars>transformDataLimit)throw Error('Use fewer rows or columns to keep the data under 16 MiB.');
        cells.push(v);
      }
    }
    return {frame:{columns,cells},rows};
  }
  return {title,i,range:range.slice(),columns,available,capacity,read,xs,selected:Math.max(0,xs.indexOf(selected)),header,table,
    hidden:Math.max(0,d-first+1-available),hiddenCols:r-l+1-xs.length};
}
function profileRangeSelection(header=true){
  requireRectangle();
  const s=current();
  if(s.chartSheet)throw Error('Select a table or a range with data.');
  const single=a.x===b.x&&a.y===b.y;
  const candidate=tableAt();
  let range=single?candidate?.range||regionAround():rect();
  const table=candidate&&(single||candidate.range.every((p,i)=>p===range[i]))?candidate:null;
  if(activeBand()){
    const bounds=usedCellRange();
    range=[range[0],range[1],Math.min(bounds[2],range[2]),Math.min(bounds[3],range[3])];
    if(range[2]<range[0]||range[3]<range[1])throw Error('Choose a column or row with data.');
  }
  return {...profileSheetSource(book.index,range,{table,header:header&&range[1]<range[3],selected:a.x}),
    toggleHeader:!table&&range[1]<range[3]};
}
function profileSummaryTable(title,frame,report,options){
  const {rows}=transformShape(frame);
  const scalar=raw=>!raw?null:raw[0]==='n'?+raw.slice(1):transformText(raw);
  const columns=['Column','Type','Rows','Valid','Error','Empty','Distinct','Unique','Minimum','Maximum',
    'Sum','Average','Sample deviation','Numbers','Dates','Times','Text','Logical','Empty text','Source','Scope','Match case'];
  const result=frame.columns.map((name,j)=>{
    const p=report[j];
    return [name,profileType(p),rows,p.valid,p.errors,p.empty,p.distinct,p.unique,
      ...[p.minimum,p.maximum,p.total,p.average,p.deviation].map(scalar),
      p.numbers,p.dates,p.times,p.texts,p.booleans,p.empty_text,title,options.scope,options.matchCase?'Yes':'No'];
  });
  return {columns,rows:result};
}

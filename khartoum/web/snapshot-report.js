'use strict';
// Independent snapshot for relationship reports and recorded workbook checks.
// Treat file names, sheet names and addresses as literals in Excel.
function snapshotReportSheet({prefix,scope,note,empty},name,title,columns,widths,items,caption){
  const literal=value=>typeof value==='number'?String(value):typeof value==='boolean'?(value?'TRUE':'FALSE'):excelLiteral(value);
  const rows=[[title],[scope],[caption],[note],columns,...items.map(row=>row.map(literal))];
  const target=sheet(name,rows),end=columns.length-1;
  Object.assign(target,{freezeRows:5,hideGrid:true,widths:Object.fromEntries(widths.entries()),
    heights:{0:43,1:30,2:26,3:26,4:29},merges:[],print:{orientation:'landscape',fit:'width',grid:false}});
  for(let y=0;y<4;y++){
    target.merges.push([0,y,end,y]);
    target.styles[ref(0,y)]={bg:['#5c1326','#26191f','#f7ede8','#fff7e7'][y],
      color:['#fff8ec','#fff8ec','#421324','#654c31'][y],bold:y<2,size:y===0?19:11,align:'left',vertical:'center'};
  }
  if(items.length)target.tables=[{name:prefix+name,style:'TableStyleMedium3',stripes:true,header:true,totals:false,
    range:[0,4,end,4+items.length],columns:columns.map(name=>({name}))}];
  else target.rows.push([empty]);
  return target;
}
function snapshotReportBytes(report){
  const original=book,active=model,priorValues=values;
  try{
    book=validateWorkbook(report);model=freshModel();values=[];
    return excelBytes();
  }finally{book=original;model=active;values=priorValues}
}

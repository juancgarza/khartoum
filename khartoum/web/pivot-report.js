"use strict";
// The row keys used by GETPIVOTDATA stay complete even when the report
// renders only one indented label or suppresses a repeated parent.
const reportForms=[['compact','Compact form'],['outline','Outline form'],['tabular','Tabular form']];
function pivotReportOptions(v){
  const reportLayout=v.reportLayout||'tabular';
  const fields=v.rowFields.slice(0,-1);
  const repeated=reportLayout==='tabular'?v.repeatFields?.filter(name=>fields.includes(name))??fields:[];
  return {reportLayout,repeatFields:repeated,indent:v.indent??1,
    rowCaption:v.rowCaption||'Row Labels',grandCaption:v.grandCaption||'Grand total',blankRows:!!v.blankRows};
}
function checkReportOptions(v){
  if(v.reportLayout!=null&&!reportForms.some(([id])=>id===v.reportLayout)||
    v.indent!=null&&(!Number.isInteger(v.indent)||v.indent<0||v.indent>127)||
    v.repeatFields!=null&&(!Array.isArray(v.repeatFields)||v.repeatFields.length>v.rowFields.length||
      v.repeatFields.some(name=>!v.rowFields.includes(name)))||
    v.blankRows!=null&&typeof v.blankRows!=='boolean'||
    [v.rowCaption,v.grandCaption].some(label=>label!=null&&(typeof label!=='string'||label.length>255)))
    throw Error('Check the PivotTable row labels and layout.');
}
function pivotGrouped(v){
  return v.reportLayout==='compact'||v.reportLayout==='outline';
}
function pivotRowColumns(v,place){
  const levels=v.rowFields.length+Number(place!=null);
  return v.reportLayout==='compact'?Math.min(1,levels):levels;
}
function pivotRowSlot(v,level,place){
  return v.reportLayout==='compact'?0:pivotAxisSlot(level,place);
}
function pivotSameParent(row,prev,level,place){
  if(!prev||prev.items.length<=level||row.items.length<=level)return false;
  if(place!=null&&place<=level&&(row.headerMeasure||row.measure)!==(prev.headerMeasure||prev.measure))return false;
  for(let j=0;j<=level;j++)if(pivotMemberKey(row.items[j])!==pivotMemberKey(prev.items[j]))return false;
  return true;
}
function pivotLabelVisible(v,row,i,j,place){
  if(j>=row.items.length)return false;
  if(pivotGrouped(v))return j===row.items.length-1&&!pivotMeasureLine(row,place);
  if(!v.repeatFields||v.repeatFields.includes(v.rowFields[j])||j===row.items.length-1)return true;
  return !pivotSameParent(row,v.rows[i-1],j,place);
}
// The Values field is a level in a grouped row hierarchy. When it
// follows a member, insert the member once and place the measures below.
// When it precedes a member, repeat that branch under each measure.
function pivotGroupedMeasures(axis,place,values){
  const out=[];
  const caption=(items,m)=>({items,header:true,measure:-1,...(m?{headerMeasure:m}:{})});
  const amounts=row=>values.forEach((_,j)=>out.push({...row,measure:j+1}));
  for(let i=0;i<axis.length;){
    const row=axis[i],n=row.items.length;
    if(!n){amounts(row);i++;continue}
    if(n<place){
      if(!row.bottom)out.push(caption(row.items));
      if(!row.header)amounts(row);
      i++;continue;
    }
    const prefix=row.items.slice(0,place);
    let end=i+1;
    while(end<axis.length&&axis[end].items.length&&prefix.every((key,j)=>key===axis[end].items[j]))end++;
    if(place)out.push(caption(prefix));
    const top=n===place,below=!!axis[end-1].bottom&&axis[end-1].items.length===place;
    for(let m=1;m<=values.length;m++){
      if(top&&!row.header&&!row.bottom)out.push({...row,measure:m});
      else out.push(caption(prefix,m));
      for(let k=i+Number(top);k<end-Number(below);k++){
        const entry=axis[k];
        out.push(entry.header?{...entry,headerMeasure:m}:{...entry,measure:m});
      }
    }
    if(below)amounts(axis[end-1]);
    i=end;
  }
  return out;
}
function pivotMeasureLine(row,place){
  return place!=null&&row.items.length<=place&&(row.measure>0||row.headerMeasure>0);
}
function pivotRowLines(axis,place,values,spec){
  const lines=place==null?axis:pivotGrouped(spec)?pivotGroupedMeasures(axis,place,values):pivotMeasures(axis,place,values);
  if(!spec.blankRows||spec.rowFields.length<2)return lines;
  const out=[];
  for(const [i,line] of lines.entries()){
    out.push(line);
    if(line.items.length&&!pivotSameParent(line,lines[i+1],0,place))out.push({measure:-1,items:[]});
  }
  return out;
}
function pivotRowHead(view,data,head,place){
  if(view.reportLayout==='compact'&&view.rowFields.length){
    data[head-1][0]=excelLiteral(view.rowCaption);
    return;
  }else{
    for(const [j,name] of view.rowFields.entries())data[head-1][pivotAxisSlot(j,place)]=excelLiteral(name);
  }
  if(place!=null)data[head-1][place]='Values';
}
function pivotWriteRow(view,i,row,place,data,styles,label,heading,summaryStyle){
  const [x0,y0]=view.range,y=view.first[1]+i,line=data[y-y0];
  if(row.measure===-1&&!row.header)return;
  const levels=row.items.length,summary=levels<view.rowFields.length;
  const compact=view.reportLayout==='compact';
  const indent=(slot,depth)=>{
    if(!compact||!depth||!view.indent)return;
    const st=styles[ref(x0+slot,y)]??={};
    st.indent=Math.min(250,depth*view.indent);st.align='left';
  };
  for(const [j,item] of row.items.entries()){
    if(!pivotLabelVisible(view,row,i,j,place))continue;
    const slot=pivotRowSlot(view,j,place);
    if(row.bottom)line[slot]=excelLiteral(item.label+' Total');
    else label(item,x0+slot,y);
    indent(slot,pivotAxisSlot(j,place));
  }
  if(summary&&!levels)line[pivotRowSlot(view,0,place)]=excelLiteral(view.grandCaption);
  else if(summary&&!pivotGrouped(view))line[pivotAxisSlot(levels,place)]='Total';
  const m=row.headerMeasure||row.measure;
  if(place!=null&&m>0){
    const caption=view.values[m-1].caption;
    if(!pivotGrouped(view))line[place]=excelLiteral(caption);
    else if(pivotMeasureLine(row,place)){
      const grand=!levels&&!row.header&&view.rowFields.length;
      const prefix=grand?view.grandCaption+' ':row.bottom?row.items.at(-1).label+' ':'';
      const slot=compact||grand?0:row.bottom?levels-1:place;
      line[slot]=excelLiteral(prefix+caption);
      indent(slot,row.bottom?levels-1:levels);
    }
  }
  for(let x=x0;x<view.first[0];x++){
    const id=ref(x,y);
    styles[id]={...styles[id],...summary?summaryStyle:heading};
  }
}
// In a compact pivot the worksheet has fewer columns than its cache has
// fields. In an outline the outer fields own their own heading rows.
function readReportOptions(root,fields,ids,first,range,names,managed){
  if(!names.length)return {};
  const nodes=ids.filter(id=>id>=0).map(id=>fields[id]);
  const outer=nodes.slice(0,-1),values=Number(ids.includes(-2));
  const compact=first[0]-range[0]<names.length+values||
    names.length===1&&flag(root,'compact')&&attr(nodes[0],'compact')!=='0';
  const outline=!compact&&(flag(root,'outline')||outer.length>0&&
    outer.every(node=>flag(node,'outline'))&&!root.hasAttribute('outline')&&!managed);
  const reportLayout=compact?'compact':outline?'outline':'tabular';
  // Older Khartoum exports used repeated tabular labels without x14.
  const legacy=managed&&!root.hasAttribute('outline')&&!compact;
  const repeatFields=names.slice(0,-1).filter((name,j)=>legacy||
    flag(nodes[j].getElementsByTagNameNS(nsExcel14,'pivotField')[0],'fillDownLabels'));
  const caption=k=>readExcelString(attr(root,k)).slice(0,255);
  const n=root.hasAttribute('indent')?+attr(root,'indent'):1;
  const indent=Number.isInteger(n)&&n>=0&&n<=127?n:1;
  return {reportLayout,indent,repeatFields,blankRows:flag(outer[0],'insertBlankRow'),
    rowCaption:caption('rowHeaderCaption')||'Row Labels',grandCaption:caption('grandTotalCaption')||'Grand total'};
}

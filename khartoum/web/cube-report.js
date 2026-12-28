"use strict";
// A local model is not an Excel Power Pivot connection. The alternate
// branches are ordinary worksheet formulas for Microsoft 365 workbooks
// without a connection. They use structured references and can recalculate.
const modelConnection='"ThisWorkbookDataModel"';
function modelColumn(table,field){return table+'['+escapeHeading(field)+']'}
function modelLookup(path,key,output,missing){
  for(const [j,link] of path.entries()){
    const dest=path[j+1]?modelColumn(link.table,path[j+1].field):output;
    key='XLOOKUP('+key+','+modelColumn(link.table,link.key)+','+dest+')';
  }
  return 'IFNA('+key+','+missing+')';
}
function modelKeys(data,axis,sourceTable=data.table){
  const path=modelPath(data,axis.table,sourceTable),source=modelColumn(axis.table,axis.field);
  const labels='IF('+source+'="","(blank)",'+source+')';
  if(!path)throw Error('No relationship connects '+sourceTable+' to '+axis.table+'.');
  if(!path.length)return {labels,domain:'UNIQUE(khLabels)'};
  const ids=modelColumn(sourceTable,path[0].field);
  return {labels:'MAP('+ids+',LAMBDA(khCode,'+modelLookup(path,'khCode',labels,'"(blank)"')+'))',
    domain:'UNIQUE(VSTACK('+labels+',khLabels))'};
}
function modelFieldFilter(data,criteria,target=data.table){
  const conditions=[];
  for(const f of criteria){
    if(f.mode==='A'||!modelPath(data,f.table,target))continue;
    const value=f.criterion??(typeof f.literal==='string'?excelString(f.literal):
      f.literal==null?'""':typeof f.literal==='boolean'?(f.literal?'TRUE':'FALSE'):String(f.literal));
    const list=f.table!==target?modelKeys(data,f,target).labels:modelColumn(f.table,f.field);
    if(f.alternative!=null)conditions.push('((('+list+'='+value+')+('+list+'='+excelString(f.alternative)+'))>0)');
    else conditions.push('('+list+(f.op||'=')+value+')');
  }
  return conditions.join('*');
}
function modelFieldContext(data,input,criteria){
  const target=input.target,{table,field}=target;
  const direct=criteria.filter(f=>f.mode!=='A'&&table===f.table&&(!field||field===f.field));
  if(input.op==='ISFILTERED')return direct.length?'TRUE':'FALSE';
  if(input.op==='ISCROSSFILTERED')return criteria.some(f=>f.mode!=='A'&&modelPath(data,f.table,table))?'TRUE':'FALSE';
  if(input.op==='HASONEFILTER'){
    if(!direct.length)return 'FALSE';
    if(direct.length===1&&(!direct[0].op||direct[0].op==='='))return 'TRUE';
  }
  const filter=modelFieldFilter(data,input.op==='HASONEFILTER'?direct:criteria,table);
  const column=modelColumn(table,field);
  const selected=filter?'FILTER('+column+','+filter+')':column;
  const result=input.op==='SELECTEDVALUE'?'IF(ROWS(khValues)=1,INDEX(khValues,1),"")':'ROWS(khValues)=1';
  return 'IFERROR(LET(khValues,UNIQUE('+selected+'),'+result+'),'+(input.op==='SELECTEDVALUE'?'""':'FALSE')+')';
}
// Build the Microsoft 365 branch from the same closed instructions as
// Blood. Source strings from a workbook can enter only as escaped columns.
function modelExpression(data,plan,filtered,sourceBook=book,fields){
  const fact=tableByName(data.table,sourceBook).table;
  const at=column=>'INDEX('+modelColumn(data.table,column)+',khLine)';
  const groupName=i=>'khTotal'+(i+1);
  function expression(terms){
    const stack=[];
    for(const term of terms){
      if(term.startsWith('#'))stack.push(term.slice(1));
      else if(term==='BLANK')stack.push('""');
      else if(term.startsWith('g'))stack.push(groupName(+term.slice(1)));
      else if(term.startsWith('f'))stack.push('LET(khArg,'+stack.pop()+',IF(ISNUMBER(khArg),TEXT(khArg,'+excelString(measureText(term.slice(1)))+'),""))');
      else if(term.startsWith('c'))stack.push(at(fact.columns[+term.slice(1)].name));
      else if(term.startsWith('r')){
        const [i,j]=term.slice(1).split('.').map(Number);
        const link=data.links[i],source=tableByName(link.table,sourceBook).table;
        const path=modelPath(data,link.table);
        stack.push(modelLookup(path,at(path[0].field),modelColumn(link.table,source.columns[j].name),'""'));
      }else if(term==='NEG')stack.push('(-'+stack.pop()+')');
      else if(term==='ISBLANK')stack.push('NOT(ISNUMBER('+stack.pop()+'))');
      else if(term==='COALESCE'){
        const b=stack.pop(),a=stack.pop();
        stack.push('LET(khArg,'+a+',IF(ISNUMBER(khArg),khArg,'+b+'))');
      }else if(term==='DIVIDE'){
        const alt=stack.pop(),b=stack.pop(),a=stack.pop();
        stack.push('IFERROR('+a+'/'+b+','+alt+')');
      }else if(measurePrecedence.has(term)){
        const b=stack.pop(),a=stack.pop();
        stack.push(term==='*'?'IFERROR('+a+'*'+b+',"")':'('+a+term+b+')');
      }else stack.push(term+'('+stack.splice(-measureScalar.get(term)).join(',')+')');
      if(stack.at(-1).length>8191)throw Error('Shorten the measure to fit Excel’s formula length limit.');
    }
    return stack[0];
  }
  const bindings=[];
  for(const [i,m] of plan.inputs.entries()){
    const criteria=(fields||[]).filter(f=>!m.conditions.some(c=>measureReplaces(data.table,c,f))).concat(m.conditions);
    const origin=m.lookup?.table||m.from;
    const where=origin?modelFieldFilter(data,criteria,origin):m.conditions.length?modelFieldFilter(data,criteria):filtered?'khLabels=khMember':'';
    const hit=m.conditions.length||origin?'khKeep':where;
    let value;
    if(m.target)value=modelFieldContext(data,m,criteria);
    else if(m.keySource){
      const link=data.links[m.keySource.link],base=modelColumn(m.from,link.field),keys=modelColumn(link.table,link.key);
      const mask=(where?'('+hit+')*':'')+'ISNUMBER(XMATCH('+base+','+keys+'))';
      value='IFERROR(ROWS(UNIQUE(FILTER('+base+','+mask+'))),"")';
    }
    else if(m.row){
      let lines='SEQUENCE(ROWS('+data.table+'))';
      if(where)lines='FILTER('+lines+','+hit+')';
      const vector='MAP('+lines+',LAMBDA(khLine,'+expression(m.row)+'))';
      const op=m.op.slice(0,-1);
      value=op==='COUNT'?'COUNT('+vector+')':'LET(khVec,'+vector+',IF(COUNT(khVec),'+op+'(khVec),""))';
    }else value=modelReduction(m.lookup?{table:m.lookup.table}:data,m,!!where,null,sourceBook,null,hit);
    if(!m.target&&where&&(origin||m.conditions.length))value='LET(khKeep,'+where+',IF(SUM(--khKeep),'+value+',""))';
    bindings.push(groupName(i),value);
  }
  const result=expression(plan.output);
  return bindings.length?'LET('+bindings.join(',')+','+result+')':result;
}
function modelReduction(data,m,filtered,plans,sourceBook=book,fields,hit='khLabels=khMember'){
  if(m.op==='FORMULA')return modelExpression(data,plans.get(m),filtered,sourceBook,fields);
  if(m.op==='COUNTROWS'){
    if(filtered)return 'SUM(--('+hit+'))';
    return 'ROWS('+data.table+')';
  }
  const column=modelColumn(data.table,m.column);
  const input=filtered?'FILTER('+column+','+hit+')':column;
  if(m.op==='DISTINCTCOUNT')return 'ROWS(UNIQUE('+input+'))';
  return m.op+'('+input+')';
}
function modelMap(data,m,domain,plans,axis){
  const body=modelReduction(data,m,true,plans,book,[{...axis,criterion:'khMember'}]);
  return 'MAP('+domain+',LAMBDA(khMember,IF(SUM(--(khLabels=khMember))=0,"",'+body+')))';
}
function modelReport(data,axis,top=20){
  const plans=checkModel({...book,dataModel:data});
  if(!data.measures.length)throw Error('Add at least one measure to the report.');
  if(!Number.isInteger(top)||top<1||top>1000)throw Error('Show between 1 and 1,000 members.');
  const {labels,domain}=modelKeys(data,axis),order='[Measures].'+mdxQuote(data.measures[0].name);
  const expression=mdxQuote(axis.table)+'.'+mdxQuote(axis.field)+'.Members';
  if([expression,order,...data.measures.map(m=>'[Measures].'+mdxQuote(m.name))].some(s=>Array.from(s).length>255))
    throw Error('Shorten field or measure names to fit a 255-character formula argument.');
  const rows=[[excelLiteral(data.table+' by '+axis.field)],['Grand total'],['=IFERROR(CUBESETCOUNT(A4)&" members","Worksheet formulas")'],[],[]];
  const total='IFERROR(CUBESETCOUNT($A$4),0)';
  rows[3].push('=IFERROR(CUBESET('+modelConnection+','+excelString(expression)+','+excelString(axis.field)+',2,'+excelString(order)+'),'+excelString(axis.field)+')');
  const ranked='CUBERANKEDMEMBER('+modelConnection+',$A$4,SEQUENCE(MIN('+top+',CUBESETCOUNT($A$4))))';
  const sort='LET(khLabels,'+labels+',khMembers,'+domain+',khScores,'+modelMap(data,data.measures[0],'khMembers',plans,axis)+
    ',TAKE(SORTBY(khMembers,ISNUMBER(khScores),-1,khScores,-1,khMembers,1),'+top+'))';
  rows[4].push('=IF('+total+'>0,'+ranked+','+sort+')');
  for(const [i,m] of data.measures.entries()){
    const caption=excelString(m.name),key=excelString('[Measures].'+mdxQuote(m.name)),head=col(i+1)+'$4';
    rows[3].push('=IFERROR(CUBEMEMBER('+modelConnection+','+key+'),'+caption+')');
    rows[1].push('=IFERROR(CUBEVALUE('+modelConnection+','+head+'),'+modelReduction(data,m,false,plans)+')');
    const values='MAP($A$5#,LAMBDA(khMember,CUBEVALUE('+modelConnection+','+head+',khMember)))';
    rows[4].push('=IF('+total+'>0,'+values+',LET(khLabels,'+labels+','+modelMap(data,m,'$A$5#',plans,axis)+'))');
  }
  if(rows.flat().some(s=>s.length>8192))throw Error('Use shorter names to fit Excel’s formula length limit.');
  const dest=sheet(uniqueName('Leaderboard'),rows);
  dest.tabColor='#ae1730';dest.freezeRows=4;dest.freezeCols=1;
  dest.widths={0:Math.max(200,Math.min(380,rows[0][0].length*9+28))};
  dest.heights={0:36,1:30,2:23,3:28};
  const src=tableByName(data.table),[left,first]=tableBody(src.table);
  for(let x=0;x<=data.measures.length;x++){
    const m=data.measures[x-1];
    let numeric={};
    if(m){
      dest.widths[x]=Math.max(136,Math.min(300,m.name.length*9+34));
      const index=src.table.columns.findIndex(c=>c.name===m.column);
      const st=book.sheets[src.i].styles[ref(left+Math.max(0,index),first)]||{};
      if(m.op==='FORMULA')numeric=m.format?{numFmt:m.format}:{};
      else if(!m.op.includes('COUNT')&&(st.format||st.numFmt))numeric={format:st.format,numFmt:st.numFmt,decimals:st.decimals};
    }
    dest.styles[ref(x,0)]={bold:true,color:'#ffffff',bg:'#3e1a23'};
    dest.styles[ref(x,1)]={...numeric,bold:true,color:'#741124',bg:'#f9e9ed'};
    dest.styles[ref(x,2)]={color:'#6d5060',bg:'#fff8f9'};
    dest.styles[ref(x,3)]={bold:true,color:'#ffffff',bg:'#ab1733'};
    if(x&&Object.keys(numeric).length)for(let y=4;y<top+4;y++)dest.styles[ref(x,y)]={...numeric};
  }
  dest.rules=[{range:[1,4,1,top+3],rule:{type:'DataBar',positive_color:'#d0526d',negative_color:'#e76140',show_value:true,is_gradient:true}}];
  return dest;
}
function modelPreview(data,report){
  const test=previewModel(),i=model.tabs.length;
  test.dataModel=data;
  for(const [j,l] of data.links.entries()){
    // Probe each join directly, before IFERROR can route around an invalid key.
    const check='=CUBESETCOUNT(CUBESET('+modelConnection+','+excelString(mdxQuote(l.table)+'.'+mdxQuote(l.key)+'.Members')+'))';
    test.setUserInput(i,1,j+2,check);
  }
  for(const [x,y,v] of entries(report))test.setUserInput(i,y+1,x+1,v);
  test.evaluate();
  const get=(x,y)=>test.getCell(i,y+1,x+1);
  for(const [j,l] of data.links.entries()){
    const cell=get(j+1,0);
    if(cell?.type===16)throw Error('Check '+l.table+'['+l.key+']. Each lookup key must be unique and free of errors.');
  }
  if(!/ members$/.test(get(0,2)?.text||''))throw Error('The selected field could not be ranked. Check for errors in the source fields.');
  const height=get(0,4)?.array?.DynamicAnchor?.[1]||1,width=data.measures.length+1;
  const values=[1,3,...seq(Math.min(height,4)).map(y=>y+4)].map(y=>seq(width).map(x=>get(x,y)));
  const error=values.flat().find(c=>c?.type===16);
  if(error)throw Error(error.text+' · Choose a different field or calculation.');
  return {height,width,values};
}

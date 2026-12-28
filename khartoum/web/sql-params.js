"use strict";

// Split SQL outside quotes and comments. Parameters are passed as typed
// values to bsqlite. No cell contents are ever interpolated into SQL text.
function walkSQL(source,onCell=token=>token){
  const out=[],statements=[];
  let start=0;
  const add=i=>{out.push(source.slice(start,i));start=i};
  const statement=()=>{
    const sql=out.join("").trim();
    if(sql)statements.push(sql);
    out.length=0;
  };
  function closeQuote(i){
    const close=source[i]==="["?"]":source[i];
    for(i++;i<source.length;i++){
      if(source[i]!==close)continue;
      if(close!=="]"&&source[i+1]===close){i++;continue}
      return i+1;
    }
    throw Error("Unterminated SQL quote.");
  }
  for(let i=0;i<source.length;){
    const c=source[i],next=source[i+1];
    if(c==="'"||c==='"'||c.charCodeAt(0)===96||c==="["){i=closeQuote(i);continue}
    if(c==="-"&&next==="-"){
      add(i);out.push(" ");
      const end=source.indexOf("\n",i+2);
      start=i=end===-1?source.length:end;
    }else if(c==="/"&&next==="*"){
      const end=source.indexOf("*/",i+2);
      if(end<0)throw Error("Unterminated SQL comment.");
      add(i);out.push(" ");start=i=end+2;
    }else if(c===";"){
      add(i);statement();start=++i;
    }else if(c==="@"&&next==="{"){
      const offset=i+2;
      const from=source[offset]==="'"?closeQuote(offset):offset;
      const end=source.indexOf("}",from);
      if(end<0)throw Error("Close the cell parameter with }.");
      add(i);
      out.push(onCell(source.slice(i,end+1),source.slice(offset,end).trim(),i));
      start=i=end+1;
    }else i++;
  }
  add(source.length);statement();
  return statements;
}
function readSQL(text){
  try{
    const statements=walkSQL(text);
    return statements.length===1&&/^(SELECT|WITH|VALUES)\b/i.test(statements[0]);
  }catch{return false}
}
function sqlRange(name){
  if(!name.includes("!")&&!book.names?.some(n=>n.scope==null&&n.name.toLowerCase()===name.toLowerCase()))
    throw Error("Give the worksheet and cell, as in @{Horses!B2}, or use a workbook range name.");
  const result=sourceArea(name,-1);
  if(result.i<0)throw Error("This named range needs a worksheet reference.");
  safeArea(...result.range,32766);
  return result;
}
function sqlRangeValues(name){
  let area;
  try{area=sqlRange(name)}catch(e){throw Error(name+" · "+e.message)}
  const {i,range:[l,t,r,d]}=area,values=[];
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    const text=model.getFormattedCellValue(i,y+1,x+1);
    const type=model.getCellType(i,y+1,x+1);
    if(type===16)throw Error(book.sheets[i].name+"!"+ref(x,y)+" contains the error "+text);
    values.push(text===""?null:type===4?Number(text==="TRUE"):numberAt(x,y,text,i)??text);
  }
  return values;
}
function sqlRequest(text,write=false,limit=50000){
  const statements=walkSQL(text);
  if(!statements.length)throw Error("Enter SQL first.");
  if(!write&&statements.length!==1)throw Error("Select a database to run more than one statement.");
  if(statements.length>5000)throw Error("Run at most 5,000 statements at a time.");
  const prepared=statements.map(statement=>{
    const params=[];
    const [sql]=walkSQL(statement,(_token,name)=>{
      const tuple=sqlRangeValues(name);
      if(params.length+tuple.length>32766)throw Error("Use at most 32,766 parameters per statement.");
      params.push(...tuple);
      return tuple.map(()=>"?").join(",");
    });
    return {sql,limit,...(params.length?{params}:{})};
  });
  return prepared.length===1?prepared[0]:{statements:prepared};
}
function sqlIsWrite(text){
  const verbs=/^(insert|create|update|delete|drop|replace|alter)\b/i;
  try{
    const statements=walkSQL(text);
    return statements.length>1||verbs.test(statements[0]);
  }catch{return verbs.test(text.trim())}
}
function sqlParam(sheet,range){
  const name=/^[a-z_][\w.]*$/i.test(sheet)?sheet+"!":sheetPrefix(sheet);
  return "@{"+name+selectionAddress(range)+"}";
}
function insertSQLParam(editor,done){
  const field=editor.field,start=field.selectionStart,end=field.selectionEnd;
  const ui=studioDialog("Insert cell parameter");
  const source=selectInput("Parameter sheet",book.sheets.map((s,i)=>[i,s.name]),book.index);
  const addr=textInput("Cell or range",selectionAddress(rect()));
  const sample=element("code","parameter-code"),info=element("p");
  function value(){
    const range=rangeOf(addr.value);
    safeArea(...range,32766);
    return sqlParam(book.sheets[+source.value].name,range);
  }
  function draw(){
    try{
      const code=value(),tuple=sqlRangeValues(code.slice(2,-1));
      sample.textContent=code;
      info.textContent=tuple.length===1?"Current value · "+sqlDisplay(tuple[0]):tuple.length+" values in row order. Use a range inside IN (…).";
      ui.err.textContent="";ui.ok.disabled=false;
    }catch(e){ui.err.textContent=e.message;ui.ok.disabled=true;info.textContent=sample.textContent=""}
  }
  ui.content.append(group(labelled("Sheet",[source]),labelled("Cell or range",[addr])),sample,info,
    element("p","","Cell values are bound separately each time you run or refresh this query. Leave the parameter outside SQL quotes."));
  source.onchange=addr.oninput=draw;
  ui.open("Insert parameter",()=>{
    field.setRangeText(value(),start,end,"end");
    field.dispatchEvent(new Event("input"));done();
    requestAnimationFrame(()=>field.focus());
  },addr);
  draw();
}
// Transform parameter addresses after worksheet edits, leaving SQL literals,
// table names, whitespace and comments byte-for-byte intact.
function adjustQueryParams(index,name,shiftRange=null){
  const queries=[...(book.queries||[]),...book.sheets.map(s=>s.query).filter(Boolean)];
  for(const {source} of transformSources())if(source.sql)queries.push(source);
  for(const query of queries){
    if(!query.sql?.includes("@{"))continue;
    let result="",at=0;
    walkSQL(query.sql,(token,key,pos)=>{
      if(!key.includes("!"))return token;
      let area;
      try{area=sourceArea(key)}catch{return token}
      if(area.i!==index)return token;
      const range=shiftRange?shiftRange(area.range):area.range;
      result+=query.sql.slice(at,pos)+(name&&range?sqlParam(name,range):"@{#REF!}");
      at=pos+token.length;
      return token;
    });
    if(at)query.sql=result+query.sql.slice(at);
  }
}

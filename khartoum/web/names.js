"use strict";
function lookupDefinition(text,origin=book.index){
  const bang=text.lastIndexOf('!');
  const key=text.slice(bang+1).toUpperCase();
  if(!key||key.length>510||!book.names?.length)return;
  if(bang>=0){
    const name=text.slice(0,bang).replace(/^'|'$/g,'').replaceAll("''","'").toUpperCase();
    origin=book.sheets.findIndex(s=>s.name.toUpperCase()===name);
    if(origin<0)return;
  }
  let global;
  for(const n of book.names){
    if(n.name.toUpperCase()!==key)continue;
    if(n.scope===origin)return n;
    if(n.scope==null&&bang<0)global=n;
  }
  return global;
}
function nameReference(item,origin=book.index){
  return (item.scope!=null&&item.scope!==origin?quoteSheet(book.sheets[item.scope].name)+'!':'')+item.name;
}
function namedSource(source,i=book.index){
  const seen=new Set();
  for(;;){
    const n=lookupDefinition(source,i);
    if(!n)return {source,i};
    if(seen.has(n))throw Error('This name refers to itself.');
    seen.add(n);
    i=n.scope??i;
    source=n.formula.trim().replace(/^=/,'');
  }
}
function nameAddress(range,s=current()){
  const [l,t,r,d]=range;
  if(t===0&&d===maxRows-1)return sheetPrefix(s.name)+'$'+col(l)+':$'+col(r);
  if(l===0&&r===maxCols-1)return sheetPrefix(s.name)+'$'+(t+1)+':$'+(d+1);
  return sheetPrefix(s.name)+absolute(l,t)+(r===l&&d===t?'':':'+absolute(r,d));
}
function selectionNameFormula(){
  const ranges=selectionAreas();
  const formula=ranges.map(range=>nameAddress(range)).join(',');
  if(ranges.length>255||formula.length>8192)throw Error('Select fewer ranges to define one name.');
  return formula;
}
// A multi-area name can have a valid formula value without being a
// rectangular input for a chart, PivotTable or validation rule.
function nameAreas(expression,origin=book.index){
  const {source,i}=namedSource(expression.trim().replace(/^=/,''),origin);
  const body=source.startsWith('(')&&source.endsWith(')')?source.slice(1,-1):source;
  const parts=areaAddresses(body);
  if(parts.length>4096)throw Error('Too many ranges.');
  return parts.map(part=>sourceArea(part,i,storedArea));
}
function nameDestination(expression,origin=book.index){
  const areas=nameAreas(expression,origin);
  const sheet=book.sheets[areas[0].i];
  if(sheet.hidden||areas.some(area=>area.i!==areas[0].i))return '';
  return areas.map(area=>quoteSheet(sheet.name)+'!'+selectionAddress(area.range)).join(',');
}
function labelsToNames(range,options){
  safeArea(...range);
  const [l,t,r,d]=range;
  const [left,top,right,last]=[l+Number(options.left),t+Number(options.top),r-Number(options.right),d-Number(options.bottom)];
  if(!Object.values(options).some(Boolean))throw Error('Choose one or more label positions.');
  if(left>right||top>last)throw Error('Include the data as well as its labels.');
  const names=[],seen=new Set();
  const old=new Map((book.names||[]).filter(n=>n.scope==null).map(n=>[n.name.toUpperCase(),n]));
  const reserved=new Set(book.sheets.flatMap(s=>(s.tables||[]).map(table=>table.name.toUpperCase())));
  const add=(x,y,area)=>{
    const raw=valueAt(x,y).trim();
    if(!raw)return;
    if(names.length>=4096)throw Error('Create no more than 4,096 names at a time.');
    let name=raw.replace(/[^\p{L}\p{M}\p{N}_.]+/gu,'_');
    if(!/^[\p{L}_]/u.test(name)||isA1Address(name)||/^(?:R|C|R\d+C\d+|TRUE|FALSE)$/i.test(name)||builtInFunctions.has(name.toUpperCase()))name='_'+name;
    const base=Array.from(name).slice(0,250).join('');
    name=base;
    let index=2;
    while(seen.has(name.toUpperCase())||reserved.has(name.toUpperCase())||old.get(name.toUpperCase())?.hidden)
      name=base+'_'+index++;
    const key=name.toUpperCase();
    seen.add(key);
    const prior=old.get(key);
    names.push({name:prior?.name||name,formula:nameAddress(area),prior,addr:ref(x,y)});
  };
  for(let x=left;x<=right;x++){
    if(options.top)add(x,t,[x,top,x,last]);
    if(options.bottom)add(x,d,[x,top,x,last]);
  }
  for(let y=top;y<=last;y++){
    if(options.left)add(l,y,[left,y,right,y]);
    if(options.right)add(r,y,[left,y,right,y]);
  }
  if(!names.length)throw Error('No nonblank labels were found.');
  return names;
}
function createSelectionNames(){
  requireRectangle();
  const range=rect(),[l,t,r,d]=range;
  safeArea(...range);
  const checks={top:checkBox('Top row',d>t),left:checkBox('Left column',r>l&&(d===t||!raw(l,t)&&model.getCellType(book.index,t+2,l+1)===2)),
    bottom:checkBox('Bottom row'),right:checkBox('Right column')};
  const replace=checkBox('Replace existing names'),preview=element('div','names-preview'),status=element('small');
  const definitions=()=>labelsToNames(range,Object.fromEntries(Object.entries(checks).map(([k,c])=>[k,c.el.checked])));
  const ui=panel('Create Names from Selection','Create',()=>{
    const rows=definitions().filter(n=>!n.prior||replace.el.checked);
    if(!rows.length)throw Error('All of these names already exist.');
    change(()=>{
      book.names??=[];
      for(const {name,formula,prior} of rows){
        if(prior)prior.formula=formula;
        else book.names.push({name,formula,scope:null});
      }
    });
    notice('Saved '+rows.length+' workbook name'+(rows.length===1?'':'s'));
  });
  ui.dialog.classList.add('names-create');
  for(const [key,control] of Object.entries(checks))control.el.disabled=['top','bottom'].includes(key)?t===d:l===r;
  function update(){
    preview.replaceChildren();ui.message.textContent='';status.textContent='';replace.row.hidden=true;
    try{
      const rows=definitions(),existing=rows.filter(r=>r.prior).length;
      replace.row.hidden=!existing;
      status.textContent=rows.length+' workbook name'+(rows.length===1?'':'s')+(existing?' · '+existing+' already defined':'')+(rows.length>100?' · first 100 shown':'');
      for(const {addr,name,formula,prior} of rows.slice(0,100)){
        const row=element('div','name-line');
        row.append(element('code','',addr),element('b','',name),element('span','',prior&&!replace.el.checked?'Keep existing':formula));
        preview.append(row);
      }
    }catch(e){ui.message.textContent=e.message}
  }
  ui.content.append(element('small','','Use labels in '+selectionAddress(range)+' to name the data beside them.'),
    group(...Object.values(checks).map(c=>c.row)),preview,replace.row,status);
  ui.content.oninput=update;
  update();ui.open(checks.top.el.disabled?checks.left.el:checks.top.el);
}
function visibleNames(i=book.index){
  const names=new Map();
  for(const item of book.names||[]){
    const key=item.name.toUpperCase();
    if(item.scope===i||item.scope==null&&!names.has(key))names.set(key,item);
  }
  return Array.from(names.values()).filter(n=>!n.hidden).sort((p,q)=>p.name.localeCompare(q.name));
}
function pasteNameList(items,x=a.x,y=a.y){
  if(!items.length)throw Error('There are no visible names to paste.');
  safeArea(x,y,x+1,y+items.length-1);
  writeCells(()=>items.forEach((item,j)=>{
    fillCheckCell(x,y+j);fillCheckCell(x+1,y+j);
    set(x,y+j,excelLiteral(item.name));set(x+1,y+j,"'="+item.formula.replace(/^=/,''));
  }));
  selectRect([x,y,x+1,y+items.length-1]);
}

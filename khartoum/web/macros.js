"use strict";
// Blood owns parsing, substitutions, branches, loops, procedures and limits.
// Its one import accepts a worksheet operation and returns UTF-8 text. Scripts
// get neither access to JavaScript evaluation nor a persistent workbook handle.
const utf8=new TextEncoder(),utf8Reader=new TextDecoder();
let runningMacro=null;
function worksheetRequest(ptr,length,dest,capacity){
  let response='';
  try{
    if(!runningMacro)throw Error('No macro transaction.');
    const line=utf8Reader.decode(new Uint8Array(engine.memory.buffer,ptr,length));
    response=runningMacro.command(line);
  }catch(e){response='\x01'+(e?.message||String(e))}
  const bytes=utf8.encode(response);
  if(bytes.length<=capacity)new Uint8Array(engine.memory.buffer,dest,bytes.length).set(bytes);
  return bytes.length;
}
function playScript(source){
  const bytes=utf8.encode(source),cap=65536,size=Math.max(1,bytes.length)+cap;
  const ptr=engine.blood_alloc(size,16)>>>0;
  if(!ptr)throw Error('Unable to allocate space for this script.');
  try{
    new Uint8Array(engine.memory.buffer,ptr,bytes.length).set(bytes);
    const n=engine.play_macro(ptr,bytes.length,ptr+bytes.length,cap)>>>0;
    if(n)throw Error(utf8Reader.decode(new Uint8Array(engine.memory.buffer,ptr+bytes.length,Math.min(n,cap)))||'Invalid script.');
  }finally{engine.blood_free(ptr,size)}
}
function macroStyle(text){
  const result={};
  for(const token of text.split(/\s+/)){
    const [key,value]=token.toLowerCase().split('=');
    if(['bold','italic','underline','strike','wrap','border'].includes(key))result[key]=value!=='false';
    else if(Object.hasOwn(formatLabels,key))Object.assign(result,{format:key,decimals:null,numFmt:''});
    else if(['fill','color'].includes(key)&&/^#[\da-f]{6}$/i.test(value))result[key==='fill'?'bg':'color']=value;
    else if(key==='align'&&['left','right','center'].includes(value))result.align=value;
    else if(key==='size'&&+value>=6&&+value<=100)result.size=+value;
    else throw Error('Unknown style '+token);
  }
  return result;
}
class MacroTransaction{
  constructor(){
    this.remaining=100000;this.scenarios=new Map();this.dirty=false;
    this.touched=new Map();this.expressionCount=0;this.temp=new Map();
  }
  flush(){
    if(!this.dirty)return;
    model.evaluate();
    values=[];this.dirty=false;
  }
  scalar(x,y){
    const v=valueAt(x,y);
    if(v[0]==='#'&&model.getCellType(book.index,y+1,x+1)===16)throw Error(v);
    const n=numberAt(x,y,v);
    return n===null?v:String(n);
  }
  expression(body){
    const src=body.trim().replace(/^=/,'');
    if(!src)throw Error('Expected a spreadsheet expression.');
    if(/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(src))return src;
    if(++this.expressionCount>10000)throw Error('Macro expression limit reached.');
    // A temporary cell on the same sheet preserves local names and references.
    // Never reuse a stored cell, a spill, or the contents of another sheet.
    let x=this.temp.get(book.index)??Math.min(maxCols-1,usedBounds().x+3),y=0;
    while(x>=0&&(raw(x,y)||model.getCellContent(book.index,y+1,x+1)||model.getCellArrayStructure(book.index,y+1,x+1)!=='SingleCell'))x--;
    if(x<0)throw Error('A blank cell in the first row is needed to evaluate this expression.');
    this.temp.set(book.index,x);
    const formula='='+src;
    installAdapters(model,formula);
    model.setUserInput(book.index,y+1,x+1,formula);
    this.dirty=true;
    try{
      this.flush();
      const structure=model.getCellArrayStructure(book.index,y+1,x+1);
      const shape=structure.DynamicAnchor||structure.ArrayAnchor;
      if(shape&&(shape[0]>1||shape[1]>1))throw Error('Expected a scalar expression.');
      return this.scalar(x,y);
    }finally{
      model.setUserInput(book.index,y+1,x+1,'');
      this.dirty=true;
    }
  }
  scenario(op,name){
    if(!name||/\s/.test(name))throw Error('Use a single scenario name.');
    const map=this.scenarios.get(book.index)||new Map([['Base',current()]]);
    this.scenarios.set(book.index,map);
    if(op==='CLONE'){
      if(map.has(name))throw Error('Duplicate sheet '+name);
      if(map.size>=32)throw Error('Scenario limit reached.');
      const clone=structuredClone(current());map.set(name,clone);book.sheets[book.index]=clone;
    }else{
      if(!map.has(name))throw Error('Unknown sheet '+name);
      book.sheets[book.index]=map.get(name);
      model=freshModel();
      this.dirty=false;values=[];
    }
  }
  table(tail){
    // The Blood VM checks names, shape and the optional TOTALS suffix.
    // Here, only register existing data. Never add or move a row implicitly.
    this.flush();
    const [name,area,totals]=tail.split(' '),range=rangeOf(area);
    const s=current(),[l,t,r,d]=range,cost=(r-l+1)*(d-t+1);
    if(cost>this.remaining)throw Error('Macro write limit reached.');
    if(s.chartSheet)throw Error('Choose a worksheet to create a table.');
    requireUnprotected(s);ensureTableSpace(range);
    const filterRange=[l,t,r,d-Number(!!totals)];
    if(s.autoFilter&&overlap(s.autoFilter,range)&&s.autoFilter.some((v,i)=>v!==filterRange[i]))
      throw Error('Remove the overlapping worksheet filter before creating a table.');
    const columns=[];
    for(let x=l;x<=r;x++){
      const v=raw(x,t),heading=tableHeaderText(x,t);
      if(/^[=@+]/.test(v)||model.getCellType(book.index,t+1,x+1)!==2||!validColumnName(heading)||heading!==heading.trim())
        throw Error('Use plain, nonempty text headings in the first row.');
      const column={name:heading};
      if(totals)tableTotalInput(column,raw(x,d));
      columns.push(column);
    }
    const table={name,range,header:true,totals:!!totals,style:'TableStyleMedium3',stripes:true,columns};
    validateTable(s,table,book);
    attachTable(s,table,filterRange);
    this.remaining-=cost;
    clearBounds(s);model=freshModel();values=[];this.dirty=false;
    return '';
  }
  solve(tail){
    this.flush();
    const now=Date.now()/86400000+25569;
    if(tail.trim().toUpperCase()==='SAVED'){
      const options=savedSolver();
      if(!options)throw Error('This sheet has no saved Solver model.');
      if(!['1','2'].includes(options.method))throw Error('Open the saved model in Solver to confirm the solving method.');
      const spec=prepareSolver(options),answer=model.optimize(spec.task,now);
      spec.inputs.forEach((c,j)=>this.command('SET '+c.address+' '+answer.x[j]));
      this.flush();
      solverChecks(spec,answer,model);
      return '';
    }
    const [objective,...changes]=model.macroSolution(book.index,tail,now);
    const label=key=>ref(key%maxCols,Math.floor(key/maxCols));
    for(const {key,value} of changes){
      const address=label(key);
      changingCell(address);
      this.command('SET '+address+' '+value);
    }
    this.flush();
    const actual=model.getCell(book.index,Math.floor(objective.key/maxCols)+1,objective.key%maxCols+1);
    if(actual?.type!==1||!solverClose(+actual.text,+objective.value))throw Error('The objective changed on recalculation.');
    return '';
  }
  command(line){
    const split=line.indexOf(' '),op=line.slice(0,split),tail=line.slice(split+1);
    if(op==='EVAL')return this.expression(tail);
    if(op==='TABLE')return this.table(tail);
    if(op==='SOLVE')return this.solve(tail);
    if(op==='GOALSEEK'){
      this.flush();
      const parts=tail.trim().split(/\s+/);
      if(parts.length!==3)throw Error('Use GOALSEEK result target input.');
      const solution=seekInput(...parts);
      return this.command('SET '+solution.input+' '+solution.value);
    }
    if(op==='SHEET'){
      const name=tail.startsWith('"')?JSON.parse(tail):tail;
      const i=book.sheets.findIndex(s=>s.name.toLowerCase()===name.toLowerCase());
      if(i<0)throw Error('Unknown worksheet '+name);
      book.index=i;values=[];return '';
    }
    if(op==='CLONE'||op==='USE'){this.scenario(op,tail);return ''}
    const space=tail.indexOf(' '),address=space===-1?tail:tail.slice(0,space);
    let rawValue=space===-1?'':tail.slice(space+1).trim();
    if(!['SET','TEXT','CLEAR','FREEZE','ASSERT','FILL','STYLE'].includes(op))throw Error('Unsupported worksheet command.');
    if(['SET','TEXT','FILL','STYLE'].includes(op)&&!rawValue)throw Error('Missing value.');
    if(['CLEAR','FREEZE'].includes(op)&&rawValue)throw Error('Unexpected argument.');
    if(['SET','TEXT','ASSERT'].includes(op)&&address.includes(':'))throw Error('Expected one cell.');
    if(op==='TEXT'){
      rawValue=JSON.parse(rawValue);
      if(typeof rawValue!=='string')throw Error('TEXT requires a quoted string.');
    }
    const bounds=rangeOf(address),[l,t,r,d]=bounds;
    if(ref(l,t)!==address.split(':')[0].toUpperCase().replaceAll('$',''))throw Error('Range must start at upper left.');
    if(op==='ASSERT'){
      this.flush();
      const value=valueAt(l,t);
      if(value!==rawValue&&this.scalar(l,t)!==rawValue)throw Error(address+" expected '"+rawValue+"', got '"+value+"'");
      return '';
    }
    const count=(r-l+1)*(d-t+1);
    if(count>this.remaining)throw Error('Macro write limit reached.');
    this.remaining-=count;
    const style=op==='STYLE'&&rawValue.toLowerCase()!=='reset'?macroStyle(rawValue):null;
    const frozen=[];
    if(op==='FREEZE'){
      this.flush();
      // Read one snapshot so freezing an array or a range with internal
      // references is independent of the iteration order.
      for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
        this.scalar(x,y);frozen.push(copyLiteral(x,y));
      }
    }
    const s=current();
    let at=0,renamed=false;
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
      const addr=ref(x,y);
      this.touched.set(book.index+':'+addr,{index:book.index,x,y});
      if(op==='STYLE'){
        if(!style)delete s.styles[addr];else Object.assign(s.styles[addr]??={},style);
        continue;
      }
      const type=model.getCellArrayStructure(book.index,y+1,x+1);
      const owner=type.DynamicChild||type.ArrayChild;
      if(owner&&!inRect(owner[1]-1,owner[0]-1,bounds))throw Error('Edit the array anchor first.');
      const v=op==='FREEZE'?frozen[at++]:op==='FILL'?translated(rawValue,x-l,y-t):rawValue;
      set(x,y,v);
      // A script only writes its declared range. Individual body edits are
      // exceptions. FILL across an entire column sets its template as well.
      const table=tableAt(x,y,s);
      if(table){
        const [left,start,,last]=tableBody(table),column=table.columns[x-left];
        if(y<start){
          if(this.scenarios.has(book.index))throw Error('Rename table columns before cloning a scenario.');
          if(/^[=+@]/.test(v))throw Error('A table heading must be text.');
          renameTableHeader(table,x,v.replace(/^'/,'').trim());
          renamed=true;this.changedHeadings=true;
        }else if(y>last)tableTotalInput(column,v);
        else if(y===start&&t<=start&&d>=last){
          if(op==='FILL'&&inputText(v).startsWith('='))column.formula=inputText(v);
          else if(['FREEZE','CLEAR','FILL'].includes(op))delete column.formula;
        }
      }
      if(v==='')model.setUserInput(book.index,y+1,x+1,'');
      else{installAdapters(model,v);model.setUserInput(book.index,y+1,x+1,inputText(v))}
      this.dirty=true;
    }
    clearBounds(s);
    if(renamed){model=freshModel();this.dirty=false;values=[]}
    return '';
  }
}
function stageMacro(script){
  if(runningMacro)throw Error('A script is already running.');
  const original=book,live=model,cache=values,bounds=extents,indices=cachedRows,guard=protectionSnapshot();
  const session=new MacroTransaction(),checks=validationWrites;runningMacro=session;
  validationWrites=new Map();
  book=cloneWithSnapshots(original);
  values=[];extents=new WeakMap();cachedRows=new WeakMap();
  try{
    model=freshModel();
    playScript(script);
    session.flush();
    validateWrites(validationWrites,model,false);
    checkProtection(original,guard,null);
    const diff=[];let count=0;
    // Header renames also update ordinary formulas on other sheets. Include
    // those changed addresses in the same preview and undo action.
    if(session.changedHeadings)for(const [index,s] of book.sheets.entries()){
      for(const [x,y,v] of entries(s))if(v!==original.sheets[index].rows[y]?.[x])
        session.touched.set(index+':'+ref(x,y),{index,x,y});
    }
    for(const {index,x,y} of session.touched.values()){
      const s=book.sheets[index],before=original.sheets[index],addr=ref(x,y),old=before.rows[y]?.[x]??'',v=s.rows[y]?.[x]??'';
      if(old===v&&JSON.stringify(s.styles[addr])===JSON.stringify(before.styles[addr]))continue;
      count++;
      if(diff.length<60)diff.push({addr:s.name+'!'+addr,old:concealedCell(before,x,y)?'':old,v:concealedCell(s,x,y)?'':v,value:model.getFormattedCellValue(index,y+1,x+1)});
    }
    // A table definition is a change even if all its cells stay intact.
    // Only include objects in the final scenario, just like cell changes.
    const tables=book.sheets.flatMap((s,i)=>(s.tables||[]).slice(original.sheets[i].tables?.length||0)
      .map(t=>({sheet:s.name,name:t.name,range:selectionAddress(t.range),totals:t.totals})));
    book.index=original.index;
    return {next:book,diff,count,tables,source:script,base:original,revision:storageState.latest?.revision};
  }finally{
    book=original;model=live;values=cache;extents=bounds;cachedRows=indices;runningMacro=null;validationWrites=checks;
  }
}
function applyMacro(script,preview=null){
  const result=preview&&preview.base===book&&preview.source===script&&preview.revision===storageState.latest?.revision?preview:stageMacro(script);
  const added=result.tables.length;
  if(result.count||added)change(()=>{book=result.next});
  const cells=result.count+' cell'+(result.count===1?'':'s')+' changed';
  const tables=added?' · '+added+' table'+(added===1?'':'s')+' created':'';
  notice(cells+tables+(result.count||added?' · Undo restores the previous workbook.':''));
  return result.count;
}
const macroExample=MACRO_EXAMPLE;
const macroDrafts=new Map();
let recording=null;
function setRecording(enabled){
  const btn=$('macro');
  if(enabled){
    recording={id:docId(),lines:[],sheet:current().name};
    btn.classList.add('recording');btn.innerHTML=icon('Square')+'Stop recording';
    notice('Recording cell edits. Choose Stop recording to review the script.');
  }else{
    btn.classList.remove('recording');btn.innerHTML=icon('CodeXml')+'Macros';
    const rec=recording;recording=null;
    if(rec?.lines.length){
      macroDrafts.set(rec.id,{name:'Recording',source:rec.lines.join('\n')});
      if(rec.id===docId())showMacroEditor();
    }else notice('Recording stopped. No cell entries were recorded.');
  }
}
function recordEdits(delta){
  if(!recording||runningMacro||recording.id!==docId())return;
  if(recording.sheet!==current().name){
    recording.lines.push('SHEET '+JSON.stringify(current().name));recording.sheet=current().name;
  }
  for(const [x,y,old,value] of delta){
    const addr=ref(x,y);
    if(value==='')recording.lines.push('CLEAR '+addr);
    else if(value!==value.trim()||/[\r\n\t]|\$\{/.test(value))recording.lines.push('TEXT '+addr+' '+JSON.stringify(value));
    else recording.lines.push('SET '+addr+' '+value);
  }
}
function macroPreview(preview){
  const area=$('macroPreview');
  area.hidden=false;area.replaceChildren();
  const caption=element('b','',preview.count+' changed cell'+(preview.count===1?'':'s'));
  area.append(caption);
  if(preview.tables.length){
    area.append(element('b','',' · '+preview.tables.length+' new table'+(preview.tables.length===1?'':'s')));
    for(const table of preview.tables.slice(0,60))
      area.append(group(element('b','',table.name),element('span','',table.sheet+'!'+table.range),
        element('i','','→'),element('span','',table.totals?'Table with totals':'Table')));
  }
  if(preview.count>60)area.append(element('small','',' · First 60 shown'));
  for(const {addr,old,v,value} of preview.diff){
    const result=v===old?'Style change':v.startsWith('=')?v+' → '+value:v||'(clear)';
    const before=element('span','',old||'—'),after=element('span','',result);
    before.title=old;after.title=result;
    area.append(group(element('b','',addr),before,element('i','','→'),after));
  }
  area.scrollTop=0;
}
function showMacroEditor(assigned=null){
  const id=docId(),draft=assigned||macroDrafts.get(id)||book.macros?.[0]||{name:'Review expenses',source:macroExample};
  let preview=null;
  const editor=$('code'),name=$('macroName'),scripts=$('macroScripts');
  function reset(){
    preview=null;$('macroPreview').hidden=true;$('problem').textContent='';
    $('confirm').textContent='Run macro';
  }
  function options(){
    const listed=(book.macros||[]).map((item,i)=>new Option(item.name,String(i)));
    scripts.replaceChildren(new Option('Choose a script',''),...listed,new Option('Example · Review expenses','example'),new Option('Blank script','new'));
  }
  function load(item){
    reset();editor.value=item.source;name.value=item.name;editor.focus();
  }
  function content(){
    if(!editor.value.trim())throw Error('Enter a script first.');
    return {source:editor.value,name:name.value.trim()||'Untitled'};
  }
  const run=fn=>()=>{
    try{$('problem').textContent='';fn()}
    catch(e){$('problem').textContent=e.message||String(e);focusError(editor)}
  };
  options();name.value=draft.name;
  scripts.onchange=()=>{
    if(!scripts.value)return;
    load(scripts.value==='new'?{source:'',name:''}:scripts.value==='example'?{source:macroExample,name:'Review expenses'}:book.macros[Number(scripts.value)]);
  };
  editor.oninput=reset;
  editor.onkeydown=e=>{
    if(e.key==='Tab'){e.preventDefault();editor.setRangeText('  ',editor.selectionStart,editor.selectionEnd,'end');reset()}
    if(cmdKey(e)&&e.key==='Enter'){e.preventDefault();$('previewMacro').click()}
  };
  $('previewMacro').onclick=run(()=>{
    preview=stageMacro(content().source);
    macroPreview(preview);$('confirm').textContent='Apply preview';
  });
  $('saveMacro').onclick=run(()=>{
    const item=content();
    if(!name.value.trim())throw Error('Name this script to save it in the workbook.');
    if(utf8.encode(item.source).length>1048576)throw Error('Macro exceeds 1 MiB.');
    change(()=>{
      const list=book.macros??=[];
      const i=list.findIndex(s=>s.name.toLowerCase()===item.name.toLowerCase());
      if(i<0)list.push(item);else list[i]=item;
    },true);
    macroDrafts.set(id,item);options();reset();
    $('macroPreview').textContent='Saved in this workbook. A .khartoum backup includes saved scripts.';$('macroPreview').hidden=false;
  });
  $('removeMacro').onclick=run(()=>{
    const i=(book.macros||[]).findIndex(s=>s.name.toLowerCase()===name.value.trim().toLowerCase());
    if(i<0)throw Error('Choose a saved script to remove.');
    change(()=>book.macros.splice(i,1),true);
    macroDrafts.delete(id);options();load({name:'',source:''});
  });
  $('saveKhm').onclick=run(()=>{const item=content();download(item.name+'.khm',item.source,'text/plain')});
  $('load').onclick=()=>choose('.khm,.txt',(source,file)=>load({source,name:file.replace(/\.[^.]+$/,'')}));
  $('recordMacro').onclick=()=>{
    if(editor.value.trim())macroDrafts.set(id,content());
    modal.close();focusGrid();setRecording(true);
  };
  ask('Blood macros',draft.source,v=>{
    const item=content();applyMacro(v,preview);macroDrafts.set(id,item);
  },'Scripts run only when requested. Preview evaluates on a copy. A failed step cancels every change.','Run macro',true);
  editor.setSelectionRange(0,0);
}
function focusError(editor){
  const error=/Macro line (\d+):/.exec($('problem').textContent);
  if(!error)return;
  const lines=editor.value.split('\n'),i=Number(error[1])-1;
  const first=lines.slice(0,i).reduce((n,text)=>n+text.length+1,0);
  editor.focus();editor.setSelectionRange(first,first+(lines[i]?.length||0));
  editor.scrollTop=Math.max(0,i*21-60);
}

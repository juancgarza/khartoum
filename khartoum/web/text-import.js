"use strict";
const importTypes=[['general','General'],['text','Text'],['skip','Skip'],...['mdy','dmy','ymd','ydm','dym','myd'].map(k=>[k,'Date · '+k.toUpperCase()])];
const importFormats={d:'date',t:'time',m:'datetime',p:'percent'};
function previewImported(cell){
  if(!cell||cell==='x')return '';
  const value=cell.slice(1),pattern={d:'yyyy-mm-dd',m:'yyyy-mm-dd h:mm',t:'h:mm:ss',p:'0.##%'}[cell[0]];
  if(!pattern)return value;
  try{return worksheetNumber(pattern,+value)}catch{return value}
}
function textFileInputs(options,onRead){
  const source=options.source,root=element('div','text-picker');
  const file=element('input'),path=textInput('File label',source?.path||options.path||'');
  const encoding=selectInput('File encoding',fileEncodings,source?.encoding||options.encoding||'utf-8');
  file.type='file';file.accept='.csv,.txt,.tsv,.psv,.dat,.prn,.log,text/plain,text/csv';
  file.setAttribute('aria-label','Choose text file');
  if(options.path||source)path.readOnly=true;
  const label=labelled('File label',[path]);
  if(source)root.append(element('strong','',source.path+' · '+source.encoding));
  else root.append(labelled('Local file',[file]),labelled('Encoding',[encoding]),label);
  let bytes,serial=0,name='',text=source?.text;
  function decode(){
    if(!bytes)return;
    try{
      text=new TextDecoder(encoding.value,{fatal:true}).decode(bytes);
      if(text.includes('\0'))throw Error();
    }catch{
      text=null;onRead('The file does not match this encoding. Choose another encoding.');return;
    }
    if(textFileSize({text})>4194304){text=null;onRead('Choose up to 4 MiB of decoded text.');return}
    onRead('',true);
  }
  encoding.onchange=decode;
  file.onchange=async()=>{
    const n=++serial,entry=file.files?.[0];
    bytes=null;text=null;onRead(entry?'Reading file…':'Choose a local text file.');
    if(!entry)return;
    if(entry.size>8388608){onRead('Choose a file up to 8 MiB and 4 MiB after decoding.');return}
    let data;
    try{data=new Uint8Array(await entry.arrayBuffer())}
    catch{if(n===serial)onRead('Could not read that file.');return}
    if(n!==serial)return;
    if(!options.path&&(!path.value||path.value===name))path.value=entry.name;
    bytes=data;name=entry.name;
    if(!options.encoding){
      if(bytes[0]===255&&bytes[1]===254)encoding.value='utf-16le';
      else if(bytes[0]===254&&bytes[1]===255)encoding.value='utf-16be';
      else if(bytes[0]===239&&bytes[1]===187&&bytes[2]===191)encoding.value='utf-8';
    }
    decode();
  };
  return {root,file,path,label,get(){
    if(text==null)throw Error('Choose a local text file.');
    return source||{path:path.value,encoding:encoding.value,text};
  }};
}
function attachTextSource(options){
  const replacement=book.textFiles?.some(f=>f.path===options.path);
  const ui=panel(replacement?'Replace text source':'Attach text source',replacement?'Replace':'Attach',()=>{
    const source=picker.get();
    if(source.path!==options.path&&book.textFiles?.some(f=>f.path===source.path))
      throw Error('Use a new file label, or replace the existing workbook source.');
    const list=revisedTextFiles(source);
    change(()=>{book.textFiles=list});
    notice((replacement?'Updated ':'Attached ')+source.path+' · Undo to restore');
  });
  ui.dialog.classList.add('text-manager');
  const preview=element('pre','source-copy'),meta=element('small');
  const picker=textFileInputs(options,error=>{
    ui.message.textContent=error;preview.textContent='';meta.textContent='';
    if(!error){
      const f=picker.get();
      meta.textContent=f.encoding+' · '+readableSize(textFileSize(f));
      preview.textContent=f.text.slice(0,1000)+(f.text.length>1000?'…':'');
    }
  });
  ui.content.append(picker.root,meta,preview,
    element('p','','The complete text is saved in this workbook. Matching formulas will use it. Future changes on disk require a new copy.'));
  ui.open(picker.file);
}
function importExpression(file,layout,locale){
  const {delimiter,breaks,skip_rows,take_rows}=layout;
  const csv=delimiter===','&&file.encoding==='utf-8'&&!breaks.length;
  const params=[excelString(file.path)];
  if(!csv)params.push(breaks.length?'{'+breaks.join(',')+'}':delimiter==='\t'?'':excelString(delimiter));
  params.push(skip_rows||'',take_rows===1048576?'':take_rows);
  if(!csv)params.push(file.encoding==='utf-8'?'':excelString(file.encoding));
  params.push(locale?excelString(locale):'');
  while(params.at(-1)==='')params.pop();
  return (csv?'=IMPORTCSV(':'=IMPORTTEXT(')+params.join(',')+')';
}
function importColumns(grid,layout){
  return seq(grid.width).filter(x=>layout.kinds?.[x]!=='skip');
}
function importDestination(grid,layout,start){
  const columns=importColumns(grid,layout);
  if(!columns.length)throw Error('Keep at least one column.');
  const area=rangeOf(start);
  if(area[0]!==area[2]||area[1]!==area[3])throw Error('Choose the top-left destination cell.');
  area[2]+=columns.length-1;area[3]+=grid.height-1;
  safeArea(...area);
  return {area,columns};
}
function applyImportGrid(options,grid,task,start,overwrite,file,formula){
  const {area,columns}=importDestination(grid,task.layout,start);
  const [l,t]=area,source=options.range;
  if(source&&grid.width===1)throw Error('No separator found. Choose a different separator or fixed widths.');
  const list=formula?revisedTextFiles(file):null;
  if(formula&&!options.source&&book.textFiles?.some(f=>f.path===file.path))
    throw Error('This file label is already in use. Choose a new label or use Text file sources to replace it.');
  areaRange(area,(x,y)=>{
    fillCheckCell(x,y);
    if(!overwrite&&raw(x,y)&&!(source&&inRect(x,y,source)))
      throw Error(ref(x,y)+' contains data. Choose an empty destination or allow replacement.');
  });
  change(()=>{
    if(list)book.textFiles=list;
    const s=current();
    for(let row=0;row<grid.height;row++)for(let j=0;j<columns.length;j++){
      const cell=grid.cells[row*grid.width+columns[j]],tag=cell[0],x=l+j,y=t+row;
      const value=tag==='s'?excelLiteral(cell.slice(1)):cell.slice(1);
      if(formula){
        if(!row&&!j)set(x,y,formula);
        else if(raw(x,y))set(x,y,'');
      }else set(x,y,value);
      const fmt=importFormats[tag];
      if(fmt||tag==='n'&&styleAt(x,y).format&&styleAt(x,y).format!=='general'){
        s.styles[ref(x,y)]={...styleAt(x,y),format:fmt||'general',numFmt:'',decimals:null};
      }
    }
  },false,null,()=>{
    if(formula&&!model.pendingCalculation?.size&&model.getCellType(book.index,t+1,l+1)===16)
      throw Error('The import could not spill at '+ref(l,t)+'. Choose an empty range outside tables.');
  });
  selectRect(area,true);
  notice(selectionAddress(area)+' · '+grid.height.toLocaleString('en-US')+' rows · '+columns.length+' columns');
}
function importGrid(task,signal){
  return transformInWorker(task,signal,Date.now()/86400000+25569,'text').catch(error=>{
    const message={'#SIZE!':'Use up to 250,000 fields and 32,767 characters per field.',
      '#CALC!':'No rows to import. Check the file and row limits.',
      '#VALUE!':'Check the text qualifier, separators, fixed widths and regional settings.'}[error.message];
    throw message?Error(message):error;
  });
}

function fixedRuler(line,input,update){
  const view=element('div','width-ruler');
  view.setAttribute('aria-label','Column breaks');
  const chars=Array.from(line.slice(0,800)).slice(0,240);
  function paint(){
    const values=input.value.split(/[\s,]+/).map(Number);
    Array.from(view.children).forEach((b,i)=>b.setAttribute('aria-pressed',String(values.includes(i+1))));
  }
  for(const [i,char] of chars.entries()){
    const pos=i+1;
    const b=action('',()=>{
      const numbers=new Set(input.value.split(/[\s,]+/).map(Number).filter(x=>Number.isInteger(x)&&x>0));
      if(numbers.has(pos))numbers.delete(pos);else numbers.add(pos);
      input.value=[...numbers].sort((a,b)=>a-b).join(', ');
      paint();update();
    });
    b.setAttribute('aria-label','Break after character '+pos);
    b.append(element('small','',pos===1||pos%5===0?pos:'·'),element('span','',char));
    view.append(b);
  }
  paint();return view;
}
function drawImportPreview(view,grid,kinds,isFormula,offset,onChange){
  const top=view.scrollTop,left=view.scrollLeft;
  const table=element('table'),head=table.createTHead().insertRow(),body=table.createTBody();
  for(let i=0;i<grid.cells.length/grid.width;i++)body.insertRow();
  for(let x=offset;x<Math.min(grid.width,offset+12);x++){
    const header=element('th'),skip=kinds[x]==='skip',type=kinds[x]||'general';
    const label=element('span','','Column '+(x+1));
    header.append(label);
    if(!isFormula){
      const select=selectInput('Column '+(x+1)+' format',importTypes,type);
      select.onchange=()=>{kinds[x]=select.value;onChange()};
      header.append(select);
    }
    head.append(header);
    for(const [i,tr] of Array.from(body.rows).entries()){
      const cell=grid.cells[i*grid.width+x],td=tr.insertCell();
      td.className=skip?'omit':cell.startsWith('s')?'text':'numeric';
      td.textContent=skip?'Skipped':previewImported(cell);
      td.title=td.textContent;
    }
  }
  view.replaceChildren(table);view.scrollTop=top;view.scrollLeft=left;
}
function textImportPanel(options={}){
  if(options.mode==='source')return attachTextSource(options);
  requireRectangle();
  const split=options.mode==='split',origin=current(),original=book;
  const ui=panel(split?'Split text to columns':'Import text or CSV',split?'Split':'Import',submit);
  ui.dialog.classList.add('text-import');
  const picker=split?null:textFileInputs(options,read);
  const destination=textInput('Destination cell',ref(rect()[0],rect()[1]));
  const method=selectInput('Import as',[['values','Values'],['formula','File formula']],options.source?'formula':'values');
  const separator=selectInput('Separator',[[',','Comma'],['\t','Tab'],[';','Semicolon'],[' ','Space'],['|','Pipe'],
    ['other','Custom'],['fixed','Fixed width']]);
  const qualifier=selectInput('Text qualifier',[['"','Double quote'],["'",'Single quote'],['','None']]);
  const other=textInput('Custom separator','||'),custom=labelled('Custom separator',[other]);
  const qualifierRow=labelled('Text qualifier',[qualifier]);
  const groupBreaks=textInput('Break positions',''),ruler=element('div','ruler-wrap');
  const fixed=labelled('Break after characters',[groupBreaks,ruler,element('small','','Click a character to add or remove a break, or type positions such as 4, 12, 18.')]);
  const locale=selectInput('Regional format',[['','Workbook default'],['en-US','English · US'],['en-GB','English · UK'],
    ['es-MX','Spanish · Mexico'],['es-ES','Spanish · Spain'],['de-DE','German'],['fr-FR','French'],
    ['pt-BR','Portuguese · Brazil'],['it-IT','Italian'],['en-IN','English · India'],['ja-JP','Japanese'],
    ['nl-NL','Dutch'],['ru-RU','Russian'],['de-CH','German · Switzerland']]);
  const skip=textInput('Skip rows','0','number'),take=textInput('Take rows','','number');
  const skipTake=group(labelled('Skip rows',[skip]),labelled('Take rows',[take]));
  skipTake.classList.add('row-limits');
  const overwrite=checkBox('Replace existing destination cells');
  const decimal=textInput('Decimal separator','.'),grouping=textInput('Thousands separator',',');
  const merge=checkBox('Combine consecutive separators'),trim=checkBox('Trim spaces');
  const choices=checkBox('Each character separates fields'),minus=checkBox('Trailing minus signs');
  const advanced=element('details','import-settings'),regional=group(labelled('Decimal',[decimal]),labelled('Thousands',[grouping]));
  const progress=element('strong'),range=element('code'),view=element('div','text-grid'),expression=element('code','file-expression');
  const note=element('small','text-save-note'),kinds=[],actions=element('div','text-pages');
  const prev=action('Previous columns',()=>{offset-=12;refresh()}),next=action('Next columns',()=>{offset+=12;refresh()});
  actions.append(prev,next);
  const info=group(progress,element('span','grow'),range,actions);info.classList.add('text-overview');
  const controls=element('div','import-choices'),output=element('div','import-output');
  controls.append(labelled('Separator',[separator]),custom,qualifierRow,labelled('Regional format',[locale]));
  const methodRow=labelled('Import as',[method]);
  if(!split){controls.append(methodRow);ui.content.append(picker.root)}
  advanced.append(element('summary','','More options'),group(merge.row,choices.row),group(trim.row,minus.row),regional);
  output.append(labelled('Destination · A1',[destination]),overwrite.row);
  ui.content.append(controls,fixed,skipTake,advanced,info,view,expression,output,note);
  let timer,request,offset=0,fileError='',applying=false;
  const formulas=()=>!split&&method.value==='formula';
  const line=()=>split?options.lines[0]:(picker.get().text.slice(0,800).split(/[\r\n]/,1)[0]||'');
  function read(error='',newFile=false){
    if(!ui.dialog.open)return;
    fileError=error;
    if(!error&&newFile){
      const text=line(),name=picker.get().path;
      separator.value=/\.tsv$/i.test(name)?'\t':['\t',',',';','|'].find(s=>text.includes(s))||(/\.csv$/i.test(name)?',':'\t');
      offset=0;kinds.length=0;
    }
    refresh();
  }
  function controlsState(){
    const fileFormula=formulas(),fixedMode=separator.value==='fixed';
    qualifierRow.hidden=fileFormula||fixedMode;custom.hidden=separator.value!=='other';
    fixed.hidden=!fixedMode;expression.hidden=!fileFormula;
    if(picker)picker.label.hidden=!fileFormula;
    skipTake.hidden=split;advanced.hidden=fileFormula;
    merge.row.hidden=fixedMode;choices.row.hidden=separator.value!=='other';
    regional.hidden=!!locale.value;
    note.textContent=split?'The source supplies displayed values. Pick a new destination to keep the original cells.':
      fileFormula?'The workbook will include the entire file, including skipped rows. Replace it in Data → Text file sources.':
      'Only the selected values are copied. Set a column to Text to keep leading zeros.';
    if(fixedMode){
      try{
        const scroll=ruler.firstElementChild?.scrollLeft||0;
        ruler.replaceChildren(fixedRuler(line(),groupBreaks,refresh));ruler.firstElementChild.scrollLeft=scroll;
      }catch{ruler.replaceChildren()}
    }
  }
  function settings(){
    const file=picker?.get(),formula=formulas(),isFixed=!fixed.hidden;
    const breaks=isFixed?groupBreaks.value.trim().split(/[\s,]+/).map(Number):[];
    if(breaks.some((x,i)=>!Number.isInteger(x)||x<=0||x>4194304||i&&breaks[i-1]>=x))
      throw Error('Enter increasing positive break positions, for example 3, 8.');
    const layout={delimiter:custom.hidden?separator.value:other.value,breaks,
      skip_rows:split?0:Number(skip.value),take_rows:split||!take.value?1048576:Number(take.value),
      day_first:book.dateOrder==='DMY',date1904:!!book.date1904};
    if(!layout.delimiter)throw Error('Enter a separator.');
    if(!Number.isSafeInteger(layout.skip_rows)||!Number.isSafeInteger(layout.take_rows))throw Error('Use whole numbers for row limits.');
    if(formula)checkTextFiles({textFiles:[file]});
    else{
      Object.assign(layout,{qualifier:qualifier.value,combine:merge.el.checked,alternatives:!custom.hidden&&choices.el.checked,
        kinds:Array.from(kinds,v=>v||'general'),trailing:minus.el.checked,trim:trim.el.checked});
      if(!locale.value)Object.assign(layout,{decimal:decimal.value,grouping:grouping.value});
    }
    return {file,formula:formula?importExpression(file,layout,locale.value):'',
      task:{layout,locale:locale.value,...split?{lines:options.lines}:{text:file.text}}};
  }

  function stop(){clearTimeout(timer);request?.abort()}
  function refresh(){
    if(applying)return;
    stop();controlsState();ui.message.textContent=range.textContent=expression.textContent='';
    if(fileError||!split&&!options.source&&!picker.file.files.length){
      progress.textContent=fileError==='Reading file…'?fileError:'Choose a file to preview';
      if(fileError&&fileError!==progress.textContent)ui.message.textContent=fileError;
      view.replaceChildren();actions.hidden=true;return;
    }
    progress.textContent='Reading rows…';
    timer=setTimeout(async()=>{
      const ticket=request=new AbortController();
      try{
        const {task,formula}=settings();
        const grid=await importGrid({...task,preview:8},ticket.signal);
        if(ticket.signal.aborted||applying)return;
        progress.textContent=grid.height.toLocaleString('en-US')+' of '+grid.total.toLocaleString('en-US')+' rows · '+importColumns(grid,task.layout).length+' columns';
        if(offset>=grid.width)offset=0;
        offset=Math.max(offset,0);
        prev.disabled=offset===0;next.disabled=offset+12>=grid.width;actions.hidden=grid.width<=12;
        drawImportPreview(view,grid,formula?[]:kinds,!!formula,offset,refresh);
        expression.textContent=formula;
        try{range.textContent=selectionAddress(importDestination(grid,task.layout,destination.value).area)}
        catch(e){ui.message.textContent=e.message}
      }catch(e){
        if(ticket.signal.aborted||applying)return;
        view.replaceChildren();actions.hidden=true;progress.textContent='Preview unavailable';ui.message.textContent=e.message;
      }
    },95);
  }
  async function submit(){
    stop();applying=true;const ticket=request=new AbortController();
    try{
      const {file,formula,task}=settings();
      const address=destination.value,replace=overwrite.el.checked;
      const grid=await importGrid(task,ticket.signal);
      if(ticket.signal.aborted||!ui.dialog.open)return false;
      if(origin!==current()||book!==original)throw Error('The source sheet changed. Reopen the import tool.');
      applyImportGrid(options,grid,task,address,replace,file,formula);
    }finally{applying=false}
  }
  ui.dialog.addEventListener('close',stop);
  for(const field of [separator,qualifier,other,method,groupBreaks,locale,skip,take,merge.el,trim.el,choices.el,minus.el,decimal,grouping,destination,picker?.path]){
    if(!field)continue;
    field.oninput=()=>{
      if(field===separator){
        offset=0;kinds.length=0;
        merge.el.checked=separator.value===' ';
        if(separator.value===' ')trim.el.checked=true;
      }
      refresh();
    };
  }
  if(!split){
    skip.title=take.title='Negative numbers count from the end.';
    take.placeholder='All remaining';
  }
  ui.open(split?separator:options.source?method:picker.file);
  if(options.source)read('',true);else refresh();
}

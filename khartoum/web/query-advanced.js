"use strict";
function advancedQueryDialog(plan,name,replace){
  let source='',error='';
  try{source=writeQuery(plan)}catch(e){error=e.message}
  const ui=panel('Power Query M','Apply steps',()=>{
    const next=compileQueryText(code.value);
    replace(next);
  });
  ui.dialog.classList.add('query-advanced');
  const code=textInput('Power Query M expression',source,'textarea');
  code.rows=16;code.spellcheck=false;code.wrap='off';
  const file=textInput('Open an M file','','file');file.hidden=true;file.accept='.pq,.m,.txt';
  const state=element('small','',error||'Generated from the current steps. Review date and text conversions in Excel.');
  state.setAttribute('role','status');
  const open=action('Open .pq',()=>file.click(),'outline','FolderOpen');
  const example=action('Example',()=>{
    const t=book.sheets.filter(s=>!s.hidden).flatMap(s=>s.tables||[])[0];
    const table=t?.name||'Table1';
    code.value='let\n    Source = Excel.CurrentWorkbook(){[Name='+mQuoted(table)+']}[Content],\n    FirstRows = Table.FirstN(Source, 10)\nin\n    FirstRows';
    state.textContent=t?'Using '+table+'.':'Create or choose an Excel table named '+table+'.';ui.message.textContent='';
  });
  function emit(save){
    try{
      const result=compileQueryText(code.value);
      if(save){
        const text=writeQuery(result);
        compileQueryText(text);
        download((name||'Query').replace(/[\\/:?*<>|"]/g,'_')+'.pq',text+'\n','text/plain;charset=utf-8');
      }
      state.textContent=(save?'Downloaded M · ':'Ready · ')+result.steps.length+' steps · '+transformLabel(result.source);
      ui.message.textContent='';
    }catch(e){ui.message.textContent=e.message}
  }
  const check=action('Check steps',()=>emit(false),'outline','Check');
  const save=action('Download .pq',()=>emit(true),'outline','Download');
  file.onchange=async()=>{
    try{
      if(!file.files[0])return;
      if(file.files[0].size>1048576)throw Error('Use an M file up to 1 MiB.');
      code.value=await file.files[0].text();emit(false);
    }catch(e){ui.message.textContent=e.message}
    finally{file.value=''}
  };
  code.oninput=()=>{state.textContent='Edited · Check steps before loading.';ui.message.textContent=''};
  const row=group(open,example,element('div','grow'),check,save);
  ui.content.append(element('p','','Translate one query into worksheet steps. Inputs can be Excel tables, defined names, local connections or generated series. External connectors and general M programming are unavailable. Applying replaces the draft.'),
    row,file,code,state);
  ui.open();code.focus();
}

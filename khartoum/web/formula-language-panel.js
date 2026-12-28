"use strict";
function formulaLanguagePanel(){
  const language=selectInput('Function names',formulaLanguages,book.formulaLanguage||'en');
  const syntax=selectInput('Formula separators',formulaSyntaxes,book.formulaSyntax||'standard');
  const labels=element('small','locale-examples');
  const example='=IF(SUM(B2:B9)>1250.5,ROUND(AVERAGE(B2:B9),2),"")';
  const value=concealedCell(current(),a.x,a.y)?'':inputText(cellSource(a.x,a.y));
  const source=textInput('English formula',value.startsWith('=')?value:example,'textarea');
  const local=textInput('Local formula','','textarea');
  const note=element('small','locale-message');note.setAttribute('role','status');
  const panelUI=panel('Formula language','Apply settings',()=>{
    if(language.value===(book.formulaLanguage||'en')&&syntax.value===(book.formulaSyntax||'standard'))return;
    change(()=>{
      if(language.value==='en')delete book.formulaLanguage;
      else book.formulaLanguage=language.value;
      if(syntax.value==='standard')delete book.formulaSyntax;
      else book.formulaSyntax=syntax.value;
    });
  });
  panelUI.dialog.classList.add('language-panel');
  const settings=()=>({formulaLanguage:language.value,formulaSyntax:syntax.value,names:book.names,index:book.index});
  function refresh(reverse=false){
    const cfg=settings(),decimal=syntax.value==='decimalComma';
    const array=decimal?'1\\2;3\\4':'1,2;3,4';
    labels.textContent=localFormula('=SUM(1.5,2.5)',cfg)+'     '+localFunctionName('SUM',cfg)+'({'+array+'})';
    if(reverse)source.value=workbookFormula(local.value,cfg);
    else local.value=localFormula(source.value,cfg);
    const input=reverse?local:source;
    note.textContent=input.value&&!input.value.startsWith('=')?'Begin a formula with =.':
      'Edit either preview to translate a formula. The settings affect formula entry, number separators and FORMULATEXT. Your cell formulas stay intact.';
  }
  function preview(title,box){
    box.spellcheck=false;box.rows=3;box.maxLength=32767;box.wrap='soft';
    const copy=button('Copy '+title,'Copy',async()=>{
      box.focus();box.select();
      try{
        await navigator.clipboard.writeText(box.value);
        note.textContent='Copied '+title+'.';
      }catch{note.textContent='The formula is selected. Press Ctrl+C or ⌘C to copy.'}
    });
    return labelled(title,[group(box,copy)]);
  }
  syntax.onchange=language.onchange=()=>refresh();
  source.oninput=()=>refresh();local.oninput=()=>refresh(true);
  panelUI.content.append(labelled('Function names',[language]),labelled('Formula separators',[syntax]),labels,
    element('hr'),preview('English formula',source),preview('Local formula',local),note,
    element('small','','Save as .khartoum to keep these settings. Excel workbooks use standard function names internally.'));
  refresh();panelUI.open(language);
}

"use strict";
function validationPanel(prior=activeAreas()?null:validationAt(a.x,a.y)){
  const range=textInput('Apply to range',prior?storedAddress(prior.range):areaListText());
  const kind=selectInput('Validation type',validationKinds,prior?.kind||'list');
  const initial=prior?.source||prior?.predicate||prior?.options?.join(', ')||styleAt(a.x,a.y).choices?.join(', ')||'';
  const source=textInput('List source',prior?.predicate?localExpression(initial):prior?.relative&&(book.formulaLanguage||book.formulaSyntax)?'='+localExpression(initial.replace(/^=/,'')):initial);
  const op=selectInput('Comparison',comparisons,prior?.op||'between');
  const bound=key=>prior?.[key+'Formula']?'='+localExpression(prior[key+'Formula']):prior?.[key]!=null?
    prior.kind==='time'?validationTime(prior[key]):showEntryNumber(String(prior[key])):'';
  const first=textInput('Minimum',bound('first')),second=textInput('Maximum',bound('second'));
  const fields=group(first,second),note=textInput('Custom error message',prior?.message);
  const alert=selectInput('Error alert',[['stop','Stop'],['warning','Warning'],['information','Information'],['off','No alert']],prior?.alert||'stop');
  const errorTitle=textInput('Error title',prior?.errorTitle);
  const promptTitle=textInput('Input title',prior?.promptTitle),prompt=textInput('Input message',prior?.prompt);
  const blanks=checkBox('Allow blank cells',prior?.allowBlank!==false),dropdown=checkBox('Show dropdown',prior?.hideDropdown!==true);
  const show=checkBox('Show input message when selected',prior?.showPrompt);
  const src=labelled('Dropdown options',[source]),hint=element('small');
  const settings=element('details','validation-messages');
  errorTitle.maxLength=promptTitle.maxLength=32;note.maxLength=prompt.maxLength=255;
  settings.append(element('summary','','Messages and alerts'),group(show.row),promptTitle,prompt,group(alert,errorTitle),note);
  const refresh=()=>{
    const k=kind.value;
    src.hidden=!['list','range','custom'].includes(k);
    dropdown.row.hidden=k!=='list'&&k!=='range';
    src.firstChild.textContent=k==='custom'?'Allow when this formula is true':k==='range'?'Range, name, table column or formula':'Comma-separated items';
    source.placeholder=k==='range'?'Items[Product] or '+localFormula('=INDIRECT(B2)'):k==='custom'?localFormula('=AND(B2>0,B2<=C2)'):'Open, In progress, Done';
    source.setAttribute('aria-label',k==='custom'?'Validation formula':'List source');
    op.hidden=fields.hidden=!src.hidden||k==='checkbox'||k==='any';
    second.hidden=!['between','notBetween'].includes(op.value);
    first.placeholder=k==='date'?'Start date or serial':k==='time'?'09:00':second.hidden?'Value':'Minimum';
    second.placeholder=k==='date'?'End date or serial':k==='time'?'17:00':'Maximum';
    hint.textContent=k==='custom'||k==='range'?'Start a formula with =. Relative references move with each validated cell.':
      !fields.hidden?'Use values or formulas such as =$C$2.':'';
    hint.hidden=!hint.textContent;
  };
  kind.onchange=op.onchange=refresh;
  const p=panel('Data validation',prior?'Update rule':'Add rule',()=>{
    const ranges=range.value.trim().split(/\s*,\s*|\s+/).map(storedArea);
    const item={range:ranges[0],kind:kind.value,message:note.value,allowBlank:blanks.el.checked,
      alert:alert.value,errorTitle:errorTitle.value,showPrompt:show.el.checked,prompt:prompt.value,promptTitle:promptTitle.value};
    const [x,y]=item.range;
    const formula=value=>{
      const text=savedExpression(value);
      if(!text)throw Error('Enter a formula.');
      const [[cell]]=model.probe([{x,y,i:book.index,formula:text}]);
      if(cell?.type===16&&['#PARSE!','#NAME?','#N/IMPL!'].includes(cell.text))throw Error(cell.text+' · Check the validation formula.');
      return text;
    };
    if(!dropdown.row.hidden)item.hideDropdown=!dropdown.el.checked;
    if(kind.value==='list'){
      item.options=[...new Set(source.value.split(',').map(x=>x.trim()).filter(Boolean))];
      if(item.options.length<1||item.options.length>500)throw Error('Enter 1 to 500 options.');
    }else if(kind.value==='range'){
      item.source=source.value.trim();
      item.relative=item.source.startsWith('=')||prior?.source===item.source&&!!prior?.relative;
      if(item.relative)item.source=(item.source.startsWith('=')?'=':'')+formula(item.source);
      else if(!choicesFor(item).length)throw Error('The source range contains no values.');
    }else if(kind.value==='custom')item.predicate=formula(source.value);
    else if(!['checkbox','any'].includes(kind.value)){
      item.op=op.value;
      const read=(key,text)=>{
        const v=text.trim();
        if(v.startsWith('=')){item[key+'Formula']=formula(v);return}
        const n=v===''?NaN:kind.value==='date'?excelDate(v):kind.value==='time'?timeFraction(v):Number(numberEntry(v));
        if(!Number.isFinite(n)||kind.value==='time'&&(n<0||n>=1))throw Error('Enter a valid '+(kind.value==='time'?'time':'value')+'.');
        item[key]=n;
      };
      read('first',first.value);
      if(!second.hidden){
        read('second',second.value);
        if(item.first>item.second)throw Error('Check the minimum and maximum.');
      }
    }
    setValidation(item,prior,ranges);
  });
  p.content.append(labelled('Apply to range',[range]),labelled('Allow',[kind]),src,op,fields,hint,group(blanks.row,dropdown.row),settings);
  const rules=current().validations;
  if(rules?.length){
    const list=element('div','rule-list');
    rules.forEach((rule,index)=>{
      const name=action(ruleName(rule)+' · '+selectionAddress(rule.range),()=>{p.dialog.close();validationPanel(rule)},'rule-name');
      const del=button('Remove validation','Trash2',()=>{
        change(()=>{rules.splice(index,1);validationMarkers.delete(current())},true);p.dialog.close();
      });
      del.type='button';list.append(group(name,del));
    });
    p.content.append(labelled('Existing rules',[list]));
  }
  refresh();p.open(kind);
}

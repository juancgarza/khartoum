"use strict";
const validationTypes={checkbox:'list',list:'list',range:'list',whole:'whole',number:'decimal',date:'date',
  time:'time',length:'textLength',custom:'custom',any:'none'};
function importValidation(s,xml,warnings){
  for(const entry of descendants(xml,'dataValidation')){
    const type=attr(entry,'type')||'none',op=attr(entry,'operator')||'between';
    const body=k=>decodeFormula((child(entry,k)?.textContent||'').trim().replace(/^=/,'')).slice(1);
    const f1=body('formula1'),f2=body('formula2');
    const item={message:readExcelString(attr(entry,'error')),errorTitle:readExcelString(attr(entry,'errorTitle')),
      alert:flag(entry,'showErrorMessage')?attr(entry,'errorStyle')||'stop':'off',
      promptTitle:readExcelString(attr(entry,'promptTitle')),prompt:readExcelString(attr(entry,'prompt')),
      allowBlank:flag(entry,'allowBlank'),showPrompt:flag(entry,'showInputMessage')};
    if(entry.namespaceURI===nsExcel14)item.extended=true;
    if(type==='list'){
      const indirect=/^INDIRECT\("((?:[^"]|"")*)"\)$/i.exec(f1)?.[1].replaceAll('""','"');
      const [table]=structuredTokens(indirect||f1);
      if(table?.name&&!table.external&&table.raw===(indirect||f1))Object.assign(item,{kind:'range',source:table.raw});
      else if(f1.startsWith('"')&&f1.endsWith('"')||f1.includes(',')&&!/[!:()]/.test(f1)){
        const options=(f1.startsWith('"')?f1.slice(1,-1).replaceAll('""','"'):f1).split(',');
        // A typed list of TRUE,FALSE is a dropdown. Only Khartoum's legacy
        // validation control hides the arrow to signal a logical input.
        if(flag(entry,'showDropDown')&&options.join(',').toUpperCase()==='TRUE,FALSE')item.kind='checkbox';
        else Object.assign(item,{kind:'list',options});
      }else if(f1)Object.assign(item,{kind:'range',source:f1,relative:true});
      else{warnings.add('empty validation lists');continue}
      if(flag(entry,'showDropDown'))item.hideDropdown=true;
    }else if(type==='custom'&&f1)Object.assign(item,{kind:'custom',predicate:f1});
    else if(type==='none')item.kind='any';
    else if(['whole','decimal','date','time','textLength'].includes(type)&&f1){
      item.kind=({decimal:'number',textLength:'length'})[type]||type;
      item.op=op;
      for(const [key,value] of [['first',f1],['second',f2]])if(value){
        if(numeric(value))item[key]=Number(value);
        else item[key+'Formula']=value;
      }
    }else{warnings.add('unsupported validation rules');continue}
    const targets=attr(entry,'sqref')||child(entry,'sqref')?.textContent||'';
    let origin;
    for(const part of targets.trim().split(/\s+/)){
      try{
        const range=rangeOf(part),copy={...item,range};
        origin??=range;
        if(origin!==range)for(const key of ['source','predicate','firstFormula','secondFormula'])if(item[key])
          copy[key]=validationFormula({...item,range:origin},item[key],range[0],range[1]);
        (s.validations??=[]).push(copy);
      }catch{warnings.add('some validation ranges')}
    }
  }
}
function exportListFormula(rule){
  const text=rule.source.replace(/^=/,'');
  const [item]=structuredTokens(text);
  if(item?.name&&item.raw===text&&!item.external)return 'INDIRECT('+excelString(text)+')';
  if(rule.relative)return encodeFormula(text);
  return encodeFormula(editReferences('='+text,(_,parts)=>{
    if(!parts.length)return;
    for(const p of parts)p.absolute_column=p.absolute_row=true;
    return true;
  }).slice(1));
}
function writeValidations({s,xml}){
  const rules=[...(s.validations||[])],inline=new Map();
  for(const [addr,st] of Object.entries(s.styles)){
    if(!st.choices?.length||validationAt(...position(addr),s))continue;
    const key=JSON.stringify(st.choices);
    if(!inline.has(key))inline.set(key,{kind:'list',allowBlank:true,options:st.choices,refs:[]});
    inline.get(key).refs.push(addr);
  }
  rules.push(...inline.values());
  if(!rules.length)return;
  const extended=rules.filter(r=>r.extended).length;
  const base=extended===rules.length?null:sheetTag(xml,'dataValidations',{count:rules.length-extended});
  const extra=extended?excel14Root(xml,'{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}','dataValidations'):null;
  if(extra)extra.setAttribute('count',extended);
  for(const rule of rules){
    const type=validationTypes[rule.kind],sqref=rule.refs?rule.refs.join(' '):selectionAddress(rule.range);
    const msg=(s,n=255)=>s?escapeExcelText(s.slice(0,n)):null;
    const attrs={type,allowBlank:rule.allowBlank===false?0:1,showErrorMessage:rule.alert==='off'?0:1,
      errorStyle:['warning','information'].includes(rule.alert)?rule.alert:null,
      errorTitle:msg(rule.errorTitle,32),error:msg(rule.message),showInputMessage:rule.showPrompt?1:0,
      promptTitle:msg(rule.promptTitle,32),prompt:msg(rule.prompt),showDropDown:rule.kind==='checkbox'||rule.hideDropdown?1:null};
    let f1,f2;
    if(type==='list'){
      f1=rule.kind==='range'?exportListFormula(rule):excelString(rule.kind==='checkbox'?'TRUE,FALSE':rule.options.join(','));
      if(rule.kind!=='range'&&f1.length>257)throw Error('Excel limits inline dropdowns to 255 characters. Use a source range for '+sqref.slice(0,24)+'.');
    }else if(type==='custom')f1=encodeFormula(rule.predicate);
    else if(type!=='none'){
      attrs.operator=rule.op;
      f1=rule.firstFormula?encodeFormula(rule.firstFormula):rule.first;
      f2=rule.secondFormula?encodeFormula(rule.secondFormula):rule.second;
    }
    if(rule.extended){
      const entry=excel14Child(extra,'dataValidation',attrs);
      if(f1!=null)excel14Child(excel14Child(entry,'formula1'),'xm:f',{},f1);
      if(f2!=null)excel14Child(excel14Child(entry,'formula2'),'xm:f',{},f2);
      excel14Child(entry,'xm:sqref',{},sqref);
    }else{
      const entry=xmlChild(base,'dataValidation',{sqref,...attrs});
      if(f1!=null)xmlChild(entry,'formula1',{},f1);
      if(f2!=null)xmlChild(entry,'formula2',{},f2);
    }
  }
}

"use strict";
// Excel writes the list, criteria and extraction headers as three local
// defined names. A filterMode sheet may also have ordinary AutoFilters.
const advancedKeys={list:'_xlnm._FilterDatabase',criteria:'_xlnm.Criteria',extract:'_xlnm.Extract'};
const advancedNS='urn:khartoum:advanced-filter:1';
function advancedReference(value,s){
  if(typeof value!=='string'||value.length>512)throw Error('Invalid filter range.');
  const text=value.trim().replace(/^=/,''),at=text.lastIndexOf('!');
  const name=at<0?s.name:text.slice(0,at).replace(/^'|'$/g,'').replaceAll("''","'");
  const addr=text.slice(at+1);
  if(!name||/[\[\]:]/.test(name)||!/^\$?[a-z]{1,3}\$?\d{1,7}(?::\$?[a-z]{1,3}\$?\d{1,7})?$/i.test(addr))
    throw Error('Use an internal worksheet range.');
  const range=rangeOf(addr);
  safeArea(...range);
  return {name,range,text:nameAddress(range,{name})};
}
function validateAdvanced(s){
  const a=s.advanced;
  if(!a||typeof a!=='object'||Array.isArray(a)||a.unique!=null&&typeof a.unique!=='boolean')throw Error('Invalid advanced filter.');
  for(const key of Object.keys(advancedKeys))if(a[key]!=null&&a[key]!=='#REF!')advancedReference(a[key],s);
  if(a.hidden!=null){
    const {name,range:[,top,,last]}=advancedReference(a.list,s);
    if(name.toUpperCase()!==s.name.toUpperCase()||!Array.isArray(a.hidden)||a.hidden.length>last-top||
      a.hidden.some((y,i)=>!Number.isInteger(y)||y<=top||y>last||i&&y<=a.hidden[i-1]))throw Error('Invalid filtered rows.');
  }
}
function readAdvanced(s,xml,wb,i,warnings){
  const a={};
  const filter=flag(child(xml.documentElement,'sheetPr'),'filterMode');
  const ext=xml.getElementsByTagNameNS(advancedNS,'filter')[0];
  for(const el of descendants(wb,'definedName')){
    if(attr(el,'localSheetId')!==String(i))continue;
    const name=attr(el,'name').toLowerCase();
    const key=Object.keys(advancedKeys).find(k=>advancedKeys[k].toLowerCase()===name);
    if(!key||key==='list'&&s.autoFilter&&!ext)continue;
    try{a[key]=advancedReference(el.textContent,s).text}
    catch{if(key!=='list')warnings.add('a calculated or unavailable advanced filter range')}
  }
  if(ext){
    a.unique=flag(ext,'unique');
    if(!a.list&&attr(ext,'list'))try{a.list=advancedReference(attr(ext,'list'),s).text}catch{}
  }
  if(!a.list&&!a.criteria&&!a.extract)return;
  if(a.list&&filter&&(ext?flag(ext,'active'):!columnFilters(s).length)){
    const {name,range:[,top,,last]}=advancedReference(a.list,s);
    if(name.toUpperCase()===s.name.toUpperCase()){
      const mask=attr(ext,'visibility'),saved=mask.length===last-top&&/^[0-3]*$/.test(mask);
      a.hidden=[];
      s.hiddenRows=(s.hiddenRows||[]).filter(y=>{
        if(y<=top||y>last)return true;
        // SpreadsheetML shares a hidden flag between manual and filtered
        // rows. Optional metadata distinguishes overlap on our own exports.
        const flags=saved?+mask[y-top-1]:1;
        if(flags&1)a.hidden.push(y);
        return (flags&2)!==0;
      });
    }
  }
  s.advanced=a;
}
function excelAdvancedNames(){
  const out=[];
  for(const [scope,s] of book.sheets.entries()){
    if(!s.advanced)continue;
    for(const [key,name] of Object.entries(advancedKeys)){
      const ref=s.advanced[key];
      if(!ref||ref==='#REF!'||key==='list'&&s.autoFilter)continue;
      try{out.push({name,scope,hidden:key==='list',formula:advancedReference(ref,s).text})}catch{}
    }
  }
  return out;
}
function writeAdvanced({xml,s}){
  const a=s.advanced;
  if(!a||!a.hidden&&!a.unique&&!s.autoFilter)return;
  const ext=excelExtension(xml,advancedNS);
  const node=xml.createElementNS(advancedNS,'kh:filter');
  node.setAttribute('unique',a.unique?'1':'0');
  if(a.list&&s.autoFilter)node.setAttribute('list',a.list);
  if(a.hidden){
    const {range:[,top,,last]}=advancedReference(a.list,s);
    const filtered=new Set(a.hidden),manual=new Set(s.hiddenRows||[]);
    let mask='';
    for(let y=top+1;y<=last;y++)mask+=String(+filtered.has(y)+2*manual.has(y));
    node.setAttribute('active','1');
    node.setAttribute('visibility',mask);
  }
  ext.append(node);
}

// The Excel object model displays these names without the _xlnm. prefix.
// Leave print areas, automatic filters and macro names to their own readers.
function readDatabaseNames(wb,sheets,names,warnings){
  const used=new Set(names.map(n=>(n.scope??'*')+':'+n.name.toUpperCase()));
  const tables=new Set(sheets.flatMap(s=>(s.tables||[]).map(t=>t.name.toUpperCase())));
  for(const el of descendants(wb,'definedName')){
    const match=/^_xlnm\.(Database|Criteria|Extract)$/i.exec(attr(el,'name'));
    if(!match||flag(el,'vbProcedure')||flag(el,'xlm'))continue;
    const scope=el.hasAttribute('localSheetId')?+attr(el,'localSheetId'):undefined;
    const name=match[1],key=(scope??'*')+':'+name.toUpperCase();
    if(used.has(key)||tables.has(name.toUpperCase()))continue;
    // Local Criteria and Extract ranges already belong to the editable
    // advanced filter. Create their formula bindings from that single source.
    if(scope!=null&&sheets[scope]?.advanced?.[name.toLowerCase()])continue;
    const formula=decodeFormula(el.textContent.replace(/^=/,'')).slice(1);
    if(!formula.trim()||scope!=null&&!sheets[scope]){
      warnings.add('an invalid database name');continue;
    }
    used.add(key);
    names.push({name,formula,scope,databaseBuiltin:true,...flag(el,'hidden')?{hidden:true}:{},
      ...attr(el,'comment')?{comment:attr(el,'comment')}:{}});
  }
}
function bindAdvancedNames(m){
  if(!book.sheets.some(s=>s.advanced))return;
  const tables=new Set(m.tables.flatMap(group=>group.map(t=>t.name.toUpperCase())));
  const existing=new Set(m.names.map(n=>n.scope+':'+n.name.toUpperCase()));
  for(const [scope,s] of book.sheets.entries()){
    if(!s.advanced)continue;
    for(const name of ['Criteria','Extract']){
      const formula=s.advanced[name.toLowerCase()];
      if(!formula||tables.has(name.toUpperCase())||existing.has(scope+':'+name.toUpperCase()))continue;
      m.newDefinedName(name,scope,formula,true);
      m.names.at(-1).advancedAlias=true;
    }
  }
}
function excelDefinedName(n){
  return n.databaseBuiltin&&/^(?:database|criteria|extract)$/i.test(n.name)?'_xlnm.'+n.name:n.name;
}

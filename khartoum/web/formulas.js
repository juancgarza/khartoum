"use strict";
// The function reference is MIT-licensed English metadata from the matching
// @ironcalc/workbook release. See index-functions.cjs and the bundled notices.
const excelFunctions=FUNCTION_INDEX;
const categories=['Compatibility','Database','Dates','Engineering','Finance','Information','Logic','Lookup','Math','Statistics','Text'];
const arrayFunctions=new Set('BYCOL BYROW MAKEARRAY MAP REDUCE SCAN CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK SORT SORTBY TAKE TOCOL TOROW TRANSPOSE TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS RANDARRAY SEQUENCE'.split(' '));
// Spreadsheet-style helpers use actual named LAMBDAs. The workbook only needs
// definitions for helpers it uses, and the definitions travel with XLSX output.
const adapters={
  ARRAYFORMULA:['data','data','Return an expression as a dynamic array.','=ARRAYFORMULA(A2:A6*B2:B6)'],
  ARRAY_CONSTRAIN:['data, num_rows, num_cols','TAKE(data,num_rows,num_cols)','Take the first rows and columns of an array.','=ARRAY_CONSTRAIN(A2:D15,3,2)'],
  COUNTUNIQUE:['data','ROWS(UNIQUE(TOCOL(data)))','Count the distinct entries in one range or array.','=COUNTUNIQUE(A2:A8)'],
  FLATTEN:['data','TOCOL(data)','Stack the cells of a single rectangular range into one column.','=FLATTEN(A2:C4)'],
  JOIN:['delimiter, data','REDUCE("",data,LAMBDA(acc,item,IF(acc="",item,acc&delimiter&item)))','Join values in one range or array into a string.','=JOIN(", ",UNIQUE(A2:A8))'],
  REGEXMATCH:['text_value, pattern','REGEXTEST(text_value,pattern)','Test a string against a regular expression.','=REGEXMATCH("KH-204","^KH-[0-9]+$")'],
  SPLIT:['text_value, delimiter','TEXTSPLIT(text_value,delimiter,,TRUE)','Split text on the entire delimiter and skip empty parts.','=SPLIT("Feed / Tack"," / ")'],
  TO_TEXT:['data','data&""','Return a value as plain text.','=TO_TEXT(A2)'],
  ISBETWEEN:['data, low, high','AND(data>=low,data<=high)','Test whether a number falls within inclusive bounds.','=ISBETWEEN(A2,20,50)'],
  SPARKLINE:['data','LET(low,MIN(data),span,MAX(data)-low,REDUCE("",data,LAMBDA(acc,item,acc&UNICHAR(9601+IF(span=0,3,ROUND(7*(item-low)/span,0))))))','Show relative heights for one range as a series of block characters.','=SPARKLINE(B2:G2)'],
  ADD:['left_value, right_value','left_value+right_value','Add two values.','=ADD(1,2)'],
  MINUS:['left_value, right_value','left_value-right_value','Subtract one value from another.','=MINUS(5,2)'],
  MULTIPLY:['left_value, right_value','left_value*right_value','Multiply two values.','=MULTIPLY(3,4)'],
  DIVIDE:['left_value, right_value','left_value/right_value','Divide two values.','=DIVIDE(12,4)'],
};
function adapterDefinition(id){
  const [args,body]=adapters[id];
  return 'LAMBDA('+args.replaceAll(' ','')+','+body+')';
}
const injected=new WeakMap();
function installAdapters(m,v){
  if(!/^[=@+]/.test(v))return;
  let state=injected.get(m);
  if(!state){
    state={existing:new Set((book.names||[]).map(n=>n.name.toUpperCase())),added:new Set()};
    injected.set(m,state);
  }
  for(const match of v.matchAll(/\b([A-Za-z_][\w.]*)\s*\(/g)){
    const name=match[1].toUpperCase();
    if(!Object.hasOwn(adapters,name)||state.existing.has(name)||state.added.has(name))continue;
    m.newDefinedName(name,null,adapterDefinition(name));
    state.added.add(name);
  }
}
function definedByUser(m=model){
  return m.getDefinedNameList().filter(item=>!injected.get(m)?.added.has(item.name.toUpperCase()));
}
const catalog=Object.entries(excelFunctions).map(([name,[category,args,description,example]])=>({
  name,group:arrayFunctions.has(name)?'Arrays':categories[category]||'Compatibility',args,description,example,
})).concat(Object.entries(adapters).map(([name,[params,_,description,example]])=>({
  name,group:'Sheets helpers',args:params.split(', ').map(v=>[v,'']),description,example
})));
const builtInFunctions=new Map(catalog.map(item=>[item.name,item]));
function lambdaSpec(formula){
  const match=/^=?LAMBDA\((.*)\)$/is.exec(formula);
  if(!match)return null;
  const parts=match[1].split(','),args=[];
  while(parts.length>1&&/^[A-Za-z_][\w.]*$/.test(parts[0].trim()))args.push(parts.shift().trim());
  return {args,expression:parts.join(',').trim()};
}
function implemented(item){
  return item.group==='My functions'||item.group==='Sheets helpers'||bloodFunctions.has(item.name);
}
function functionCatalog(){
  const local=(book.names||[]).flatMap(n=>{
    if(n.scope!=null&&n.scope!==book.index)return [];
    const spec=lambdaSpec(n.formula);
    return spec?[{name:n.name.toUpperCase(),group:'My functions',description:'='+spec.expression,args:spec.args.map(v=>[v,'']),definition:n}]:[];
  });
  const names=new Set(local.map(n=>n.name));
  return local.concat(catalog.filter(f=>!names.has(f.name)));
}
function hintFor(name){
  const item=builtInFunctions.get(name)||functionCatalog().find(n=>n.name===name);
  return item?.args.map(([arg])=>arg).join(', ')||'';
}
function describeFunction(item){
  const info=$('functionInfo');
  info.replaceChildren();
  if(!item)return;
  const name=element('h3','',item.name);
  const signature=element('code','signature',item.name+'('+item.args.map(([n])=>n).join(', ')+')');
  info.append(name,element('small','',item.group),signature,element('p','',item.description));
  if(!implemented(item))info.append(element('strong','',"Reference only. This function is unavailable in this Blood build."));
  if(item.example)info.append(element('div','formula-example',item.example));
  for(const [arg,text] of item.args){
    if(!text)continue;
    const row=element('p','definition');row.append(element('b','',arg),'  '+text);
    info.append(row);
  }
  info.scrollTop=0;
}
function showFunctions(){
  const dlg=$('library'),list=$('functionList'),query=$('functionQuery'),groups=$('functionGroup');
  const items=functionCatalog();
  let selection=-1,results=[];
  groups.replaceChildren(new Option('All categories',''),new Option('Available in Blood','supported'),...Array.from(new Set(items.map(f=>f.group))).sort().map(g=>new Option(g,g)));
  function selectItem(i){
    if(!results.length){describeFunction(null);return}
    list.children[selection]?.classList.remove('on');
    selection=Math.max(0,Math.min(results.length-1,i));
    const item=results[selection];
    list.children[selection]?.classList.add('on');
    describeFunction(item);
  }
  function insert(item){
    if(!item||!implemented(item))return;
    dlg.close();insertFunction(item.name);
  }
  function search(){
    const q=query.value.trim().toLowerCase();
    const rank=f=>f.name.toLowerCase()===q?0:f.name.toLowerCase().startsWith(q)?1:f.name.toLowerCase().includes(q)?2:3;
    results=items.filter(f=>(!groups.value||groups.value===f.group||(groups.value==='supported'&&implemented(f)))&&
      (f.name+' '+f.group+' '+f.description).toLowerCase().includes(q)).sort((a,b)=>rank(a)-rank(b)||Number(implemented(b))-Number(implemented(a))||a.name.localeCompare(b.name));
    list.replaceChildren();
    for(const [i,f] of results.entries()){
      const btn=button(f.name,'',()=>insert(f));
      if(!implemented(f))btn.setAttribute('aria-disabled','true');
      btn.append(f.name,element('small','',implemented(f)?f.group:'Reference only'));
      btn.onmouseenter=btn.onfocus=()=>selectItem(i);list.append(btn);
    }
    if(!results.length)list.textContent='No matching functions';
    $('functionCount').textContent=results.filter(implemented).length+' available · '+results.length+' listed';
    list.scrollTop=0;selectItem(0);
  }
  query.value='';query.oninput=groups.onchange=search;
  query.onkeydown=e=>{
    if(e.key==='Enter'){e.preventDefault();insert(results[selection])}
    if(['ArrowDown','ArrowUp'].includes(e.key)){
      e.preventDefault();selectItem(selection+(e.key==='ArrowDown'?1:-1));
      list.children[selection]?.scrollIntoView({block:'nearest'});
    }
  };
  $('defineFunction').onclick=()=>{dlg.close();editDefinedName(null,true)};
  $('manageNames').onclick=()=>{dlg.close();manageNames()};
  $('inspect').onclick=()=>{dlg.close();attempt(inspectFormula)};
  search();dlg.showModal();query.focus();
}
function manageNames(){
  const p=panel('Names and functions',null);
  p.footer.lastChild.textContent='Close';
  const list=element('div','book-list');
  for(const n of book.names||[]){
    const left=element('div','library-body');
    left.append(element('b','',n.name+(n.scope==null?'':' · '+book.sheets[n.scope].name)),element('small','','='+n.formula));
    const use=action('Use',()=>{
      p.dialog.close();startEdit('='+n.name+(lambdaSpec(n.formula)?'(':''));
    });
    const edit=action('Edit',()=>{p.dialog.close();editDefinedName(n,!!lambdaSpec(n.formula))},'outline');
    const del=button('Remove '+n.name,'Trash2',()=>{change(()=>{book.names=book.names.filter(item=>item!==n)});p.dialog.close()});
    del.type='button';
    const row=element('div','library-row');row.append(left,use,edit,del);list.append(row);
  }
  p.content.append(element('small','','Names can refer to ranges, constants, expressions or reusable LAMBDA functions.'),list);
  p.footer.prepend(action('New name…',()=>{p.dialog.close();editDefinedName(null,false)},'outline'),action('New function…',()=>{p.dialog.close();editDefinedName(null,true)},'outline'));
  p.open();
}
function editDefinedName(prior,lambda){
  const spec=prior?lambdaSpec(prior.formula):null;
  const name=textInput('Name',prior?.name||(lambda?'ADD_TAX':'')),params=textInput('Parameters',spec?.args.join(', ')||'amount, rate');
  const [l,t,r,d]=rect();
  const range=sheetPrefix(current().name)+absolute(l,t)+(r!==l||t!==d?':'+absolute(r,d):'');
  const expression=textInput('Formula','='+(spec?.expression||prior?.formula||(lambda?'ROUND(amount*(1+rate),2)':range)),'textarea');
  expression.className='expression';
  const scope=selectInput('Scope',[['','Entire workbook'],...book.sheets.map((s,i)=>[i,s.name])],prior?.scope??'');
  const usage=element('code','signature');
  const p=panel(prior?'Edit '+prior.name:lambda?'New reusable function':'Define a name','Save',()=>{
    const id=name.value.trim(),args=params.value.split(',').map(arg=>arg.trim()).filter(Boolean);
    const body=expression.value.trim().replace(/^=/,''),local=scope.value===''?null:+scope.value;
    if(!id||!body)throw Error('A name and formula are required.');
    if(builtInFunctions.has(id.toUpperCase())&&!prior)throw Error('That name is already used by a built-in function.');
    if(lambda&&(args.length>253||args.some(arg=>!/^[A-Za-z_][a-z0-9_]*$/i.test(arg)||/^[A-Za-z]{1,3}\d+$/.test(arg))||new Set(args.map(x=>x.toLowerCase())).size!==args.length))
      throw Error('Use distinct parameter names, separated by commas. Avoid cell addresses.');
    const formula=lambda?'LAMBDA('+[...args,body].join(',')+')':body;
    if(!prior)model.isValidDefinedName(id,local,formula);
    change(()=>{
      if(prior)model.updateDefinedName(prior.name,prior.scope,id,local,formula);
      else model.newDefinedName(id,local,formula);
      refreshFormulas();
    });
    notice('Saved '+id+' · '+usage.textContent);
  });
  const show=()=>{usage.textContent='='+name.value.trim()+(lambda?'('+params.value.trim()+')':'')};
  name.oninput=params.oninput=show;show();
  p.content.append(group(labelled('Name',[name]),labelled('Scope',[scope])));
  if(lambda)p.content.append(labelled('Parameters',[params]));
  p.content.append(labelled('Formula',[expression]),usage,element('small','',lambda?'The function can use other workbook formulas and names. Use it in cells like any other function.':'Use a fixed address such as Sheet1!$A$1 or a formula.'));
  p.open(name);
}
function directReferences(v,origin){
  if(!v||!/^[@=+]/.test(v))return [];
  const refs=[];
  for(const {token} of tokensOf(inputText(v))){
    const obj=token.Reference||token.Range;
    if(obj){
      const start=obj.left||obj,end=obj.right||obj;
      const i=!obj.sheet?origin:book.sheets.findIndex(s=>s.name.toLowerCase()===obj.sheet.toLowerCase());
      if(i>=0)refs.push({i,range:[Math.min(start.column,end.column)-1,Math.min(start.row,end.row)-1,Math.max(start.column,end.column)-1,Math.max(start.row,end.row)-1]});
    }else if(token.Ident&&book.names?.some(n=>n.name.toLowerCase()===token.Ident.toLowerCase())){
      try{refs.push(sourceArea(token.Ident,origin))}catch{}
    }
  }
  return refs;
}
function inspectFormula(){
  const x=a.x,y=a.y,origin=book.index,id=ref(x,y),v=raw(x,y);
  const p=panel('Cell inspector · '+id,null);
  p.footer.lastChild.textContent='Close';
  const list=(title,refs)=>{
    const el=element('div','relations');
    for(const {i,range} of refs.slice(0,150)){
      const label=sheetPrefix(book.sheets[i].name)+selectionAddress(range);
      const result=model.getFormattedCellValue(i,range[1]+1,range[0]+1);
      const btn=action(label,()=>{p.dialog.close();goTo(label)},'relation');
      btn.append(element('small','',result));
      el.append(btn);
    }
    if(refs.length>150)el.append(element('small','',refs.length-150+' more addresses'));
    if(!refs.length)el.append(element('small','','None'));
    return labelled(title+' ('+refs.length+')',[el]);
  };
  const precedents=directReferences(v,origin),downstream=[];
  for(const [i,s] of book.sheets.entries())for(const [cx,cy,source] of entries(s)){
    if(directReferences(source,i).some(dep=>dep.i===origin&&inRect(x,y,dep.range)))downstream.push({i,range:[cx,cy,cx,cy]});
  }
  const result=valueAt(x,y);
  p.content.append(element('code','signature',v||'(empty)'),element('p','','Result · '+result));
  if(errorsByValue[result])p.content.append(element('div','problem',errorsByValue[result]));
  p.content.append(list('References in this formula',precedents),list('Formulas referring to this cell',downstream),
    element('small','','Shows direct references and named ranges. Addresses assembled at runtime may be absent.'));
  p.footer.prepend(action('Edit cell',()=>{p.dialog.close();startEdit()},'outline'));
  p.open();
}
function toggleFormulaDisplay(){
  change(()=>current().showFormulas=!current().showFormulas,true);
}

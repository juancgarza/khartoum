"use strict";
// Use the same heading escape rules as table references. Getters with
// parentheses are methods, plain names are data, including method-like names.
function fieldSelector(name){
  return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(name)?name:'['+escapeHeading(name)+']';
}
function renameEntityFields(text,table,oldName,newName,index,x,y){
  if(!text.includes('.'))return text;
  const starts=[];
  for(const item of structuredTokens(text)){
    if(/^\[#Entities\]$/i.test(item.spec)&&text[item.end]==='.'&&structuredTarget(item,index,x,y)?.table===table)
      starts.push(item.end+1);
  }
  // A reference to a row card or one of its spill children keeps its source
  // table id. Leave identically named fields in hand-built entities alone.
  const chars=Array.from(text);
  for(const {token,end} of tokensOf(text)){
    const src=token.Reference;
    if(!src)continue;
    const dot=end+1+(chars[end+1]==='#'?1:0);
    if(chars[dot]!=='.')continue;
    const tab=src.sheet?book.sheets.findIndex(s=>s.name.toUpperCase()===src.sheet.toUpperCase()):index;
    const origin=model.getCell(tab,src.row,src.column)?.rich?.table;
    if(origin&&origin===table.name.toUpperCase())starts.push(chars.slice(0,dot+1).join('').length);
  }
  let out='',from=0;
  for(const start of starts.sort((a,b)=>a-b)){
    const bracket=text[start]==='[';
    const end=bracket?bracketEnd(text,start):start+(/^[\p{L}\p{N}_]+/u.exec(text.slice(start))?.[0].length||0);
    if(end<=start||/^\s*\(/.test(text.slice(end)))continue;
    const key=bracket?unescapeHeading(text.slice(start+1,end-1)):text.slice(start,end);
    if(key.toUpperCase()!==oldName.toUpperCase())continue;
    out+=text.slice(from,start)+fieldSelector(newName);from=end;
  }
  return out+text.slice(from);
}
function tableEntityFormula(table,tab){
  const area=absoluteTableRange(tableBody(table),tab,false);
  const names=table.columns.map(c=>'"'+c.name.replaceAll('"','""')+'"').join(',');
  return 'BYROW('+area+',LAMBDA(sourceRow,ENTITY(INDEX(sourceRow,1,1),{'+names+'},sourceRow)))';
}
const fieldMethods=[
  ['GetFields','List names and values','()'],['GetFieldNames','List field names','()'],
  ['GetFieldValues','List field values','()'],['HasField','Test for a field','('],
  ['SetFields','Add or replace fields','('],['RemoveFields','Remove named fields','('],
  ['SetEntityText','Change the label','('],['SetIcon','Set an icon','('],
  ['SetNumberFormat','Set a display format','(']
];
function fieldDisplay(entry){
  if(entry.kind==='array')return entry.height+' × '+entry.width+' array';
  if(entry.kind==='blank')return 'Blank';
  if(entry.kind==='number')return preferredNumber(entry.text,entry);
  return entry.text;
}
function recordCompletions(before){
  if(!before.includes('.'))return;
  const m=/\.((?:\[(?:'['#@\[\]]|[^\[\]])*)|[\p{L}\p{N}_]*)$/u.exec(before);
  if(!m)return;
  const head=before.slice(0,m.index);
  if((maskedTables(head).match(/"/g)?.length||0)%2)return;
  const {index,a:anchor}=formulaHome||{index:book.index,a};
  const match=/(?:^|[^\p{L}\p{N}_.$!])(?:(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.]+))!)?(\$?[a-z]{1,3}\$?[1-9]\d{0,6})#?$/iu.exec(head);
  let source,fields;
  if(match&&isA1Address(match[3])){
    const tab=match[1]?.replaceAll("''","'")??match[2];
    const i=tab?book.sheets.findIndex(s=>s.name.toUpperCase()===tab.toUpperCase()):index;
    if(i<0)return;
    const [x,y]=position(match[3].toUpperCase().replaceAll('$',''));
    const cell=model.getCell(i,y+1,x+1);
    if(!cell)return;
    source=ref(x,y);fields=cell.rich?.fields||[];
  }else if(/\[#Entities\]$/i.test(head)){
    const last=Array.from(structuredTokens(head)).at(-1);
    const t=last&&structuredTarget(last,index,anchor.x,anchor.y)?.table;
    if(!t)return;
    source=t.name;fields=[...t.columns].sort((a,b)=>a.name.toUpperCase()<b.name.toUpperCase()?-1:1);
  }else if(head.endsWith(')')||head.endsWith(']'))fields=[];
  else return;
  const bracket=m[1].startsWith('['),start=m.index+1;
  const filter=unescapeHeading(m[1].slice(+bracket)).toUpperCase(),out=[];
  for(const field of fields){
    if(!field.name.toUpperCase().startsWith(filter))continue;
    out.push({name:field.name,text:fieldSelector(field.name),detail:field.kind?fieldDisplay(field):source+' · field',start});
    if(out.length>=7)return out;
  }
  if(!bracket)for(const [name,detail,suffix] of fieldMethods){
    if(name.toUpperCase().startsWith(filter))out.push({name:name+'()',text:name+suffix,detail,start});
  }
  return out.slice(0,7);
}

function recordIcon(id){
  // Reuse the worksheet's local icon set. Preserve the original numeric id.
  return ({96:'ClipboardCheck'})[id]||'Box';
}
function paintRecord(td,x,y){
  const cell=model.getCell(book.index,y+1,x+1),data=cell?.rich;
  if(!data||data.picture?.key||!data.icon&&!data.entity&&!data.fields.length)return;
  const label='View fields in '+ref(x,y),iconName=recordIcon(data.icon);
  const el=data.fields.length?button(label,iconName,()=>openRecord(x,y)):element('i');
  if(!data.fields.length){el.innerHTML=icon(iconName);el.setAttribute('aria-hidden','true')}
  el.className='record-badge';
  if(data.icon)el.dataset.icon=String(data.icon);
  if(data.fields.length){
    el.tabIndex=-1;el.onpointerdown=e=>e.stopPropagation();
    el.title=label+' · Ctrl+Shift+F5';
  }
  td.prepend(el);
}
function fieldRoom(x,y,w,h){
  if(x<0||y<0||x+w>maxCols||y+h>maxRows||w*h>blockLimit)return false;
  const s=current(),range=[x,y,x+w-1,y+h-1];
  if(s.tables?.some(t=>overlap(t.range,range))||s.merges?.some(r=>overlap(r,range))||
    s.query&&overlap([0,0,s.query.width-1,s.query.height-1],range))return false;
  for(let row=y;row<y+h;row++)for(let col=x;col<x+w;col++){
    if(raw(col,row)||model.getCell(book.index,row+1,col+1)||gridState.x.hidden(col)||gridState.y.hidden(row))return false;
    const addr=ref(col,row);
    if(s.notes?.[addr]||s.links?.[addr]||validationAt(col,row))return false;
  }
  return true;
}
function openRecord(x,y){
  const tab=book.index,cell=model.getCell(tab,y+1,x+1),fields=cell?.rich?.fields;
  if(!fields?.length)throw Error('Select a cell with fields.');
  select(x,y,false,false);
  const source=ref(x,y),heading=cell.formatted||source;
  const target=textInput('Insert at'),code=element('code','field-expression');
  const all=checkBox('Extract from all rows'),list=element('div','record-fields');
  const search=textInput('Find a field','','search');
  const height=cell.array?.DynamicAnchor?.[1]||1;
  const multi=height>1&&cell.array.DynamicAnchor[0]===1;
  const note=element('small','record-source',current().name+'!'+source+' · '+fields.length+(fields.length===1?' field':' fields'));
  let picked=fields[0],chosen=false;
  const shape=()=>all.el.checked?[1,height]:[picked.width,picked.height];
  const formula=()=>'='+source+(all.el.checked?'#':'')+'.'+fieldSelector(picked.name);
  function destination(){
    if(!isA1Address(target.value.trim()))return;
    const pos=position(target.value.trim().replaceAll('$','').toUpperCase());
    if(fieldRoom(...pos,...shape()))return pos;
  }
  const p=panel(heading,'Insert field',()=>{
    if(book.index!==tab||cell!==model.getCell(tab,y+1,x+1))throw Error('The source changed. Reopen the card.');
    const pos=destination();
    if(!pos)throw Error('Choose empty, visible cells outside a table.');
    writeCells(()=>set(...pos,formula()));
    select(...pos);
  });
  p.dialog.classList.add('record-panel');
  p.heading.title=heading;p.heading.prepend(element('i','record-icon'));
  p.heading.firstChild.innerHTML=icon(recordIcon(cell.rich.icon));
  function refresh(){
    all.row.hidden=!multi||picked.kind==='array';
    if(all.row.hidden)all.el.checked=false;
    if(!chosen){
      target.value='';
      for(let c=x+1;c<=Math.min(maxCols-1,x+64);c++){
        if(fieldRoom(c,y,...shape())){target.value=ref(c,y);break}
      }
    }
    const ready=destination();
    const [w,h]=shape();
    code.textContent=formula();
    if(ready&&w*h>1)code.textContent+='  →  '+ref(...ready)+':'+ref(ready[0]+w-1,ready[1]+h-1);
    p.ok.disabled=!ready;
    p.message.textContent=ready?'':'Choose empty, visible cells outside a table.';
  }
  function displayFields(){
    const needle=search.value.trim().toUpperCase();
    list.replaceChildren();
    const matching=needle?fields.filter(f=>f.name.toUpperCase().includes(needle)):fields;
    if(!matching.length)list.append(element('small','','No fields found.'));
    let shown=0;
    function page(){
      const end=Math.min(shown+100,matching.length);
      while(shown<end){
        const entry=matching[shown++],value=fieldDisplay(entry),btn=button(entry.name,'',()=>{
          picked=entry;
          list.querySelector('[aria-pressed="true"]')?.setAttribute('aria-pressed','false');
          btn.setAttribute('aria-pressed','true');refresh();
        });
        btn.type='button';btn.className='record-field';
        btn.title=entry.name+' · '+value;
        btn.append(element('span','',entry.name),element('strong',entry.kind,value||'—'));
        btn.setAttribute('aria-pressed',String(entry===picked));
        list.append(btn);
      }
      if(shown<matching.length){
        const more=action('Show more',()=>{more.remove();page()},'outline');list.append(more);
      }
    }
    page();
  }
  search.oninput=displayFields;
  target.oninput=()=>{chosen=true;refresh()};
  all.el.onchange=refresh;
  p.content.append(note);
  if(fields.length>8)p.content.append(search);
  p.content.append(list,all.row,group(labelled('Insert at',[target]),code));
  displayFields();refresh();
  p.open(fields.length>8?search:list.firstChild);
}

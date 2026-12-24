"use strict";
// Read the Open XML parts alongside IronCalc. The original cell tag distinguishes
// literal text from user-entered formulas, spill caches and styled blanks.
const nsSheet='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const nsRel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const nsPackage='http://schemas.openxmlformats.org/package/2006/relationships';
const attr=(node,name)=>node?.getAttribute(name)??'';
const flag=(node,name)=>['1','true'].includes(attr(node,name));
const descendants=(node,name)=>node?Array.from(node.getElementsByTagNameNS('*',name)):[];
const firstTag=(node,name)=>node?.getElementsByTagNameNS('*',name)[0];
const childrenNamed=(node,name)=>node?Array.from(node.children).filter(el=>el.localName===name):[];
const child=(node,name)=>node?Array.from(node.children).find(el=>el.localName===name):undefined;
function xmlPart(files,path,required=true){
  if(!files[path]){
    if(!required)return null;
    throw Error('Missing Excel workbook part '+path+'.');
  }
  const text=Iron.strFromU8(files[path]);
  if(/<!DOCTYPE|<!ENTITY/i.test(text))throw Error('Unsupported XML declaration in '+path);
  const xml=new DOMParser().parseFromString(text,'application/xml');
  if(firstTag(xml,'parsererror'))throw Error('Invalid Excel XML in '+path);
  return xml;
}
function xmlChild(parent,tag,attributes={},text){
  const doc=parent.ownerDocument||parent;
  const node=doc.createElementNS(parent.namespaceURI||nsSheet,tag);
  for(const [k,v] of Object.entries(attributes)){
    if(v==null)continue;
    if(k.startsWith('r:'))node.setAttributeNS(nsRel,k,String(v));
    else node.setAttribute(k,String(v));
  }
  if(text!=null)node.textContent=String(text);
  parent.append(node);return node;
}
function savePart(files,path,doc){
  files[path]=Iron.strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'+new XMLSerializer().serializeToString(doc.documentElement));
}
function unpackWorkbook(bytes){
  if(bytes.length>64*1024*1024)throw Error('Excel file is larger than 64 MB.');
  let size=0,parts=0;
  const files=Iron.unzipSync(bytes,{filter(item){
    const name=item.name;
    if(!/^(xl\/|_rels\/|docProps\/|\[Content_Types\]\.xml)/.test(name)||name.split('/').includes('..')||name.endsWith('/'))return false;
    if(name.toLowerCase().endsWith('vbaproject.bin'))throw Error('Save a macro-free .xlsx file before importing.');
    size+=item.originalSize;
    if(++parts>8192||size>128*1024*1024||item.originalSize>64*1024*1024)throw Error('This workbook expands beyond the local import limit.');
    return true;
  }});
  if(!files['xl/workbook.xml'])throw Error('Select a valid .xlsx workbook.');
  return files;
}
function pathOfPart(base,name){
  const parts=name.startsWith('/')?[]:base.split('/').slice(0,-1);
  for(const item of name.split('/')){
    if(!item||item==='.')continue;
    if(item==='..'){if(!parts.length)throw Error('Invalid workbook relationship.');parts.pop()}
    else parts.push(item);
  }
  return parts.join('/');
}
function relFile(path){
  const n=path.lastIndexOf('/')+1;
  return path.slice(0,n)+'_rels/'+path.slice(n)+'.rels';
}
function relationships(files,base){
  const path=relFile(base),doc=xmlPart(files,path,false);
  const rels=new Map();
  if(!doc)return rels;
  let updated=false;
  for(const el of descendants(doc,'Relationship')){
    const external=attr(el,'TargetMode')==='External',name=attr(el,'Target');
    const target=external?name:pathOfPart(base,name);
    if(!external&&name.startsWith('/')){
      const from=base.split('/').slice(0,-1),to=target.split('/');
      while(from.length&&from[0]===to[0]){from.shift();to.shift()}
      el.setAttribute('Target','../'.repeat(from.length)+to.join('/'));
      updated=true;
    }
    rels.set(attr(el,'Id'),{target,external,type:attr(el,'Type').split('/').at(-1)});
  }
  if(updated)savePart(files,path,doc);
  return rels;
}
function sharedText(node){
  if(!node)return '';
  return childrenNamed(node,'t').map(t=>t.textContent).join('')+childrenNamed(node,'r').map(run=>child(run,'t')?.textContent||'').join('');
}
function excelLiteral(value){
  if(!value)return '';
  return /^(?:[=+@'\-\d.$%\s]|true$|false$|#(?:N\/A|VALUE!|REF!|NAME\?|DIV\/0!|NUM!|NULL!))/i.test(value)||value.trimEnd()!==value?"'"+value:value;
}
function decodeFormula(text){
  // Keep names that occur inside a literal ("_xlfn." can itself be a value).
  return '='+text.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|(?:_xlfn\.|_xlws\.|_xlpm\.)+/gi,p=>p.startsWith('_')?'':p);
}
function colorValue(m,c){
  if(!c)return undefined;
  const value=typeof c==='string'?c:m?.resolveColor(c);
  return /^#[a-f0-9]{6}$/i.test(value)?value:undefined;
}
function publicStyle(m,st){
  const result={},f=st.font;
  if(f.b)result.bold=true;if(f.i)result.italic=true;if(f.u)result.underline=true;if(f.strike)result.strike=true;
  if(f.sz&&f.sz!==12)result.size=f.sz;
  if(f.name&&f.name!=='Inter')result.font=f.name;
  if(f.color)result.color=colorValue(m,f.color);
  if(st.fill?.color)result.bg=colorValue(m,st.fill.color);
  const align=st.alignment;
  if(align?.horizontal&&align.horizontal!=='general')result.align=align.horizontal;
  if(align?.vertical)result.vertical=align.vertical;
  if(align?.wrap_text)result.wrap=true;
  for(const side of ['left','right','top','bottom']){
    const edge=st.border?.[side];if(!edge?.style)continue;
    (result.edges??={})[side]={style:edge.style,color:colorValue(m,edge.color)};
  }
  const fmt=st.num_fmt;
  if(fmt&&fmt.toLowerCase()!=='general'){
    result.numFmt=fmt;
    result.format=fmt.includes('%')?'percent':fmt.includes('$')?'currency':Iron.SSF.is_date(fmt)?'date':fmt.includes('0.00')?'number':'custom';
  }
  return result;
}
function rawStyles(files){
  const doc=xmlPart(files,'xl/styles.xml',false);
  const formats=new Map(descendants(doc,'numFmt').map(el=>[+attr(el,'numFmtId'),attr(el,'formatCode')]));
  const fonts=childrenNamed(firstTag(doc,'fonts'),'font'),fills=childrenNamed(firstTag(doc,'fills'),'fill'),borders=childrenNamed(firstTag(doc,'borders'),'border');
  const color=el=>{
    if(!el)return;
    const rgb=attr(el,'rgb');
    if(rgb)return '#'+rgb.slice(-6);
    if(el.hasAttribute('theme'))return [+attr(el,'theme'),+attr(el,'tint')];
  };
  const yes=(el,tag)=>!!child(el,tag)&&!['false','0','none'].includes(attr(child(el,tag),'val'));
  return childrenNamed(firstTag(doc,'cellXfs'),'xf').map(xf=>{
    const f=fonts[+attr(xf,'fontId')],fill=fills[+attr(xf,'fillId')],b=borders[+attr(xf,'borderId')],alignment=child(xf,'alignment'),id=+attr(xf,'numFmtId');
    const st={font:{name:attr(child(f,'name'),'val'),sz:+attr(child(f,'sz'),'val'),b:yes(f,'b'),u:yes(f,'u'),i:yes(f,'i'),strike:yes(f,'strike'),color:color(child(f,'color'))},
      fill:{color:color(firstTag(fill,'fgColor'))},border:{},num_fmt:formats.get(id)||Iron.SSF._table[id]||'general'};
    for(const side of ['left','right','top','bottom']){
      const edge=child(b,side);
      if(attr(edge,'style'))st.border[side]={style:attr(edge,'style'),color:color(child(edge,'color'))};
    }
    if(alignment)st.alignment={horizontal:attr(alignment,'horizontal'),vertical:attr(alignment,'vertical'),wrap_text:flag(alignment,'wrapText')};
    return st;
  });
}
function importRules(m,i,s,warnings){
  if(!m)return;
  const rules=m.getConditionalFormattingList(i);
  for(const {range,cf_rule:original,index} of rules.reverse()){
    const rule=structuredClone(original);
    if(rule.dxf_id!=null){
      const fmt=m.getDxfForConditionalFormatting(i,index);
      if(fmt)rule.format=fmt;
      delete rule.dxf_id;
    }
    if(rule.type==='DataBar'){rule.min??=null;rule.max??=null}
    if(rule.type==='CellIs')rule.formula2??=null;
    for(const part of range.split(/\s+/)){
      try{(s.rules??=[]).push({range:rangeOf(part),rule})}
      catch{warnings.add('some conditional format ranges')}
    }
  }
}
function importValidation(s,xml,warnings){
  for(const entry of descendants(xml,'dataValidation')){
    const type=attr(entry,'type'),op=attr(entry,'operator')||'between';
    const f1=child(entry,'formula1')?.textContent??'',f2=child(entry,'formula2')?.textContent??'';
    let item={message:attr(entry,'error'),allowBlank:flag(entry,'allowBlank')};
    if(type==='list'){
      if(f1.startsWith('"')&&f1.endsWith('"')){
        const options=f1.slice(1,-1).replaceAll('""','"').split(',');
        if(options.join(',').toUpperCase()==='TRUE,FALSE')item.kind='checkbox';
        else Object.assign(item,{kind:'list',options});
      }else if(f1&&!f1.includes('('))Object.assign(item,{kind:'range',source:f1});
      else{warnings.add('formula-based validation');continue}
    }else if(['whole','decimal','date','textLength'].includes(type)&&numeric(f1)&&(!f2||numeric(f2))){
      Object.assign(item,{kind:({decimal:'number',textLength:'length'})[type]||type,op,first:+f1});
      if(f2)item.second=+f2;
    }else{warnings.add('unsupported validation rules');continue}
    for(const part of attr(entry,'sqref').split(/\s+/)){
      try{(s.validations??=[]).push({...item,range:rangeOf(part)})}
      catch{warnings.add('some validation ranges')}
    }
  }
}
function linkAllowed(link){
  if(!link)return false;
  if(link.type==='Internal')return typeof link.location==='string'&&link.location.length<500;
  if(link.type!=='External'||typeof link.target!=='string')return false;
  try{return ['http:','https:','mailto:'].includes(new URL(link.target).protocol)}catch{return false}
}
function importLinks(files,xml,rels,s,warnings){
  for(const el of descendants(xml,'hyperlink')){
    const id=el.getAttributeNS(nsRel,'id'),location=attr(el,'location');
    const link=location&&!id?{type:'Internal',location}:{type:'External',target:rels.get(id)?.target};
    if(!linkAllowed(link)){warnings.add('unavailable links');continue}
    link.tooltip=attr(el,'tooltip')||null;
    const addr=attr(el,'ref').split(':')[0];
    (s.links??={})[addr]=link;
  }
  for(const {type,target,external} of rels.values()){
    if(type!=='comments'||external)continue;
    const comments=xmlPart(files,target,false);
    for(const comment of descendants(comments,'comment')){
      const id=attr(comment,'ref'),text=sharedText(child(comment,'text'));
      if(text)(s.notes??={})[id]=text;
    }
  }
}
function readDimensions(s,xml){
  const pane=firstTag(xml,'pane'),view=firstTag(xml,'sheetView');
  const setup=firstTag(xml,'pageSetup'),printing=firstTag(xml,'printOptions');
  if(setup||printing){
    const orientation=attr(setup,'orientation');
    s.print={
      ...(["portrait","landscape"].includes(orientation)?{orientation}:{}),
      paper:attr(setup,'paperSize')==="1"?"Letter":"A4",
      fit:attr(setup,'fitToWidth')==='0'?'actual':attr(setup,'fitToHeight')==='1'?'page':'width',
      grid:flag(printing,'gridLines'),headings:flag(printing,'headings')
    };
  }
  if(['frozen','frozenSplit'].includes(attr(pane,'state'))){
    s.freezeCols=+attr(pane,'xSplit');s.freezeRows=+attr(pane,'ySplit');
  }
  s.hideGrid=['0','false'].includes(attr(view,'showGridLines'));
  for(const col of descendants(xml,'col')){
    const w=+attr(col,'width');
    for(let x=Math.max(0,+attr(col,'min')-1);x<Math.min(+attr(col,'max'),maxCols);x++){
      if(w>0)(s.widths??={})[x]=Math.max(12,Math.min(2000,Math.round(w*9)));
      if(flag(col,'hidden'))(s.hiddenCols??=[]).push(x);
    }
  }
  for(const row of descendants(xml,'row')){
    const y=+attr(row,'r')-1;if(y<0||y>=maxRows)continue;
    const height=+attr(row,'ht');
    if(height>0)(s.heights??={})[y]=Math.max(10,Math.min(600,Math.round(height*4/3)));
    if(flag(row,'hidden'))(s.hiddenRows??=[]).push(y);
  }
  for(const merge of descendants(xml,'mergeCell'))(s.merges??=[]).push(rangeOf(attr(merge,'ref')));
  const auto=firstTag(xml,'autoFilter');
  if(auto&&attr(auto,'ref'))s.autoFilter=rangeOf(attr(auto,'ref'));
}
function readSheetCells(s,xml,m,i,styles,strings,date1904,warnings){
  let lastY=-1,count=0;
  const arrayRanges=[],shared=new Map();
  const rows=firstTag(xml,'sheetData')?.children||[];
  for(const row of rows){
    lastY=attr(row,'r')?+attr(row,'r')-1:lastY+1;
    let lastX=-1;
    for(const c of row.children){
      if(c.localName!=='c')continue;
      if(++count>1500000)throw Error('A sheet contains more than 1,500,000 stored cells.');
      const [x,y]=attr(c,'r')?position(attr(c,'r')):[lastX+1,lastY];lastX=x;
      if(x<0||y<0||x>=maxCols||y>=maxRows)throw Error('Invalid Excel cell coordinate.');
      const styleId=+attr(c,'s'),st=styles[styleId];
      if(styleId&&st&&Object.keys(st).length)s.styles[ref(x,y)]=structuredClone(st);
      const type=attr(c,'t'),formula=child(c,'f'),value=child(c,'v')?.textContent??'';
      let text='';
      if(formula){
        if(attr(formula,'t')==='dataTable'){warnings.add('Excel what-if data tables');text=value}
        else if(formula.textContent){
          text=decodeFormula(formula.textContent);
          if(attr(formula,'t')==='shared')shared.set(attr(formula,'si'),{x,y,text});
          if(attr(formula,'t')==='array'&&attr(formula,'ref'))arrayRanges.push(rangeOf(attr(formula,'ref')));
        }else{
          const origin=shared.get(attr(formula,'si'));
          text=origin?translated(origin.text,x-origin.x,y-origin.y):m?readSource(m,i,y+1,x+1):'';
          if(!text){text=value;warnings.add('some shared formulas')}
        }
      }else if(type==='inlineStr')text=excelLiteral(sharedText(child(c,'is')));
      else if(type==='s')text=excelLiteral(strings[+value]||'');
      else if(type==='str')text=excelLiteral(value);
      else if(type==='b')text=['1','true'].includes(value)?'TRUE':'FALSE';
      else if(type==='d')text=value.slice(0,10);
      else if(value)text=date1904&&st?.format==='date'&&numeric(value)?String(+value+1462):value;
      if(text)put(s,x,y,text);
    }
  }
  if(arrayRanges.length){
    // Remove cached array children without allocating their entire rectangle.
    for(const [x,y,v] of entries(s)){
      if(!v.startsWith('=')&&arrayRanges.some(p=>inRect(x,y,p)&&(x!==p[0]||y!==p[1])))put(s,x,y,'');
    }
  }
}
function fromExcel(bytes,name){
  const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
  const sheetList=descendants(wb,'sheet');
  if(!sheetList.length||sheetList.length>128)throw Error('Expected 1 to 128 worksheets.');
  const meta=sheetList.map(tab=>{
    const id=tab.getAttributeNS(nsRel,'id'),rel=rels.get(id);
    if(!rel||rel.type!=='worksheet'||rel.external)throw Error('Only ordinary Excel worksheets can be opened.');
    return {name:attr(tab,'name'),path:rel.target,state:attr(tab,'state'),rels:relationships(files,rel.target)};
  });
  const strings=descendants(xmlPart(files,'xl/sharedStrings.xml',false),'si').map(sharedText);
  if(!files['xl/sharedStrings.xml'])files['xl/sharedStrings.xml']=Iron.strToU8('<sst xmlns="'+nsSheet+'" count="0" uniqueCount="0"/>');
  const warnings=new Set();
  const date1904=flag(firstTag(wb,'workbookPr'),'date1904');
  if(Object.keys(files).some(n=>/^xl\/(tables|pivotTables|pivotCache|media|externalLinks)\//.test(n)&&!n.endsWith('.vml')))warnings.add('external data, media or live table definitions');
  // Normalize package paths first. Some producers use absolute paths and no
  // shared strings table. Formula text and typed values are read from XML even
  // if the external model does not support a feature of this workbook.
  let m;
  try{m=Iron.Model.fromXlsx(Iron.zipSync(files,{level:0}),name,'en','UTC','en')}
  catch{warnings.add('some Excel-specific formatting')}
  try{
    const styles=rawStyles(files).map(st=>publicStyle(m,st));
    const props=m?.getWorksheetsProperties();
    const sheets=meta.map(({name,path,state,rels},i)=>{
      const s=sheet(name,[]),xml=xmlPart(files,path);
      if(['hidden','veryHidden'].includes(state))s.hidden=state;
      const color=colorValue(m,props?.[i]?.color)||colorValue(m,'#'+attr(firstTag(xml,'tabColor'),'rgb').slice(-6));
      if(color)s.tabColor=color;
      readDimensions(s,xml);
      readSheetCells(s,xml,m,i,styles,strings,date1904,warnings);
      importRules(m,i,s,warnings);importValidation(s,xml,warnings);importLinks(files,xml,rels,s,warnings);readExcelCharts(files,xml,rels,s,warnings);
      return s;
    });
    const names=descendants(wb,'definedName').filter(el=>!attr(el,'name').startsWith('_xlnm.')).map(el=>({name:attr(el,'name'),scope:el.hasAttribute('localSheetId')?+attr(el,'localSheetId'):undefined,formula:decodeFormula(el.textContent.replace(/^=/,'')).slice(1)}));
    let index=+attr(firstTag(wb,'workbookView'),'activeTab');
    if(!sheets[index]||sheets[index].hidden)index=sheets.findIndex(s=>!s.hidden);
    if(index<0)throw Error('There are no visible sheets in this workbook.');
    const next={name,index,sheets,names};
    if(warnings.size)next.importWarnings=Array.from(warnings);
    return next;
  }finally{m?.free()}
}
// Keep structural parts in schema order. A few readers reject a valid element
// when it follows a later sibling (notably data validation and drawings).
const sheetTags=['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetCalcPr','sheetProtection','protectedRanges','scenarios','autoFilter','sortState','dataConsolidate','customSheetViews','mergeCells','phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
function sheetTag(xml,tag,attrs={}){
  const root=xml.documentElement;
  const after=Array.from(root.children).find(n=>sheetTags.indexOf(n.localName)>sheetTags.indexOf(tag));
  const el=xmlChild(root,tag,attrs);
  if(after)root.insertBefore(el,after);
  return el;
}
function newDocument(tag,ns=nsSheet){
  return document.implementation.createDocument(ns,tag);
}
function addRelationship(ctx,type,target,external=false){
  const root=ctx.rels.documentElement;
  const id='kh'+(root.childElementCount+1);
  xmlChild(root,'Relationship',{Id:id,Type:nsRel+'/'+type,Target:target,TargetMode:external?'External':undefined});
  return id;
}
function contentType(xml,part,type){
  xmlChild(xml.documentElement,'Override',{PartName:'/'+part,ContentType:'application/vnd.openxmlformats-officedocument.'+type+'+xml'});
}
function writeNotes(ctx){
  const {s,i,types,files,xml}=ctx;
  const entries=Object.entries(s.notes||{});
  if(!entries.length)return;
  const doc=newDocument('comments'),root=doc.documentElement;
  xmlChild(xmlChild(root,'authors'),'author',{},'Khartoum');
  const list=xmlChild(root,'commentList');
  const path='xl/comments'+(i+1)+'.xml',part='xl/drawings/vmlDrawing'+(i+1)+'.vml';
  let vml='<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'+
    '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
  entries.forEach(([addr,text],n)=>{
    const comment=xmlChild(list,'comment',{ref:addr,authorId:0});
    const run=xmlChild(xmlChild(comment,'text'),'r');xmlChild(run,'t',{},text);
    const [x,y]=position(addr);
    vml+='<v:shape id="_x0000_s'+(1025+n)+'" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:1pt;width:128pt;height:78pt;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">'+
    '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox inset="3.65pt,3.65pt,3.65pt,3.65pt" style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox>'+
    '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>'+[x,15,y,2,Math.min(maxCols-1,x+3),15,Math.min(maxRows-1,y+4),4].join(', ')+'</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>'+y+'</x:Row><x:Column>'+x+'</x:Column></x:ClientData></v:shape>';
  });
  savePart(files,path,doc);files[part]=Iron.strToU8(vml+'</xml>');
  contentType(types,path,'spreadsheetml.comments');
  if(!descendants(types,'Default').some(el=>attr(el,'Extension')==='vml')){
    const tag=xmlChild(types.documentElement,'Default',{Extension:'vml',ContentType:'application/vnd.openxmlformats-officedocument.vmlDrawing'});
    types.documentElement.prepend(tag);
  }
  addRelationship(ctx,'comments','../'+path.slice(3));
  sheetTag(xml,'legacyDrawing',{'r:id':addRelationship(ctx,'vmlDrawing','../'+part.slice(3))});
}
function writeLinks(ctx){
  const entries=Object.entries(ctx.s.links||{}).filter(([_,link])=>linkAllowed(link));
  if(!entries.length)return;
  const links=firstTag(ctx.xml,'hyperlinks')||sheetTag(ctx.xml,'hyperlinks');
  for(const [ref,link] of entries){
    const attrs={ref,tooltip:link.tooltip};
    if(link.type==='Internal')attrs.location=link.location;
    else attrs['r:id']=addRelationship(ctx,'hyperlink',link.target,true);
    xmlChild(links,'hyperlink',attrs);
  }
}
function writeValidations(ctx){
  const {s,xml}=ctx;
  const rules=[...(s.validations||[])];
  const inline=new Map();
  for(const [addr,st] of Object.entries(s.styles)){
    if(!st.choices?.length||validationAt(...position(addr),s))continue;
    const key=JSON.stringify(st.choices);
    if(!inline.has(key))inline.set(key,{kind:'list',allowBlank:true,options:st.choices,refs:[]});
    inline.get(key).refs.push(addr);
  }
  rules.push(...inline.values());
  if(!rules.length)return;
  const node=sheetTag(xml,'dataValidations',{count:rules.length});
  for(const rule of rules){
    const type={checkbox:'list',list:'list',range:'list',whole:'whole',number:'decimal',date:'date',length:'textLength'}[rule.kind];
    const sqref=rule.refs?rule.refs.join(' '):selectionAddress(rule.range);
    const attrs={sqref,type,allowBlank:rule.allowBlank===false?0:1,showErrorMessage:1,errorTitle:'Check entry',error:rule.message?.slice(0,225)||'This value is outside the allowed range.'};
    let f1,f2;
    if(type==='list'){
      f1=rule.kind==='range'?rule.source.replace(/^=/,''):excelString(rule.kind==='checkbox'?'TRUE,FALSE':rule.options.join(','));
      if(rule.kind!=='range'&&f1.length>257)throw Error('Excel limits inline dropdowns to 255 characters. Use a source range for '+sqref.slice(0,24)+'.');
    }else{
      attrs.operator=rule.op;f1=rule.first;f2=rule.second;
    }
    const entry=xmlChild(node,'dataValidation',attrs);
    xmlChild(entry,'formula1',{},f1);
    if(f2!=null)xmlChild(entry,'formula2',{},f2);
  }
}
function prepareStyles(files){
  const doc=xmlPart(files,'xl/styles.xml'),fonts=firstTag(doc,'fonts'),borders=firstTag(doc,'borders'),xfs=firstTag(doc,'cellXfs');
  const fontIds=new Map(),borderIds=new Map(),xfIds=new Map();
  const remap=new Map();
  descendants(firstTag(doc,'numFmts'),'numFmt').forEach((fmt,i)=>{
    const id=attr(fmt,'numFmtId');
    remap.set(id,164+i);fmt.setAttribute('numFmtId',164+i);
  });
  for(const xf of descendants(doc,'xf')){
    const key=attr(xf,'numFmtId');
    if(remap.has(key))xf.setAttribute('numFmtId',remap.get(key));
  }
  function store(collection,node){
    const id=collection.childElementCount;
    collection.append(node);collection.setAttribute('count',id+1);return id;
  }
  function resolveFont(base,name){
    if(!name)return base;
    const key=JSON.stringify([base,name]);
    if(!fontIds.has(key)){
      const font=fonts.children[base].cloneNode(true);
      child(font,'scheme')?.remove();
      const el=child(font,'name')||xmlChild(font,'name');
      el.setAttribute('val',name);
      fontIds.set(key,store(fonts,font));
    }
    return fontIds.get(key);
  }
  function resolveBorder(edges){
    const key=JSON.stringify(edges);
    if(borderIds.has(key))return borderIds.get(key);
    const border=doc.createElementNS(nsSheet,'border');
    for(const side of ['left','right','top','bottom','diagonal']){
      const edge=edges[side],el=xmlChild(border,side,{style:edge?.style});
      if(edge)xmlChild(el,'color',{rgb:'FF'+colorRGB(edge.color||'#697d75').slice(1).toUpperCase()});
    }
    const id=store(borders,border);borderIds.set(key,id);return id;
  }
  const all=Object.fromEntries(['top','left','right','bottom'].map(k=>[k,{style:'thin',color:'#697d75'}]));
  function amend(cell,style){
    const base=+attr(cell,'s');
    if(!style.font&&!style.edges&&!style.border)return;
    const origin=xfs.children[base];
    const font=resolveFont(+attr(origin,'fontId'),style.font);
    const border=style.border||style.edges?resolveBorder(style.edges||all):+attr(origin,'borderId');
    const key=[base,font,border].join('/');
    if(!xfIds.has(key)){
      const xf=origin.cloneNode(true);
      xf.setAttribute('fontId',font);xf.setAttribute('borderId',border);
      if(style.font)xf.setAttribute('applyFont','1');
      if(style.edges||style.border)xf.setAttribute('applyBorder','1');
      xfIds.set(key,store(xfs,xf));
    }
    cell.setAttribute('s',xfIds.get(key));
  }
  return {doc,amend};
}
// Choose an initial printable size for cells without user-set dimensions.
// Sample only populated cells and preserve explicit Sheet/Excel widths.
function excelWidths(ctx){
  const {s,i}=ctx,widths={...s.widths},counts=new Map();
  const measure=document.createElement('canvas').getContext('2d');
  let remaining=12000;
  for(const [x,y] of entries(s)){
    if(s.widths?.[x]||counts.get(x)>=96)continue;
    if(--remaining<0)break;
    counts.set(x,(counts.get(x)||0)+1);
    const st=s.styles[ref(x,y)]||EMPTY_STYLE;
    if(st.wrap)continue;
    const val=model.getFormattedCellValue(i,y+1,x+1);
    const n=numberAt(x,y,val,i);
    const display=renderedValue(val,n,st);
    const text=(display||'').slice(0,100);
    measure.font=(st.bold?'bold ':'')+Math.max(14,(st.size||11)*4/3)+'px Arial';
    const pixels=measure.measureText(text).width;
    widths[x]=Math.max(widths[x]||0,x?126:160,Math.min(432,Math.ceil((pixels+22)*1.22)));
  }
  return widths;
}
function excelPageLayout(ctx){
  const {s,xml}=ctx;
  const prefs=printPreferences(s);
  const props=firstTag(xml,'sheetPr')||sheetTag(xml,'sheetPr');
  const fit=child(props,'pageSetUpPr')||xmlChild(props,'pageSetUpPr');
  fit.setAttribute('fitToPage',prefs.fit==='actual'?'0':'1');
  const fmt=firstTag(xml,'sheetFormatPr')||sheetTag(xml,'sheetFormatPr');
  fmt.setAttribute('defaultRowHeight',String(s.defaultHeight||19));
  fmt.setAttribute('defaultColWidth','14');
  const print=firstTag(xml,'printOptions')||sheetTag(xml,'printOptions');
  print.setAttribute('gridLines',prefs.grid?'1':'0');
  print.setAttribute('headings',prefs.headings?'1':'0');
  const margins=firstTag(xml,'pageMargins')||sheetTag(xml,'pageMargins');
  for(const [key,v] of Object.entries({left:.35,right:.35,top:.45,bottom:.45,header:.2,footer:.2}))margins.setAttribute(key,String(v));
  const setup=firstTag(xml,'pageSetup')||sheetTag(xml,'pageSetup');
  setup.setAttribute('orientation',prefs.orientation);
  setup.setAttribute('paperSize',prefs.paper==='Letter'?'1':'9');
  setup.setAttribute('fitToWidth',prefs.fit==='actual'?'0':'1');
  setup.setAttribute('fitToHeight',prefs.fit==='page'?'1':'0');
}
function writeRowSettings(ctx){
  const {s,xml,styles}=ctx;
  const data=firstTag(xml,'sheetData');
  let changed=false;
  const rowMap=new Map(Array.from(data.children,row=>[+attr(row,'r')-1,row]));
  function getRow(y){
    if(!rowMap.has(y)){
      changed=true;
      rowMap.set(y,xmlChild(data,'row',{r:y+1}));
    }
    return rowMap.get(y);
  }
  for(const [y,h] of Object.entries(s.heights||{})){
    const row=getRow(+y);
    row.setAttribute('ht',Math.round(h*75)/100);row.setAttribute('customHeight','1');
  }
  for(const y of s.hiddenRows||[])getRow(y).setAttribute('hidden','1');
  if(activeFilters(s).length){
    const rules=activeFilters(s);
    for(const [y,row] of rowMap){
      if(!y)continue;
      const matches=rules.every(rule=>{
        const v=model.getFormattedCellValue(ctx.i,y+1,rule.x+1);
        return filterAccepts(rule,v,numeric(v)?+v:null);
      });
      if(!matches)row.setAttribute('hidden','1');
    }
  }
  for(const [y,row] of rowMap){
    for(const c of row.children){
      const addr=attr(c,'r');if(!addr||!s.styles[addr])continue;
      styles.amend(c,s.styles[addr]);
    }
  }
  if(changed)data.replaceChildren(...Array.from(rowMap.keys()).sort((a,b)=>a-b).map(y=>rowMap.get(y)));
  {
    firstTag(xml,'cols')?.remove();
    const widths=excelWidths(ctx),hidden=new Set(s.hiddenCols||[]),ids=new Set([...Object.keys(widths).map(Number),...hidden]);
    if(ids.size){
      const cols=sheetTag(xml,'cols');
      for(const x of Array.from(ids).sort((a,b)=>a-b)){
        xmlChild(cols,'col',{min:x+1,max:x+1,width:widths[x]?+(widths[x]/9).toFixed(4):10,customWidth:1,hidden:hidden.has(x)?1:undefined});
      }
    }
  }
  if(s.merges?.length){
    const merges=sheetTag(xml,'mergeCells',{count:s.merges.length});
    for(const range of s.merges)xmlChild(merges,'mergeCell',{ref:selectionAddress(range)});
  }
  if(s.tabColor){
    const pr=firstTag(xml,'sheetPr')||sheetTag(xml,'sheetPr');
    xmlChild(pr,'tabColor',{rgb:'FF'+s.tabColor.slice(-6)});
  }
}
function writeFilters(ctx){
  const {xml,s}=ctx,rules=activeFilters(s);
  if(!s.autoFilter&&!rules.length)return;
  const size=usedBounds(s);
  const range=s.autoFilter||[0,0,Math.max(size.x,...rules.map(rule=>rule.x)),size.y];
  const node=sheetTag(xml,'autoFilter',{ref:selectionAddress(range)});
  for(const rule of rules){
    const colId=rule.x-range[0];if(colId<0||rule.x>range[2])continue;
    const column=xmlChild(node,'filterColumn',{colId});
    if(rule.include||rule.op==='empty'){
      const values=rule.include||[''],filters=xmlChild(column,'filters',{blank:values.includes('')?1:undefined});
      for(const value of values)if(value!=='')xmlChild(filters,'filter',{val:value});
    }else{
      const op=({gt:'greaterThan',lt:'lessThan',not:'notEqual',filled:'notEqual'})[rule.op]||'equal';
      const text=String(rule.text||'').replace(/[~?*]/g,'~$&');
      const value=rule.op==='filled'?'':!rule.op||['not','contains'].includes(rule.op)?'*'+text+'*':text;
      xmlChild(xmlChild(column,'customFilters'),'customFilter',{operator:op,val:value});
    }
  }
}
function freezeExcelCells(xml){
  for(const cell of descendants(xml,'c')){
    child(cell,'f')?.remove();
    cell.removeAttribute('cm');
    if(attr(cell,'t')==='str'){
      const text=child(cell,'v')?.textContent??'';
      cell.replaceChildren();cell.setAttribute('t','inlineStr');
      const t=xmlChild(xmlChild(cell,'is'),'t',{},text);
      if(text!==text.trim())t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
    }
  }
}
function finishExcel(bytes,valuesOnly=false){
  const files=Iron.unzipSync(bytes),styles=prepareStyles(files);
  const types=xmlPart(files,'[Content_Types].xml'),wb=xmlPart(files,'xl/workbook.xml');
  const sheets=descendants(wb,'sheet');
  const calc=firstTag(wb,'calcPr')||xmlChild(wb.documentElement,'calcPr');
  calc.setAttribute('fullCalcOnLoad',valuesOnly?'0':'1');
  if(valuesOnly)for(const name of descendants(wb,'definedName')){
    if(name.textContent.includes('('))name.remove();
  }
  const bookView=firstTag(wb,'workbookView');bookView?.setAttribute('activeTab',book.index);
  book.sheets.forEach((s,i)=>{
    const path='xl/worksheets/sheet'+(i+1)+'.xml';
    const xml=xmlPart(files,path),rels=xmlPart(files,relFile(path),false)||newDocument('Relationships',nsPackage);
    const ctx={s,i,xml,rels,styles,types,files};
    if(s.hidden)sheets[i].setAttribute('state',s.hidden==='veryHidden'?'veryHidden':'hidden');
    const view=firstTag(xml,'sheetView');
    if(view){
      view.setAttribute('showGridLines',s.hideGrid?'0':'1');
      view.setAttribute('tabSelected',book.index===i?'1':'0');
    }
    writeRowSettings(ctx);writeValidations(ctx);writeFilters(ctx);writeNotes(ctx);writeLinks(ctx);excelPageLayout(ctx);writeExcelCharts(ctx);
    if(valuesOnly)freezeExcelCells(xml);
    savePart(files,path,xml);
    if(rels.documentElement.childElementCount)savePart(files,relFile(path),rels);
  });
  savePart(files,'xl/styles.xml',styles.doc);
  savePart(files,'xl/workbook.xml',wb);
  savePart(files,'[Content_Types].xml',types);
  return Iron.zipSync(files,{level:5});
}
function excelBytes(valuesOnly=false){
  const m=freshModel();
  try{
    m.pauseEvaluation();
    book.sheets.forEach((s,i)=>writeStyles(m,s,i));
    m.resumeEvaluation();m.evaluate();
    return finishExcel(m.toXlsx(),valuesOnly);
  }finally{m.free()}
}
function excelDownload(valuesOnly=false){
  download(book.name+(valuesOnly?' - values':'')+'.xlsx',excelBytes(valuesOnly),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}

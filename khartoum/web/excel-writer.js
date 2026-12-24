"use strict";
// The package is assembled from authored formulas and Blood's typed cache.
// Worksheet relationships, drawings and optional parts live in excel.js.
function excelRGB(value){
  if(!value)return undefined;
  return 'FF'+colorRGB(value).slice(1).toUpperCase();
}
function excelStyles(){
  const doc=newDocument('styleSheet'),root=doc.documentElement;
  const collection=name=>xmlChild(root,name,{count:0});
  const formats=collection('numFmts'),fonts=collection('fonts'),fills=collection('fills'),borders=collection('borders');
  const bases=collection('cellStyleXfs'),xfs=collection('cellXfs'),names=collection('cellStyles'),dxfs=collection('dxfs');
  function add(parent,tag,attrs){
    parent.setAttribute('count',parent.childElementCount+1);
    return xmlChild(parent,tag,attrs);
  }
  const indexes=new Map();
  function store(parent,key,write){
    let cache=indexes.get(parent);
    if(!cache){cache=new Map();indexes.set(parent,cache)}
    const hash=JSON.stringify(key);
    if(!cache.has(hash)){cache.set(hash,parent.childElementCount);write()}
    return cache.get(hash);
  }
  function font(parent,st,dxf=false){
    const el=dxf?xmlChild(parent,'font'):add(parent,'font');
    if(st.bold)xmlChild(el,'b');
    if(st.italic)xmlChild(el,'i');
    if(st.underline)xmlChild(el,'u');
    if(st.strike)xmlChild(el,'strike');
    if(st.size||!dxf)xmlChild(el,'sz',{val:st.size||12});
    if(st.color)xmlChild(el,'color',{rgb:excelRGB(st.color)});
    if(st.font||!dxf)xmlChild(el,'name',{val:st.font||'Inter'});
  }
  function fill(parent,bg,dxf=false){
    const pattern=xmlChild(dxf?xmlChild(parent,'fill'):add(parent,'fill'),'patternFill',{patternType:'solid'});
    xmlChild(pattern,'fgColor',{rgb:excelRGB(bg)});
    xmlChild(pattern,'bgColor',dxf?{rgb:excelRGB(bg)}:{indexed:64});
  }
  const all=Object.fromEntries(['top','left','right','bottom'].map(k=>[k,{style:'thin',color:'#697d75'}]));
  function border(edges){
    const node=add(borders,'border');
    for(const side of ['left','right','top','bottom','diagonal']){
      const edge=edges?.[side],part=xmlChild(node,side,{style:edge?.style});
      if(edge)xmlChild(part,'color',{rgb:excelRGB(edge.color||'#697d75')});
    }
  }
  for(const patternType of ['none','gray125'])xmlChild(add(fills,'fill'),'patternFill',{patternType});
  add(bases,'xf',{numFmtId:0,fontId:0,fillId:0,borderId:0});
  add(names,'cellStyle',{name:'Normal',xfId:0,builtinId:0});
  function style(st){
    const fmt=decimalFormat(st),edges=st.edges||(st.border?all:null);
    const numFmtId=fmt?164+store(formats,fmt,()=>add(formats,'numFmt',{numFmtId:164+formats.childElementCount,formatCode:fmt})):0;
    const fontId=store(fonts,[st.font,st.size,st.bold,st.italic,st.underline,st.strike,st.color],()=>font(fonts,st));
    const fillId=st.bg?store(fills,st.bg,()=>fill(fills,st.bg)):0;
    const borderId=store(borders,edges,()=>border(edges));
    const alignment=st.align||st.vertical||st.wrap;
    return store(xfs,[numFmtId,fontId,fillId,borderId,st.align,st.vertical,st.wrap],()=>{
      const xf=add(xfs,'xf',{numFmtId,fontId,fillId,borderId,xfId:0,
        applyNumberFormat:numFmtId?1:null,applyFont:fontId?1:null,
        applyFill:fillId?1:null,applyBorder:borderId?1:null,applyAlignment:alignment?1:null});
      if(alignment)xmlChild(xf,'alignment',{horizontal:st.align,vertical:st.vertical,wrapText:st.wrap?1:null});
    });
  }
  function differential(format){
    if(!format)return;
    return store(dxfs,format,()=>{
      const dxf=add(dxfs,'dxf'),f=format.font;
      if(f)font(dxf,{bold:f.b,italic:f.i,underline:f.u,strike:f.strike,color:f.color},true);
      if(format.fill?.color)fill(dxf,format.fill.color,true);
    });
  }
  style(EMPTY_STYLE);
  return {doc,style,differential};
}
// OOXML escaping is separate from quoting a literal in an Excel formula.
function escapeExcelText(text){
  return text.replace(/_x[0-9a-f]{4}_/gi,m=>'_x005F_'+m.slice(1))
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,c=>'_x'+c.charCodeAt(0).toString(16).padStart(4,'0')+'_');
}
function readExcelString(text){
  return text.replace(/_x([0-9a-f]{4})_/gi,(_,code)=>String.fromCharCode(parseInt(code,16)));
}
const futureExcelFunctions=new Set(('BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK LAMBDA LET MAKEARRAY MAP REDUCE SCAN SEQUENCE SORT SORTBY TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNIQUE VSTACK WRAPCOLS WRAPROWS XLOOKUP XMATCH IFS SWITCH MAXIFS MINIFS CONCAT IFNA ISFORMULA FORMULATEXT REGEXTEST REGEXREPLACE REGEXEXTRACT').split(' '));
function encodeFormula(formula){
  return formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[a-z_][\w.]*(?=\s*\()/gi,id=>{
    const name=id.toUpperCase();
    if(!futureExcelFunctions.has(name))return id;
    return (name==='SORT'||name==='FILTER'?'_xlfn._xlws.':'_xlfn.')+name;
  });
}
function excelCacheCell(ctx,row,key,valuesOnly){
  const {i,s,styles}=ctx,y=Math.floor(key/maxCols),x=key%maxCols,addr=ref(x,y);
  const computed=model.getCell(i,y+1,x+1);
  const input=model.getCellContent(i,y+1,x+1);
  const formula=!valuesOnly&&input.startsWith('=');
  let st=s.styles[addr]||EMPTY_STYLE;
  if(computed?.type===1&&!decimalFormat(st)&&computed.formatted!==computed.text){
    const fmt=computed.formatted;
    const format=fmt.includes('$')?'currency':fmt.includes('%')?'percent':fmt.includes('/')?fmt.includes(':')?'datetime':'date':fmt.includes(':')?'time':null;
    if(format)st={...st,format};
  }
  const index=st===EMPTY_STYLE?0:styles.style(st);
  const c=xmlChild(row,'c',{r:addr,s:index||undefined});
  if(!computed)return;
  if(formula){
    const shape=computed.array?.DynamicAnchor;
    if(shape){ctx.spills=true;c.setAttribute('cm','1')}
    const opts=shape?{t:'array',ref:addr+':'+ref(x+shape[0]-1,y+shape[1]-1)}:{};
    xmlChild(c,'f',opts,encodeFormula(input.slice(1)));
  }
  const {type,text}=computed;
  if(type===2&&!formula){
    c.setAttribute('t','inlineStr');
    const t=xmlChild(xmlChild(c,'is'),'t',{},escapeExcelText(text));
    if(text!==text.trim())t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
  }else{
    if(type!==1)c.setAttribute('t',type===4?'b':type===16?'e':'str');
    xmlChild(c,'v',{},type===4?(text==='TRUE'?1:0):type===2?escapeExcelText(text):text);
  }
}
function writeExcelSheet(ctx,valuesOnly){
  const {s,i,xml}=ctx,view=xmlChild(sheetTag(xml,'sheetViews'),'sheetView',
    {workbookViewId:0,showGridLines:s.hideGrid?0:1,tabSelected:book.index===i?1:0});
  const x=s.freezeCols||0,y=s.freezeRows||(s.freeze?1:0);
  if(x||y)xmlChild(view,'pane',{xSplit:x||null,ySplit:y||null,topLeftCell:ref(x,y),
    activePane:x&&y?'bottomRight':x?'topRight':'bottomLeft',state:'frozen'});
  const keys=new Set(model.results[i].cells.keys());
  for(const addr of Object.keys(s.styles)){
    const [x,y]=position(addr);keys.add(y*maxCols+x);
  }
  const data=sheetTag(xml,'sheetData');
  let row,last=-1;
  for(const key of Array.from(keys).sort((a,b)=>a-b)){
    const y=Math.floor(key/maxCols);
    if(y!==last){last=y;row=xmlChild(data,'row',{r:y+1})}
    excelCacheCell(ctx,row,key,valuesOnly);
  }
  writeRowSettings(ctx);writeValidations(ctx);writeFilters(ctx);writeNotes(ctx);
  writeLinks(ctx);excelPageLayout(ctx);writeExcelCharts(ctx);writeExcelRules(ctx);
}
function writeSpillMetadata(files,types,rels){
  const doc=newDocument('metadata'),root=doc.documentElement;
  const options={name:'XLDAPR',minSupportedVersion:120000,copy:1,pasteAll:1,pasteValues:1,merge:1,
    splitFirst:1,rowColShift:1,clearFormats:1,clearComments:1,assign:1,coerce:1,cellMeta:1};
  xmlChild(xmlChild(root,'metadataTypes',{count:1}),'metadataType',options);
  const future=xmlChild(root,'futureMetadata',{name:'XLDAPR',count:1});
  const ext=xmlChild(xmlChild(xmlChild(future,'bk'),'extLst'),'ext',{uri:'{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}'});
  const props=doc.createElementNS('http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray','xda:dynamicArrayProperties');
  props.setAttribute('fDynamic','1');props.setAttribute('fCollapsed','0');ext.append(props);
  xmlChild(xmlChild(xmlChild(root,'cellMetadata',{count:1}),'bk'),'rc',{t:1,v:0});
  savePart(files,'xl/metadata.xml',doc);
  contentType(types,'xl/metadata.xml','spreadsheetml.sheetMetadata');
  addRelationship({rels},'sheetMetadata','metadata.xml');
}
function excelBytes(valuesOnly=false){
  const files={},styles=excelStyles();
  const types=newDocument('Types','http://schemas.openxmlformats.org/package/2006/content-types');
  xmlChild(types.documentElement,'Default',{Extension:'rels',ContentType:'application/vnd.openxmlformats-package.relationships+xml'});
  xmlChild(types.documentElement,'Default',{Extension:'xml',ContentType:'application/xml'});
  const rootRels=newDocument('Relationships',nsPackage);
  addRelationship({rels:rootRels},'officeDocument','xl/workbook.xml');
  savePart(files,'_rels/.rels',rootRels);
  const wb=newDocument('workbook'),root=wb.documentElement,rels=newDocument('Relationships',nsPackage);
  contentType(types,'xl/workbook.xml','spreadsheetml.sheet.main');
  xmlChild(xmlChild(root,'bookViews'),'workbookView',{activeTab:book.index});
  const sheets=xmlChild(root,'sheets');
  let spills=false;
  book.sheets.forEach((s,i)=>{
    const path='xl/worksheets/sheet'+(i+1)+'.xml';
    const id=addRelationship({rels},'worksheet',path.slice(3));
    xmlChild(sheets,'sheet',{name:s.name,sheetId:i+1,'r:id':id,state:s.hidden?s.hidden==='veryHidden'?'veryHidden':'hidden':null});
    const ctx={s,i,xml:newDocument('worksheet'),rels:newDocument('Relationships',nsPackage),files,types,styles};
    writeExcelSheet(ctx,valuesOnly);
    spills||=!!ctx.spills;
    contentType(types,path,'spreadsheetml.worksheet');
    savePart(files,path,ctx.xml);
    if(ctx.rels.documentElement.childElementCount)savePart(files,relFile(path),ctx.rels);
  });
  const names=model.getDefinedNameList().filter(n=>!valuesOnly||!n.formula.includes('('));
  if(names.length){
    const node=xmlChild(root,'definedNames');
    for(const n of names)xmlChild(node,'definedName',{name:n.name,localSheetId:n.scope},encodeFormula(n.formula));
  }
  xmlChild(root,'calcPr',{calcId:191029,fullCalcOnLoad:valuesOnly?0:1});
  if(spills)writeSpillMetadata(files,types,rels);
  addRelationship({rels},'styles','styles.xml');
  contentType(types,'xl/styles.xml','spreadsheetml.styles');
  savePart(files,'xl/styles.xml',styles.doc);
  savePart(files,'xl/workbook.xml',wb);
  savePart(files,'xl/_rels/workbook.xml.rels',rels);
  savePart(files,'[Content_Types].xml',types);
  return Codec.zipSync(files,{level:5});
}

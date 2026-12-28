"use strict";
// Read the Open XML parts directly. The original cell tag distinguishes
// literal text from user-entered formulas, spill caches and styled blanks.
const nsSheet='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const nsRel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const nsStrictRel='http://purl.oclc.org/ooxml/officeDocument/relationships';
const relAttr=(node,key='id')=>node?.getAttributeNS(nsRel,key)??node?.getAttributeNS(nsStrictRel,key);
const nsPackage='http://schemas.openxmlformats.org/package/2006/relationships';
const attr=(node,name)=>node?.getAttribute(name)??'';
const flag=(node,name)=>['1','true'].includes(attr(node,name));
// In the headless and file-batch readers, getElementsByTagNameNS walks
// the entire worksheet in JavaScript for every query. Build one snapshot
// of the document, in DOM order, just for the read-only import phase.
// Native browser documents and all mutable writer documents stay live.
const importTagIndex=new WeakMap();
function indexSheetTags(doc){
  const index=new Map();
  let node=doc.firstChild;
  while(node){
    if(node.nodeType===1){
      const name=node.localName;
      let items=index.get(name);
      if(!items)index.set(name,items=[]);
      items.push(node);
    }
    if(node.firstChild){node=node.firstChild;continue}
    while(node!==doc&&!node.nextSibling)node=node.parentNode;
    if(node===doc)break;
    node=node.nextSibling;
  }
  importTagIndex.set(doc,index);
}
function descendants(node,name){
  if(!node)return [];
  const index=importTagIndex.get(node);
  if(index&&name!=='*')return index.get(name)?.slice()||[];
  return Array.from(node.getElementsByTagNameNS('*',name));
}
function firstTag(node,name){
  const index=importTagIndex.get(node);
  if(index&&name!=='*')return index.get(name)?.[0];
  return node?.getElementsByTagNameNS('*',name)[0];
}
const childrenNamed=(node,name)=>node?Array.from(node.children).filter(el=>el.localName===name):[];
function child(node,name){
  for(let el=node?.firstChild;el;el=el.nextSibling)if(el.nodeType===1&&el.localName===name)return el;
}
function xmlPart(files,path,required=true,worksheet=false){
  if(!files[path]){
    if(!required)return null;
    throw Error('Missing Excel workbook part '+path+'.');
  }
  const text=Codec.strFromU8(files[path]);
  if(/<!DOCTYPE|<!ENTITY/i.test(text))throw Error('Unsupported XML declaration in '+path);
  const xml=new DOMParser().parseFromString(text,'application/xml');
  if(worksheet&&typeof xml.querySelectorAll!=='function')indexSheetTags(xml);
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
  files[path]=Codec.strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'+new XMLSerializer().serializeToString(doc.documentElement));
}
function unpackWorkbook(bytes,warnings=new Set()){
  if(bytes.length>64*1024*1024)throw Error('Excel file is larger than 64 MB.');
  let size=0,parts=0;
  const files=Codec.unzipSync(bytes,{filter(item){
    const name=item.name;
    const custom=/^customXml\/item\d+\.xml$/.test(name)&&item.originalSize<=2097152;
    if((!custom&&!/^(xl\/|_rels\/|docProps\/|\[Content_Types\]\.xml)/.test(name))||name.split('/').includes('..')||name.endsWith('/'))return false;
    // Omit executable and embedded content before inflation, including
    // in a workbook with a misleading .xlsx suffix.
    if(/(?:^|\/)vba(?:project|data)[^/]*\.(?:bin|xml)$/i.test(name)){warnings.add('VBA macros');return false}
    if(/^xl\/(?:activeX|embeddings)\//i.test(name)){warnings.add('controls and embedded objects');return false}
    if(/^xl\/(?:macrosheets|dialogsheets)\//i.test(name)){warnings.add('macro and dialog sheets');return false}
    size+=item.originalSize;
    if(++parts>8192||size>128*1024*1024||item.originalSize>64*1024*1024)throw Error('This workbook expands beyond the local import limit.');
    return true;
  }});
  if(!files['xl/workbook.xml'])throw Error('Select an Excel Open XML workbook or template.');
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
  return /^(?:[=+@'\-\d.$%\s]|true$|false$|#(?:N\/A|VALUE!|REF!|NAME\?|DIV\/0!|NUM!|NULL!|FIELD!|SPILL!|CALC!|BLOCKED!|CONNECT!|UNKNOWN!|BUSY!|GETTING_DATA))/i.test(value)||value.trimEnd()!==value?"'"+value:value;
}
// Inline/shared strings preserve the distinction between an explicit
// empty text value and a missing cell, including in query fingerprints.
function storedExcelText(value){return value===''?"'":excelLiteral(value)}
function decodeFormula(text){
  // Keep names that occur inside a literal ("_xlfn." can itself be a value).
  const formula='='+mapStructured(excelIntersections(text,false),localTableSelector,part=>part.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\p{L}\p{N}_.])(?:_xlfn\.|_xlws\.|_xlpm\.|_xleta\.|_xlnm\.(?=(?:Database|Criteria|Extract)(?![\p{L}\p{N}_.])))+/giu,p=>p.startsWith('_')?'':p));
  if(!/_xlop\./i.test(formula))return formula;
  let result='',pos=0;
  for(const {word,parameter,i,end} of formulaWords(formula)){
    if(!parameter||!/^_xlop\./i.test(word))continue;
    result+=formula.slice(pos,i)+'['+word.slice(6)+']';pos=end;
  }
  return result+formula.slice(pos);
}
function themeColors(files){
  const theme=firstTag(xmlPart(files,'xl/theme/theme1.xml',false),'clrScheme');
  const defaults=['FFFFFF','000000','EEECE1','1F497D','4F81BD','C0504D','9BBB59','8064A2','4BACC6','F79646','0000FF','800080'];
  return ['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'].map((name,i)=>{
    const el=child(theme,name)?.children[0];
    return '#'+(attr(el,'lastClr')||attr(el,'val')||defaults[i]);
  });
}
function colorValue(theme,c){
  if(!c)return;
  let value=c;
  if(Array.isArray(c)){
    const [id,tint]=c;
    value=theme[id];
    if(value&&tint)value='#'+value.slice(1).match(/../g).map(hex=>{
      const n=parseInt(hex,16);
      return Math.round(tint>0?n+(255-n)*tint:n*(1+tint)).toString(16).padStart(2,'0');
    }).join('');
  }
  return /^#[a-f0-9]{6}$/i.test(value)?value:undefined;
}
function publicStyle(theme,st){
  const result={},f=st.font;
  if(st.locked!=null)result.locked=st.locked;
  if(st.hideFormula)result.hideFormula=true;
  if(st.checkbox)result.checkbox=true;
  if(f.b)result.bold=true;if(f.i)result.italic=true;if(f.u)result.underline=runUnderline.includes(f.u)&&f.u!=='single'?f.u:true;if(f.strike)result.strike=true;
  if(f.sz&&f.sz!==12)result.size=f.sz;
  if(f.name&&f.name!=='Inter')result.font=f.name;
  if(f.color)result.color=colorValue(theme,f.color);
  if(st.fill?.pattern){
    result.fillPattern=st.fill.pattern;
    result.patternColor=colorValue(theme,st.fill.color)||'#000000';
    result.bg=colorValue(theme,st.fill.background)||'#ffffff';
  }else if(st.fill?.color)result.bg=colorValue(theme,st.fill.color);
  const align=st.alignment;
  if(align?.horizontal&&align.horizontal!=='general')result.align=align.horizontal;
  if(align?.vertical)result.vertical=align.vertical;
  if(align?.wrap_text)result.wrap=true;
  if(align?.shrink)result.shrink=true;
  if(align?.indent>0)result.indent=Math.min(255,Math.floor(align.indent));
  if(align?.direction===1||align?.direction===2)result.direction=align.direction===1?'ltr':'rtl';
  if(align?.rotation===255)result.rotation=255;
  else if(Number.isInteger(align?.rotation)&&align.rotation>0&&align.rotation<=180)
    result.rotation=align.rotation>90?90-align.rotation:align.rotation;
  for(const side of ['left','right','top','bottom']){
    const edge=st.border?.[side];if(!edge?.style)continue;
    (result.edges??={})[side]={style:edge.style,color:colorValue(theme,edge.color)};
  }
  if(st.border?.diagonal){
    const {up,down,style,color}=st.border.diagonal;
    (result.edges??={}).diagonal={up,down,style,color:colorValue(theme,color)};
  }
  return publicNumberFormat(st.num_fmt,result);
}
function publicNumberFormat(fmt,result={}){
  if(fmt&&fmt.toLowerCase()!=='general'){
    result.numFmt=fmt;
    result.format=fmt==='@'?'text':fmt.includes('%')?'percent':fmt.includes('$')?'currency':Codec.SSF.is_date(fmt)?'date':fmt.includes('0.00')?'number':'custom';
  }
  return result;
}
function rawStyles(files,theme,checks,warnings=new Set()){
  const doc=xmlPart(files,'xl/styles.xml',false);
  const formats=new Map(descendants(doc,'numFmt').map(el=>[+attr(el,'numFmtId'),attr(el,'formatCode')]));
  const fonts=childrenNamed(firstTag(doc,'fonts'),'font'),fills=childrenNamed(firstTag(doc,'fills'),'fill'),borders=childrenNamed(firstTag(doc,'borders'),'border');
  if(theme)theme.indexed=childrenNamed(firstTag(doc,'indexedColors'),'rgbColor').map(el=>attr(el,'rgb').slice(-6));
  const color=el=>{
    if(!el)return;
    const rgb=attr(el,'rgb');
    if(rgb)return '#'+rgb.slice(-6);
    if(el.hasAttribute('theme'))return [+attr(el,'theme'),+attr(el,'tint')];
    if(el.hasAttribute('indexed')){
      const i=+attr(el,'indexed'),rgb=theme?.indexed?.[i]||defaultIndexedColors[i];
      if(rgb)return '#'+rgb;
    }
  };
  const yes=(el,tag)=>!!child(el,tag)&&!['false','0','none'].includes(attr(child(el,tag),'val'));
  const refs=readStyleReferences(doc,xf=>{
    const f=fonts[+attr(xf,'fontId')],fill=fills[+attr(xf,'fillId')],b=borders[+attr(xf,'borderId')],alignment=child(xf,'alignment'),id=+attr(xf,'numFmtId');
    const st={font:{name:attr(child(f,'name'),'val'),sz:+attr(child(f,'sz'),'val'),b:yes(f,'b'),u:yes(f,'u')&&(attr(child(f,'u'),'val')||true),i:yes(f,'i'),strike:yes(f,'strike'),color:color(child(f,'color'))},
      fill:{color:color(firstTag(fill,'fgColor'))},border:{},num_fmt:formats.get(id)||Codec.SSF._table[id]||'general'};
    for(const side of ['left','right','top','bottom']){
      const edge=child(b,side);
      if(attr(edge,'style'))st.border[side]={style:attr(edge,'style'),color:color(child(edge,'color'))};
    }
    const diag=child(b,'diagonal'),up=flag(b,'diagonalUp'),down=flag(b,'diagonalDown');
    if(attr(diag,'style')&&(up||down))st.border.diagonal={up,down,style:attr(diag,'style'),color:color(child(diag,'color'))};
    const pattern=attr(child(fill,'patternFill'),'patternType');
    if(pattern&&fillPatterns.some(([k])=>k===pattern)){
      st.fill.pattern=pattern;st.fill.background=color(firstTag(fill,'bgColor'));
    }
    readLockStyle(xf,st);
    if(hasCheckStyle(xf,checks,'xfComplement'))st.checkbox=true;
    if(alignment)st.alignment={horizontal:attr(alignment,'horizontal'),vertical:attr(alignment,'vertical'),wrap_text:flag(alignment,'wrapText'),
      indent:+attr(alignment,'indent'),shrink:flag(alignment,'shrinkToFit'),rotation:+attr(alignment,'textRotation'),direction:+attr(alignment,'readingOrder')};
    return publicStyle(theme,st);
  },warnings);
  return {...refs,numberFormats:formats};
}
function linkAllowed(link){
  if(!link)return false;
  if(link.type==='Internal')return typeof link.location==='string'&&link.location.length<500;
  if(link.type!=='External'||typeof link.target!=='string')return false;
  try{return ['http:','https:','mailto:'].includes(new URL(link.target).protocol)}catch{return false}
}
function importLinks(files,xml,rels,s,warnings){
  for(const el of descendants(xml,'hyperlink')){
    const id=relAttr(el),location=attr(el,'location');
    const link=location&&!id?{type:'Internal',location}:{type:'External',target:rels.get(id)?.target};
    if(!linkAllowed(link)){warnings.add('unavailable links');continue}
    link.tooltip=attr(el,'tooltip')||null;
    const addr=attr(el,'ref').split(':')[0];
    (s.links??={})[addr]=link;
  }
}
function readPrintOptions(s,root){
  const setup=child(root,'pageSetup'),printing=child(root,'printOptions');
  if(setup||printing){
    const orientation=attr(setup,'orientation');
    s.print={
      ...(["portrait","landscape"].includes(orientation)?{orientation}:{}),
      paper:attr(setup,'paperSize')==="1"?"Letter":"A4",
      fit:attr(setup,'fitToWidth')==='0'?'actual':attr(setup,'fitToHeight')==='1'?'page':'width',
      grid:flag(printing,'gridLines'),headings:flag(printing,'headings')
    };
  }
}
function readDimensions(s,xml){
  const view=child(child(xml.documentElement,'sheetViews'),'sheetView'),pane=child(view,'pane');
  readPrintOptions(s,xml.documentElement);
  // A split is a distance in the window, so changing the workbook defaults
  // also changes which rows and columns fit before the divider.
  const fmt=child(xml.documentElement,'sheetFormatPr');
  if(!s.chartSheet){
    const defaults=s.excelGrid={};
    for(const k of ['baseColWidth','defaultColWidth','defaultRowHeight']){
      const value=+attr(fmt,k);
      if(Number.isFinite(value)&&value>0&&(k!=='baseColWidth'||Number.isInteger(value)))defaults[k]=value;
    }
    if(flag(fmt,'customHeight'))defaults.customHeight=true;
  }
  if(['frozen','frozenSplit'].includes(attr(pane,'state'))){
    s.freezeCols=+attr(pane,'xSplit');s.freezeRows=+attr(pane,'ySplit');
  }else if(pane&&!s.chartSheet){
    const split=readSplit(view,pane);if(split)s.split=split;
  }
  s.hideGrid=['0','false'].includes(attr(view,'showGridLines'));
  if(flag(view,'tabSelected'))s.tabSelected=true;
  const zoom=+attr(view,'zoomScale');
  if(Number.isInteger(zoom)&&zoom>=10&&zoom<=400&&zoom!==100)s.zoom=zoom;
  const normal=+attr(view,'zoomScaleNormal'),preview=+attr(view,'zoomScaleSheetLayoutView');
  if(Number.isInteger(preview)&&preview>=10&&preview<=400)s.breakZoom=preview;
  if(!s.chartSheet&&attr(view,'view')==='pageBreakPreview'){
    s.pageBreakPreview=true;
    s.normalZoom=Number.isInteger(normal)&&normal>=10&&normal<=400?normal:100;
    // The current view's zoomScale defaults to 100 in SpreadsheetML.
    // A fresh switch to Page Break Preview uses the UI's own initial zoom.
  }
  if(view?.hasAttribute('showZeros')&&!flag(view,'showZeros'))s.hideZeros=true;
  if(flag(view,'showFormulas'))s.showFormulas=true;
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
  const auto=child(xml.documentElement,'autoFilter');
  if(auto&&attr(auto,'ref'))s.autoFilter=rangeOf(attr(auto,'ref'));
}
function readSheetCells(s,xml,styles,strings,warnings,pictures,calculation,theme,snapshots){
  let lastY=-1,count=0;
  const prices=[];
  const arrayAudit=snapshots.audit&&excelArrayAudit(snapshots.audit,strings,pictures?.errors);
  const arrayRanges=[],shared=new Map(),empty=firstTag(xml,'tableParts')?new Set():null;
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
      // A cell with its own xf supersedes the column or row default,
      // including the implicit locked/visible bits of an ordinary style.
      const inherited=s.rowStyles?.[y]||s.columnStyles?.[x];
      if(inherited&&!c.hasAttribute('s')){
        // A stored cell without an xf and an explicit s="0" have different
        // behavior under a row or column default. Preserve that distinction.
        s.styles[ref(x,y)]={...structuredClone(inherited),implicitStyle:true};
      }else if(c.hasAttribute('s')&&(inherited?.locked!=null||inherited?.hideFormula)){
        s.styles[ref(x,y)]={...structuredClone(st),locked:st?.locked!==false,hideFormula:!!st?.hideFormula};
      }else if(styleId&&st&&Object.keys(st).length)s.styles[ref(x,y)]=structuredClone(st);
      // A custom xf containing only General can resolve to the empty style
      // too. Retain its explicit reset of the row or column number format.
      else if(c.hasAttribute('s')&&inherited)s.styles[ref(x,y)]={format:'general'};
      const type=attr(c,'t'),formula=child(c,'f');
      const value=(type==='e'&&pictures?.errors.get(+attr(c,'vm')))||child(c,'v')?.textContent||'';
      let text='',reading,runs,cachedChild=false;
      if(formula){
        if(calculation?.iterate)readIterationSeed(s,x,y,type,value,!!child(c,'v'));
        if(attr(formula,'t')==='dataTable'){
          const entry=readDataTable(s,formula,x,y,warnings);
          if(entry){text=whatIfFormula(entry);arrayRanges.push(whatIfBody(entry))}
          else text=type==='str'?excelLiteral(readExcelString(value)):value;
        }
        else if(formula.textContent){
          text=decodeFormula(formula.textContent);
          if(attr(formula,'t')==='shared')shared.set(attr(formula,'si'),{x,y,text});
          if(attr(formula,'t')==='array'&&attr(formula,'ref')){
            const area=rangeOf(attr(formula,'ref'));
            arrayRanges.push(area);
            if(arrayAudit&&area[0]===x&&area[1]===y)arrayAudit.start(area,!(+attr(c,'cm')>0));
            if(area[0]===x&&area[1]===y&&priceShape(text))prices.push({source:text,area,first:value});
          }
        }else if(!formula.hasAttribute('si')&&arrayRanges.some(p=>inRect(x,y,p)&&(x!==p[0]||y!==p[1]))){
          // Some Excel spills store an empty <f/> in every cached child.
          cachedChild=true;
          text=type==='str'?excelLiteral(readExcelString(value)):value;
        }else{
          const origin=shared.get(attr(formula,'si'));
          text=origin?translated(origin.text,x-origin.x,y-origin.y):'';
          if(!text){text=value;warnings.add('some shared formulas')}
        }
      }else if(c.hasAttribute('vm')&&pictures?.values.has(+attr(c,'vm'))){
        const image=pictures.values.get(+attr(c,'vm'));
        text=excelLiteral(image.alt||'Picture');
        (s.pictures??={})[ref(x,y)]=image.key;
      }else if(type==='inlineStr'||type==='s'){
        const inline=type==='inlineStr'?child(c,'is'):null;
        const data=type==='s'?(value!==''?strings[+value]:undefined):inline?richString(inline,warnings,theme):undefined;
        // A stored zero-length string is text. Keep it distinct from an
        // absent cell for ISBLANK, COUNTA, VALUE and subsequent exports.
        if(typeof data==='string')text=storedExcelText(data);
        else if(data){text=excelLiteral(data.text);reading=data.reading;runs=data.runs}
      }
      else if(type==='str')text=excelLiteral(readExcelString(value));
      else if(type==='b')text=['1','true'].includes(value)?'TRUE':'FALSE';
      else if(type==='d')text=value.replace(/Z$/i,'').replace(/T00:00:00(?:\.0+)?$/,'');
      else if(value)text=value;
      if(text)put(s,x,y,text);else empty?.add(y*maxCols+x);
      if(arrayAudit&&arrayRanges.length&&(!formula||cachedChild))arrayAudit.output(x,y,c);
      if(formula&&!cachedChild){
        if(snapshots.audit)collectExcelAnchor(snapshots.audit,x,y,c,strings,pictures?.errors);
        recordExcelArray(s,x,y,text,formula,c,warnings,snapshots.names);
      }
      if(reading)(s.readings??={})[ref(x,y)]=reading;
      if(runs)(s.runs??={})[ref(x,y)]=runs;
    }
  }
  if(arrayRanges.length){
    if(prices.length)readPrices(s,snapshots,prices);
    // Remove cached array children without allocating their entire rectangle.
    for(const [x,y,v] of entries(s)){
      if(!v.startsWith('=')&&arrayRanges.some(p=>inRect(x,y,p)&&(x!==p[0]||y!==p[1])))put(s,x,y,'');
    }
  }
  return empty;
}
function fromExcel(bytes,name,inspect=false){
  const warnings=new Set();
  const files=unpackWorkbook(bytes,warnings),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
  const sheetList=descendants(wb,'sheet');
  if(!sheetList.length||sheetList.length>maxSheets)throw Error('Expected 1 to '+maxSheets+' worksheets.');
  const meta=sheetList.map(tab=>{
    const id=relAttr(tab),rel=rels.get(id);
    if(!rel||rel.external)throw Error('Workbook sheet relationship is missing or external.');
    const skip=/^(?:xl(?:intl)?macrosheet|macrosheet|dialogsheet)$/i.test(rel.type);
    if(skip)warnings.add('macro and dialog sheets');
    else if(rel.type!=='chartsheet'&&rel.type!=='worksheet')throw Error('Unsupported Excel sheet type.');
    return {id:attr(tab,'sheetId'),shapes:new Map(),tables:new Map(),name:attr(tab,'name'),path:rel.target,skip,chartSheet:rel.type==='chartsheet',
      state:skip?'veryHidden':attr(tab,'state'),rels:skip?new Map():relationships(files,rel.target)};
  });
  const checks=checkboxFormats(files,rels,warnings);
  const theme=themeColors(files),{formats:styles,items:cellStyles,numberFormats}=rawStyles(files,theme,checks.xf,warnings);
  const strings=descendants(xmlPart(files,'xl/sharedStrings.xml',false),'si').map(n=>richString(n,warnings,theme));
  const date1904=flag(firstTag(wb,'workbookPr'),'date1904');
  const calculation=readCalculation(wb,warnings);
  const pictures=readPictureParts(files,rels,warnings);
  const reviewers=readExcelPeople(files,rels,warnings);
  const formats=readDifferentialStyles(files,theme,checks.dxf);
  const chartNames=new Map(descendants(wb,'definedName').filter(n=>/^_xlchart\./i.test(attr(n,'name')))
    .map(n=>[attr(n,'name').toUpperCase(),n.textContent.replace(/^=/,'')]));
  const views=readCustomWorkbook(wb,meta,warnings);
  const deferred={calculation,sheets:[]},snapshots={used:0,saved:new Map(),conflicts:new Set()};
  snapshots.names=new Set(descendants(wb,'definedName').map(el=>attr(el,'name').toUpperCase()).filter(n=>!/^_(?:XLNM|XLCHART)\./.test(n)));
  if(inspect)snapshots.audit={anchors:[],absent:0,skipped:0,chars:0,outputs:[],arrayColumns:0,arrayChars:0};
  const sheets=meta.map(({name,path,state,rels,skip},i)=>{
    // Keep sheet ordinals stable without reading an XLM macro sheet.
    const s=sheet(name,[]),xml=skip?newDocument('worksheet'):xmlPart(files,path,true,true);
    if(['hidden','veryHidden'].includes(state))s.hidden=state;
    if(meta[i].chartSheet)s.chartSheet=true;
    const color=colorValue(theme,'#'+attr(firstTag(xml,'tabColor'),'rgb').slice(-6));
    if(color)s.tabColor=color;
    readDimensions(s,xml);readProtection(s,xml,styles);readExcelOutline(s,xml);readExcelPage(s,xml,wb,i,warnings);
    readPageImages(files,xml,rels,s,pictures,warnings);
    if(views.size&&!s.chartSheet)readCustomSheets(views,s,i,xml,formats,warnings);
    if(snapshots.audit)snapshots.audit.tab=i;
    const empty=readSheetCells(s,xml,styles,strings,warnings,pictures,calculation,theme,snapshots);
    readExcelTables(files,xml,rels,s,warnings,empty,formats,meta[i].tables);
    readAdvanced(s,xml,wb,i,warnings);readWorkbookSource(s,xml,warnings);
    deferred.sheets.push(s);
    readDeferred(deferred,xml,i,strings,pictures.errors);
    readScenarios(s,xml,warnings);
    readAuditSettings(s,xml,warnings);
    readConsolidation(s,xml,warnings);
    readExcelComments(files,rels,s,theme,reviewers,warnings);
    readExcelSparks(s,xml,theme,warnings);
    importRules(xml,s,formats,theme,warnings);importValidation(s,xml,warnings);importLinks(files,xml,rels,s,warnings);
    const controls=readExcelControls(files,xml,rels,s,warnings);
    readExcelCharts(files,xml,rels,s,warnings,pictures,meta[i].shapes,chartNames,controls,theme);
    importTagIndex.delete(xml);
    return s;
  });
  const names=descendants(wb,'definedName').filter(el=>{
    if(flag(el,'vbProcedure')||flag(el,'xlm')||/^(?:_xlnm\.)?auto_(?:open|close|activate|deactivate)$/i.test(attr(el,'name'))){
      warnings.add('macro names');return false;
    }
    return !customViewName.test(attr(el,'name'))&&!/^_(?:xlnm|xlchart)\./i.test(attr(el,'name'));
  }).map(el=>({name:attr(el,'name'),...flag(el,'hidden')?{hidden:true}:{},...attr(el,'comment')?{comment:attr(el,'comment')}:{},
    scope:el.hasAttribute('localSheetId')?+attr(el,'localSheetId'):undefined,formula:decodeFormula(el.textContent.replace(/^=/,'')).slice(1)}));
  readDatabaseNames(wb,sheets,names,warnings);
  let index=+attr(firstTag(wb,'workbookView'),'activeTab');
  if(!sheets[index]||sheets[index].hidden)index=sheets.findIndex(s=>!s.hidden);
  if(index<0)throw Error('There are no visible sheets in this workbook.');
  const next={name,index,sheets,names};
  if(cellStyles.length)next.cellStyles=cellStyles;
  if(theme.indexed?.length){
    const palette=theme.indexed.slice(0,64);
    if(palette.every(c=>/^[\da-f]{6}$/i.test(c)))next.indexedColors=palette;
    else warnings.add('indexed color palette');
  }
  if(files['xl/theme/theme1.xml']&&theme.slice(4,10).every(c=>/^#[\da-f]{6}$/i.test(c)))next.styleAccents=theme.slice(4,10);
  attachCustomViews(next,views,warnings);
  const selected=sheets.filter(s=>s.tabSelected&&!s.hidden&&!s.chartSheet).map(s=>s.name);
  for(const s of sheets)delete s.tabSelected;
  if(selected.length>1&&selected.includes(sheets[index].name))next.selectedSheets=selected;
  if(date1904)next.date1904=true;
  readExcelRegion(wb,next);
  readExcelCompatibility(wb,next,warnings);
  if(attr(firstTag(wb,'calcPr'),'refMode')==='R1C1')next.r1c1=true;
  if(snapshots.saved.size)next.savedPrices=[...snapshots.saved.values()];
  if(snapshots.conflicts.size)warnings.add('conflicting saved price observations');
  if(calculation)next.calculation=calculation;
  if(deferred.pendingResults)next.pendingResults=deferred.pendingResults;
  const structure=child(wb.documentElement,'workbookProtection');
  if(structure)next.structure=protectionAttributes(structure,workbookKeys,structureFlags);
  pictures.attach(next);
  readModel(next,files,rels,warnings);
  readTextFiles(next,files,rels,warnings);
  readWorksheetQueries(next,files,rels,warnings);
  readPowerPivot(next,files,wb,rels,warnings);
  const caches=readExcelPivots(files,next,meta,wb,rels,warnings,numberFormats);
  readExcelSlicers(files,next,meta,rels,caches,warnings);
  separatePivotFilters(next);
  chartReferences(next,warnings);
  checkChartPages(sheets,warnings);
  keepWorkbookSnapshots(next,files,wb,rels,warnings);
  if(snapshots.audit)incomingResults.set(next,snapshots.audit);
  if(warnings.size)next.importWarnings=Array.from(warnings);
  return next;
}
// Keep structural parts in schema order. A few readers reject a valid element
// when it follows a later sibling (notably data validation and drawings).
const sheetTags=['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetCalcPr','sheetProtection','protectedRanges','scenarios','autoFilter','sortState','dataConsolidate','customSheetViews','mergeCells','phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
function sheetTag(xml,tag,attrs={}){
  const root=xml.documentElement;
  const after=Array.from(root.children).find(n=>sheetTags.indexOf(n.localName==='AlternateContent'&&firstTag(n,'controls')?'controls':n.localName)>sheetTags.indexOf(tag));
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
function writeNotes(ctx,valuesOnly){
  const {s,i,types,files,xml}=ctx;
  const entries=legacyComments(ctx),controls=writeFormControls(ctx,valuesOnly);
  if(!entries.length&&!controls)return;
  const doc=newDocument('comments'),root=doc.documentElement;
  const authors=xmlChild(root,'authors'),indexes=new Map();
  if(entries.some(c=>c.uid)){
    const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
    root.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:mc',mc);
    root.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:xr',nsReviewId);
    root.setAttributeNS(mc,'mc:Ignorable','xr');
  }
  const list=xmlChild(root,'commentList');
  const path='xl/comments'+(i+1)+'.xml',part='xl/drawings/vmlDrawing'+(i+1)+'.vml';
  let vml='<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'+
    '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
  vml+=controls;
  entries.forEach(({addr,text,author,uid,runs},n)=>{
    if(!indexes.has(author)){
      indexes.set(author,indexes.size);
      xmlChild(authors,'author',{},escapeExcelText(author));
    }
    const comment=xmlChild(list,'comment',{ref:addr,authorId:indexes.get(author)});
    if(uid)comment.setAttributeNS(nsReviewId,'xr:uid',uid);
    const body=xmlChild(comment,'text');
    writeTextContent(runs?body:xmlChild(body,'r'),text,runs);
    const [x,y]=position(addr);
    vml+='<v:shape id="_x0000_s'+(controlShapeID(ctx,n)+(s.controls?.length||0))+'" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:1pt;width:128pt;height:78pt;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">'+
    '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox inset="3.65pt,3.65pt,3.65pt,3.65pt" style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox>'+
    '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>'+[x,15,y,2,Math.min(maxCols-1,x+3),15,Math.min(maxRows-1,y+4),4].join(', ')+'</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>'+y+'</x:Row><x:Column>'+x+'</x:Column></x:ClientData></v:shape>';
  });
  files[part]=Codec.strToU8(vml+'</xml>');
  if(entries.length){
    savePart(files,path,doc);
    contentType(types,path,'spreadsheetml.comments');
    addRelationship(ctx,'comments','../'+path.slice(3));
  }
  vmlType(types);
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
// Choose an initial printable size for cells without user-set dimensions.
// Sample only populated cells and preserve explicit Sheet/Excel widths.
function excelWidths(ctx){
  const {s,i}=ctx,widths={...s.widths},counts=new Map();
  if(s.excelGrid)return widths;
  const measure=document.createElement('canvas').getContext('2d');
  let remaining=12000;
  for(const [x,y] of entries(s)){
    if(s.widths?.[x]||counts.get(x)>=96)continue;
    if(--remaining<0)break;
    counts.set(x,(counts.get(x)||0)+1);
    const st=sheetCellStyle(s,x,y);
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
// The default column includes five pixels of padding. Keep one definition
// for the sheet and every drawing anchor, including VML control fallbacks.
function excelGridDefaults(s){
  const column=s.excelGrid?s.excelGrid.defaultColWidth:Math.trunc((14+5/9)*256)/256;
  const row=s.excelGrid?.defaultRowHeight||s.defaultHeight||(s.excelGrid?15:19);
  return {column,row,w:Math.round((column||0)*9)||64,h:Math.round(row*4/3)||20};
}
function excelPageLayout(ctx,prefs=printPreferences(ctx.s)){
  const {s,xml}=ctx;
  const props=firstTag(xml,'sheetPr')||sheetTag(xml,'sheetPr');
  if(activeFilters(s).length)props.setAttribute('filterMode','1');
  const fit=child(props,'pageSetUpPr')||xmlChild(props,'pageSetUpPr');
  fit.setAttribute('fitToPage',prefs.fit==='actual'?'0':'1');
  const fmt=firstTag(xml,'sheetFormatPr')||sheetTag(xml,'sheetFormatPr');
  const {column,row}=excelGridDefaults(s);
  fmt.setAttribute('defaultRowHeight',String(row));
  if(column)fmt.setAttribute('defaultColWidth',String(column));
  if(s.excelGrid?.baseColWidth)fmt.setAttribute('baseColWidth',String(s.excelGrid.baseColWidth));
  if(s.excelGrid?.customHeight)fmt.setAttribute('customHeight','1');
  const print=firstTag(xml,'printOptions')||sheetTag(xml,'printOptions');
  print.setAttribute('gridLines',prefs.grid?'1':'0');
  print.setAttribute('headings',prefs.headings?'1':'0');
  const margins=firstTag(xml,'pageMargins')||sheetTag(xml,'pageMargins');
  for(const [key,v] of Object.entries(defaultMargins))margins.setAttribute(key,String(v));
  const setup=firstTag(xml,'pageSetup')||sheetTag(xml,'pageSetup');
  setup.setAttribute('orientation',prefs.orientation);
  setup.setAttribute('paperSize',prefs.paper==='Letter'?'1':'9');
  setup.setAttribute('fitToWidth',prefs.fit==='actual'?'0':'1');
  setup.setAttribute('fitToHeight',prefs.fit==='page'?'1':'0');
  writeExcelOutline(ctx);
  writeExcelPage(s,xml,setup,margins,print);
}
function writeRowSettings(ctx){
  const {s,xml}=ctx;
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
  for(const [y,style] of Object.entries(s.rowStyles||{})){
    const row=getRow(+y);
    row.setAttribute('s',String(ctx.styles.style(style)));row.setAttribute('customFormat','1');
  }
  const lines=excelOutlineAxis(s,'y');
  for(const [y,k] of lines.levels)getRow(y).setAttribute('outlineLevel',String(k));
  for(const y of lines.markers)getRow(y).setAttribute('collapsed','1');
  for(const y of hiddenAxis(s,'y')||[])getRow(y).setAttribute('hidden','1');
  for(const y of model.filteredRows[ctx.i])getRow(y).setAttribute('hidden','1');
  if(changed)data.replaceChildren(...Array.from(rowMap.keys()).sort((a,b)=>a-b).map(y=>rowMap.get(y)));
  {
    firstTag(xml,'cols')?.remove();
    const widths=excelWidths(ctx),hidden=new Set(hiddenAxis(s,'x')),outline=excelOutlineAxis(s,'x');
    // Use auto-fitted widths and explicit outline/style columns exactly as
    // emitted. A chart may be written after all the other sheets are done.
    ctx.drawingGrid={...excelGridDefaults(s),widths:{},heights:s.heights};
    const ids=new Set([...Object.keys(widths).map(Number),...hidden,...outline.ids,...Object.keys(s.columnStyles||{}).map(Number)]);
    if(ids.size){
      const cols=sheetTag(xml,'cols');
      let previous,signature,last;
      for(const x of Array.from(ids).sort((a,b)=>a-b)){
        const width=widths[x]?+(widths[x]/9).toFixed(4):s.excelGrid?null:10;
        if(width)ctx.drawingGrid.widths[x]=Math.max(12,Math.min(2000,Math.round(width*9)));
        const attrs={width,customWidth:width?1:null,hidden:hidden.has(x)?1:undefined,
          outlineLevel:outline.levels.get(x),collapsed:outline.markers.has(x)?1:null,
          style:s.columnStyles?.[x]?ctx.styles.style(s.columnStyles[x]):null};
        const key=JSON.stringify(attrs);
        if(x===last+1&&key===signature)previous.setAttribute('max',x+1);
        else previous=xmlChild(cols,'col',{min:x+1,max:x+1,...attrs});
        last=x;signature=key;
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
  const {xml,s}=ctx,rules=sheetFilters(s);
  if(!s.autoFilter&&!rules.length)return;
  const size=usedBounds(s);
  const range=s.autoFilter||[0,0,Math.max(size.x,...rules.map(rule=>rule.x)),size.y];
  const node=sheetTag(xml,'autoFilter',{ref:selectionAddress(range)});
  writeFilterColumns(node,range,rules,ctx.styles);
}
function excelDownload(valuesOnly=false,template=false){
  const warnings=new Set();
  download(book.name+(valuesOnly?' - values':'')+(template?'.xltx':'.xlsx'),excelBytes(valuesOnly,warnings,template),officeMime(template));
  if(warnings.size)notice([...warnings].join(' '));
}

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
  // Counting the DOM children on every insertion is quadratic on sheets
  // containing thousands of copied named styles.
  const lengths=new Map();
  function add(parent,tag,attrs){
    const next=(lengths.get(parent)||0)+1;
    lengths.set(parent,next);
    parent.setAttribute('count',next);
    return xmlChild(parent,tag,attrs);
  }
  const indexes=new Map();
  function store(parent,key,write){
    let cache=indexes.get(parent);
    if(!cache){cache=new Map();indexes.set(parent,cache)}
    const hash=JSON.stringify(key);
    if(!cache.has(hash)){cache.set(hash,lengths.get(parent)||0);write()}
    return cache.get(hash);
  }
  function font(parent,st,dxf=false){
    const el=dxf?xmlChild(parent,'font'):add(parent,'font');
    if(st.bold)xmlChild(el,'b');
    if(st.italic)xmlChild(el,'i');
    if(st.underline)xmlChild(el,'u',{val:runUnderline.includes(st.underline)?st.underline:null});
    if(st.strike)xmlChild(el,'strike');
    if(st.size||!dxf)xmlChild(el,'sz',{val:st.size||12});
    if(st.color)xmlChild(el,'color',{rgb:excelRGB(st.color)});
    if(st.font||!dxf)xmlChild(el,'name',{val:st.font||'Inter'});
  }
  function fill(parent,bg,dxf=false,patternType='',color=''){
    const pattern=xmlChild(dxf?xmlChild(parent,'fill'):add(parent,'fill'),'patternFill',{patternType:patternType||'solid'});
    if(patternType){
      xmlChild(pattern,'fgColor',{rgb:excelRGB(color||'#000000')});
      xmlChild(pattern,'bgColor',{rgb:excelRGB(bg||'#ffffff')});return;
    }
    xmlChild(pattern,'fgColor',{rgb:excelRGB(bg)});
    xmlChild(pattern,'bgColor',dxf?{rgb:excelRGB(bg)}:{indexed:64});
  }
  const all=Object.fromEntries(['top','left','right','bottom'].map(k=>[k,{style:'thin',color:'#697d75'}]));
  function border(edges){
    const node=add(borders,'border',{diagonalUp:edges?.diagonal?.up?1:null,diagonalDown:edges?.diagonal?.down?1:null});
    for(const side of ['left','right','top','bottom','diagonal']){
      const edge=edges?.[side],part=xmlChild(node,side,{style:edge?.style});
      if(edge)xmlChild(part,'color',{rgb:excelRGB(edge.color||'#697d75')});
    }
  }
  for(const patternType of ['none','gray125'])xmlChild(add(fills,'fill'),'patternFill',{patternType});
  const definitions=book.cellStyles?.length?book.cellStyles:[normalDefinition()];
  const styleIds=new Map(definitions.map((item,i)=>[styleKey(item.name),i]));
  function numberFormat(fmt){
    return fmt?164+store(formats,fmt,()=>add(formats,'numFmt',{numFmtId:164+(lengths.get(formats)||0),formatCode:fmt})):0;
  }
  function style(st,base=null){
    const numFmtId=numberFormat(model.precisionAsDisplayed?displayPrecisionFormat(st):decimalFormat(st)),edges=st.edges||(st.border?all:null);
    const fontId=store(fonts,[st.font,st.size,st.bold,st.italic,st.underline,st.strike,st.color],()=>font(fonts,st));
    const fillId=st.bg||st.fillPattern?store(fills,[st.bg,st.fillPattern,st.patternColor],
      ()=>fill(fills,st.bg,false,st.fillPattern,st.patternColor)):0;
    const borderId=store(borders,edges,()=>border(edges));
    const alignment=st.align||st.vertical||st.wrap||st.shrink||st.indent||st.rotation||st.direction;
    const xfId=base?null:st.styleName?styleIds.get(styleKey(st.styleName))??0:0;
    const flags=styleAttributes(st,base||definitions[xfId],!!base);
    function write(){
      const xf=add(base?bases:xfs,'xf',{numFmtId,fontId,fillId,borderId,xfId,...flags});
      if(alignment)xmlChild(xf,'alignment',{horizontal:st.align||null,vertical:st.vertical||null,wrapText:st.wrap?1:null,
        shrinkToFit:st.shrink?1:null,indent:st.indent||null,readingOrder:st.direction==='rtl'?2:st.direction==='ltr'?1:null,
        textRotation:st.rotation<0?90-st.rotation:st.rotation||null});
      writeLockStyle(xf,st);
      if(flags.applyProtection==null)xf.removeAttribute('applyProtection');
      else xf.setAttribute('applyProtection',flags.applyProtection);
      if(st.checkbox)writeCheckStyle(xf);
    }
    if(base)return write();
    return store(xfs,[xfId,numFmtId,fontId,fillId,borderId,st.align,st.vertical,st.wrap,st.shrink,st.indent,st.rotation,st.direction,st.locked,st.hideFormula,st.checkbox,flags],write);
  }
  function differential(format){
    if(!format)return;
    return store(dxfs,format,()=>{
      const dxf=add(dxfs,'dxf'),f=format.font;
      if(f)font(dxf,{bold:f.b,italic:f.i,underline:f.u,strike:f.strike,color:f.color},true);
      if(format.numFmt)xmlChild(dxf,'numFmt',{numFmtId:numberFormat(format.numFmt),formatCode:format.numFmt});
      if(format.fill?.color)fill(dxf,format.fill.color,true);
      if(format.checkbox)writeCheckStyle(dxf,true);
    });
  }
  store(borders,null,()=>border(null));
  for(const [xfId,item] of definitions.entries()){
    style(item.format,item);
    add(names,'cellStyle',{name:escapeExcelText(item.name),xfId,builtinId:item.builtinId,
      hidden:item.hidden?1:null,customBuiltin:item.customBuiltin?1:null,iLevel:item.level});
  }
  style(definitions[0].format);
  if(book.indexedColors?.length){
    const palette=xmlChild(xmlChild(root,'colors'),'indexedColors');
    for(const rgb of book.indexedColors)xmlChild(palette,'rgbColor',{rgb:'FF'+rgb.toUpperCase()});
  }
  return {doc,style,differential,numberFormat};
}
// OOXML escaping is separate from quoting a literal in an Excel formula.
function escapeExcelText(text){
  return text.replace(/_x[0-9a-f]{4}_/gi,m=>'_x005F_'+m.slice(1))
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff]/gu,c=>'_x'+c.charCodeAt(0).toString(16).padStart(4,'0')+'_');
}
function readExcelString(text){
  return text.replace(/_x([0-9a-f]{4})_/gi,(_,code)=>String.fromCharCode(parseInt(code,16)));
}
// MS-XLSX §2.2.3 plus newer spellings recorded by Microsoft 365.
// ISO.CEILING, NETWORKDAYS.INTL and WORKDAY.INTL stay unprefixed.
// The spill and intersection operators have their own grammar.
const futureExcelFunctions=new Set((
  'ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE '+
  'BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE '+
  'CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT '+
  'CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL '+
  'DETECTLANGUAGE DROP ENCODEURL ENTITY ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT '+
  'F.INV F.INV.RT F.TEST FIELDVALUE FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS '+
  'FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMATNUMBER '+
  'FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS '+
  'IMAGE IMCOSH IMCOT IMCSC IMCSCH IMPORTCSV IMPORTTEXT IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED '+
  'ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL '+
  'MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC '+
  'PERCENTILE.INC PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST '+
  'QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST '+
  'RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORT SORTBY STDEV.P STDEV.S STOCKHISTORY SWITCH '+
  'T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT '+
  'TOCOL TOROW TRANSLATE TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE '+
  'WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST'
).split(' '));
// OOXML distinguishes a call (_xlfn.), a local binding (_xlpm.) and a
// function passed without parentheses (_xleta.). A stack keeps declarations
// scoped even inside nested LET, LAMBDA, HSTACK and VSTACK arguments.
const excelReductions=new Set('SUM AVERAGE COUNT COUNTA COUNTBLANK MIN MAX PRODUCT SUMPRODUCT SUMSQ STDEV STDEVP STDEV.S STDEV.P VAR VARP VAR.S VAR.P MEDIAN MODE MODE.SNGL PERCENTOF ARRAYTOTEXT CONCAT TEXTJOIN MAXA MINA AVERAGEA GEOMEAN HARMEAN AVEDEV DEVSQ SKEW SKEW.P KURT AND OR XOR'.split(' '));
// A dynamic expression can reduce to just one value. Saving SUM(A1:A3+1)
// as an ordinary formula lets older readers intersect A1:A3 with one row.
// Preserve the array context, including in branches that are inactive today.
// A plain list of references (SUM(A:A,B:B)) needs no extra metadata.
const excelOrderFunctions=new Set('LARGE SMALL QUARTILE QUARTILE.INC QUARTILE.EXC PERCENTILE PERCENTILE.INC PERCENTILE.EXC RANK RANK.EQ RANK.AVG STDEVA STDEVPA VARA VARPA'.split(' '));
function dynamicReduction(input,names){
  if(!/[:\[#]|\b(?:OFFSET|INDIRECT|INDEX)\s*\(/i.test(input)&&!usesExcelName(input,names))return false;
  const text=mapStructured(input,({spec})=>spec.startsWith('[@')?'A1':'A:A')
    .replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g,'_');
  for(const {name,end,call,local} of formulaWords(text)){
    if(!call||local||!excelReductions.has(name)&&!excelOrderFunctions.has(name))continue;
    const start=text.indexOf('(',end),stop=excelGroupEnd(text,start);
    if(stop<=start)continue;
    const body=text.slice(start+1,stop-1);
    // A field of an entity array is itself an array. Without metadata
    // a reopened SUM(Table[#Entities].Cost) sees only the first record.
    if(/(?:A:A|#)\s*\./i.test(body))return true;
    if(/[+\-*/^%=<>&(]/.test(body)&&(/[:#]|\b(?:OFFSET|INDIRECT|INDEX)\s*\(/i.test(body)||usesExcelName(body,names)))return true;
  }
  return false;
}
function encodeFormula(formula,origin=book.index){
  if(/\b(?:Database|Criteria|Extract)\b/i.test(formula)){
    for(const n of model.names)if(n.databaseBuiltin||n.advancedAlias){
      formula=rewriteNamedReference('='+formula,n.name,'_xlnm.'+n.name,n.scope,origin).slice(1);
    }
  }
  const value=excelOperators(mapStructured(formula,excelTableSelector));
  let out='',from=0;
  for(const {word,name,i,end,call,local,reduce,callback,optional} of formulaWords(value)){
    let replacement;
    // _xlop. marks only the declaration. Uses in the body are _xlpm.
    if(local)replacement=(optional?'_xlop.':'_xlpm.')+word;
    else if(reduce&&excelReductions.has(name)||callback&&bloodFunctions.has(name))replacement='_xleta.'+name;
    else if(call&&futureExcelFunctions.has(name))
      replacement=(name==='SORT'||name==='FILTER'?'_xlfn._xlws.':'_xlfn.')+name;
    if(replacement){out+=value.slice(from,i)+replacement;from=end}
  }
  return out+value.slice(from);
}
function excelCacheCell(ctx,row,key,valuesOnly){
  const {i,s,styles}=ctx,y=Math.floor(key/maxCols),x=key%maxCols,addr=ref(x,y);
  const computed=model.getCell(i,y+1,x+1);
  const input=model.getCellContent(i,y+1,x+1);
  const formula=!valuesOnly&&input.startsWith('=');
  const inherited=s.rowStyles?.[y]||s.columnStyles?.[x];
  let st=s.styles[addr]||inherited||defaultCellFormat(s);
  if(inherited&&s.styles[addr]&&(inherited.locked!=null||inherited.hideFormula)){
    st={...st,locked:st.locked??inherited.locked,hideFormula:st.hideFormula??inherited.hideFormula};
  }
  if(computed?.type===1&&!decimalFormat(st)&&computed.rich?.formatted){
    // Keep the live formula's format dynamic when reopened in Khartoum.
    if(valuesOnly)st={...st,numFmt:computed.rich.format||';;;'};
  }else if(computed?.type===1&&!decimalFormat(st)&&computed.formatted!==computed.text){
    const fmt=computed.formatted;
    const format=fmt.includes('$')?'currency':fmt.includes('%')?'percent':fmt.includes('/')?fmt.includes(':')?'datetime':'date':fmt.includes(':')?'time':null;
    if(format)st={...st,format};
  }
  const index=st===EMPTY_STYLE?0:styles.style(st);
  // Omit the source's implicit xf only while it still resolves to the same
  // style. An override, including a return to General, must get its own xf.
  const implicit=st.implicitStyle&&inherited&&index===styles.style(inherited);
  const c=xmlChild(row,'c',{r:addr,s:implicit?undefined:index||(inherited&&s.styles[addr]?0:undefined)});
  if(!computed)return;
  const table=formula&&s.whatIf?.find(t=>x===t.range[0]+1&&y===t.range[1]+1);
  if(table)writeDataTable(c,table);
  else if(formula){
    // Even a blocked spill needs the dynamic-array metadata and a
    // one-cell formula reference. Its attempted size is a rich error.
    const scalarArray=!computed.array&&!s.arrayTargets?.[addr]&&dynamicReduction(input,ctx.definedNames);
    const dynamic=computed.array?.DynamicAnchor||(computed.blocked||scalarArray?[1,1]:null);
    const shape=dynamic||computed.array?.ArrayAnchor;
    if(dynamic){ctx.spills=true;c.setAttribute('cm','1')}
    const opts=shape?{t:'array',ref:shape[0]===1&&shape[1]===1?addr:addr+':'+ref(x+shape[0]-1,y+shape[1]-1)}:{};
    const source=input.includes('[')?qualifyTableCells(input,tableAt(x,y,s)):input;
    xmlChild(c,'f',opts,encodeFormula(source.slice(1),i));
  }
  if(formula&&book.calculation?.onSave===false&&book.calculation.mode!=='auto')
    child(c,'f').setAttribute('ca',model.pendingCalculation?.has(i*tabStride+key)?'1':'0');
  if(computed.rich?.picture?.key)return ctx.pictures.record(c,computed,formula,valuesOnly);
  const {type,text}=computed;
  if(type===16&&richErrorTypes.has(text))return ctx.pictures.error(c,text,computed.blocked,x,y);
  if(type===2&&!formula){
    c.setAttribute('t','inlineStr');
    const span=xmlChild(c,'is');
    writeTextContent(span,text,s.runs?.[addr]);
    writeReadings(span,text,s.readings?.[addr]);
  }else{
    if(type!==1)c.setAttribute('t',type===4?'b':type===16?'e':'str');
    xmlChild(c,'v',{},type===4?(text==='TRUE'?1:0):type===2?escapeExcelText(text):text);
  }
}
function writeExcelSheet(ctx,valuesOnly){
  const {s,i,xml}=ctx,view=xmlChild(sheetTag(xml,'sheetViews'),'sheetView',
    {workbookViewId:0,showGridLines:s.hideGrid?0:1,showZeros:s.hideZeros?0:null,showFormulas:s.showFormulas?1:null,
      view:s.pageBreakPreview?'pageBreakPreview':null,zoomScale:s.zoom||(s.pageBreakPreview?100:null),
      zoomScaleNormal:s.pageBreakPreview?s.normalZoom||100:s.zoom||null,
      zoomScaleSheetLayoutView:s.pageBreakPreview?s.zoom||100:s.breakZoom||null,tabSelected:book.index===i||groupedSheets().includes(i)?1:0});
  const x=s.freezeCols||0,y=s.freezeRows||(s.freeze?1:0);
  if(s.split)writeSplit(view,s.split,s===current()&&(!activeAreas()||activeAreas().rectangles)?viewPosition():null);
  else if(x||y)xmlChild(view,'pane',{xSplit:x||null,ySplit:y||null,topLeftCell:ref(x,y),
    activePane:x&&y?'bottomRight':x?'topRight':'bottomLeft',state:'frozen'});
  const keys=new Set(model.results[i].cells.keys());
  // An explicit empty cell marks a cleared calculated-column entry. If the
  // whole column was cleared this distinguishes it from an omitted formula.
  if(!valuesOnly)for(const table of s.tables||[]){
    const [l,top,,end]=tableBody(table);
    for(const [j,c] of table.columns.entries())if(c.formula){
      for(let y=top;y<=end;y++)keys.add(y*maxCols+l+j);
    }
  }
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
  if(!valuesOnly){writeAuditSettings(ctx);writeConsolidation(ctx);writeWorkbookSource(ctx)}
  writeProtection(ctx);writeRowSettings(ctx);writeValidations(ctx);writeFilters(ctx);writeNotes(ctx,valuesOnly);writeAdvanced(ctx);
  writeSortState(s,xml.documentElement,child(xml.documentElement,'autoFilter'),ctx.styles);
  writeLinks(ctx);excelPageLayout(ctx);writeExcelRules(ctx);
  if(!valuesOnly)writeCustomSheets(ctx);
}
function excelBytes(valuesOnly=false,warnings=new Set(),template=false,power=null){
  if(model.precisionAsDisplayed)warnings.add('Precision as displayed is on. The Excel file stores rounded numbers. Keep a Khartoum backup of original entries.');
  if(power&&(valuesOnly||template))throw Error('Choose an Excel workbook to save Power Query definitions.');
  if(model.pendingCalculation?.size&&book.calculation?.onSave!==false){
    model.evaluate();resetValues();render();
  }
  const files={},styles=excelStyles();
  const types=newDocument('Types','http://schemas.openxmlformats.org/package/2006/content-types');
  xmlChild(types.documentElement,'Default',{Extension:'rels',ContentType:'application/vnd.openxmlformats-package.relationships+xml'});
  xmlChild(types.documentElement,'Default',{Extension:'xml',ContentType:'application/xml'});
  const rootRels=newDocument('Relationships',nsPackage);
  addRelationship({rels:rootRels},'officeDocument','xl/workbook.xml');
  savePart(files,'_rels/.rels',rootRels);
  const wb=newDocument('workbook'),root=wb.documentElement,rels=newDocument('Relationships',nsPackage);
  contentType(types,'xl/workbook.xml',template?'spreadsheetml.template.main':'spreadsheetml.sheet.main');
  if(book.date1904)xmlChild(root,'workbookPr',{date1904:1});
  if(book.structure)xmlChild(root,'workbookProtection',protectionXML(book.structure,workbookKeys,structureFlags));
  xmlChild(xmlChild(root,'bookViews'),'workbookView',{activeTab:book.index});
  const sheets=xmlChild(root,'sheets');
  const pictures=picturePackage(files,types),people=new Map(),chartNames=[];
  let spills=false,tableCount=0;
  const pivots={caches:new Map(),reportNames:new Map(),active:new Set(),names:new Set(),count:0,skipped:0};
  const drawingTabs=[];
  const definedNames=new Set(model.getDefinedNameList().map(n=>n.name.toUpperCase()));
  function finish(ctx,path){
    savePart(files,path,ctx.xml);
    if(ctx.rels.documentElement.childElementCount)savePart(files,relFile(path),ctx.rels);
  }
  book.sheets.forEach((s,i)=>{
    const type=chartPage(s)?'chartsheet':'worksheet';
    const path='xl/'+type+'s/sheet'+(i+1)+'.xml';
    const id=addRelationship({rels},type,path.slice(3));
    xmlChild(sheets,'sheet',{name:s.name,sheetId:i+1,'r:id':id,state:s.hidden?s.hidden==='veryHidden'?'veryHidden':'hidden':null});
    const ctx={s,i,xml:newDocument(type),rels:newDocument('Relationships',nsPackage),files,types,styles,pictures,people,chartNames,warnings,definedNames};
    if(type==='chartsheet')writeChartSheet(ctx);
    else{
      writeExcelSheet(ctx,valuesOnly);
      ctx.firstTableId=tableCount+1;
      tableCount+=writeExcelTables(ctx,valuesOnly,power);
      if(!valuesOnly){writeExcelPivots(ctx,pivots);writeScenarios(ctx);writeExcelSparks(ctx);writeExcelSlicers(ctx)}
      spills||=!!ctx.spills;
    }
    writePageImages(ctx);
    contentType(types,path,'spreadsheetml.'+type);
    // A PivotChart can point to a later tab. Wait for the PivotTable
    // names to be allocated, retaining only the affected sheet DOMs.
    if(!valuesOnly&&s.plots?.some(p=>p.pivot))drawingTabs.push({ctx,path});
    else{writeExcelCharts(ctx,valuesOnly);finish(ctx,path)}
  });
  for(const {ctx,path} of drawingTabs){
    writeExcelCharts(ctx,valuesOnly,pivots.reportNames);finish(ctx,path);
  }
  const names=model.getDefinedNameList().filter(n=>!n.advancedAlias&&(!valuesOnly||!(n.hidden&&/^solver_/i.test(n.name))&&!n.formula.includes('(')));
  names.push(...chartNames,...excelAdvancedNames());
  if(power)for(const n of power.definitions){
    const index=n.hidden?names.findIndex(old=>old.hidden&&old.scope===n.scope&&old.name===n.name):-1;
    if(index===-1)names.push(n);else names[index]=n;
  }
  if(!valuesOnly)names.push(...customViewNames());
  const pageNames=excelPageNames();
  const slicerNames=valuesOnly?[]:(book.slicerCaches||[]).filter(c=>!names.some(n=>sliceKey(n.name)===sliceKey(c.name)));
  if(names.length||pageNames.length||slicerNames.length){
    const node=xmlChild(root,'definedNames');
    for(const {name} of slicerNames)xmlChild(node,'definedName',{name},'#N/A');
    for(const {name,i,text} of pageNames)xmlChild(node,'definedName',{name,localSheetId:i},text);
    for(const n of names)xmlChild(node,'definedName',{name:excelDefinedName(n),localSheetId:n.scope,hidden:n.hidden?1:null,comment:n.comment||null},encodeFormula(n.formula,n.scope??book.index));
  }
  xmlChild(root,'calcPr',excelCalculation(valuesOnly));
  if(!valuesOnly)writeCustomWorkbook(root,warnings);
  if(!valuesOnly&&book.dataModel)writeModel(files,rels);
  if(power)writePowerQueryParts(files,types,rels,power);
  else if(!valuesOnly)writeLocalQueries(files,rels,warnings);
  if(!valuesOnly&&book.textFiles?.length)writeTextFiles(files,rels,warnings);
  writePivotCaches(pivots,files,types,wb,rels);
  if(!valuesOnly)writeSliceCaches(pivots,files,types,wb,rels);
  writeExcelRegion(wb);
  writeExcelCompatibility(wb);
  if(pivots.skipped)warnings.add('Some pivots could only be saved as worksheet cells.');
  if(spills||pictures.rows.length)writeWorksheetMetadata(files,types,rels,spills,pictures.rows.length);
  if(pictures.rows.length)writePictureParts(files,types,rels,pictures);
  writeExcelPeople({files,types,rels,people});
  writeCheckParts(files,types,rels,styles.doc);
  addRelationship({rels},'styles','styles.xml');
  contentType(types,'xl/styles.xml','spreadsheetml.styles');
  savePart(files,'xl/styles.xml',styles.doc);
  savePart(files,'xl/workbook.xml',wb);
  savePart(files,'xl/_rels/workbook.xml.rels',rels);
  savePart(files,'[Content_Types].xml',types);
  return Codec.zipSync(files,{level:5});
}

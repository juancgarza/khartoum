'use strict';
// SheetJS can also infer CSV and HTML from arbitrary input. Restrict the
// conversion route to the actual container selected in the file picker.
function checkOfficeContainer(bytes,format,warnings){
  if(bytes.length<8)throw Error('This file is too short to contain a workbook.');
  const cfb=[208,207,17,224,161,177,26,225].every((v,i)=>bytes[i]===v);
  if(cfb&&format!=='xls'&&format!=='xlt')throw Error('Choose an unencrypted workbook with the matching extension.');
  if(format==='xls'||format==='xlt'){
    if(!cfb&&!(bytes[0]===9&&[0,2,4,8].includes(bytes[1])))throw Error('Choose an Excel binary workbook (.xls or .xlt).');
    return;
  }
  if(format==='xlsb'||format==='ods'||format==='ots'){
    const binary=format==='xlsb',expected=binary?'xl/workbook.bin':'content.xml';
    let size=0,parts=0,found=false,contents;
    if(bytes[0]===80&&bytes[1]===75)try{
      contents=Codec.unzipSync(bytes,{filter:entry=>{
        const name=entry.name.toLowerCase();
        if(++parts>8192||(size+=entry.originalSize)>128*1024*1024||entry.originalSize>64*1024*1024)
          throw Error('This workbook expands beyond the local import limit.');
        if(name===expected){
          if(found)throw Error('Repeated workbook entry.');
          found=true;
        }
        if(name.endsWith('/vbaproject.bin'))warnings.add('VBA macros');
        if(name.startsWith('basic/')||name.startsWith('scripts/'))warnings.add('OpenDocument scripts');
        return !binary&&(entry.name==='mimetype'||entry.name==='content.xml');
      }});
    }catch(e){
      if(e.message.includes('local import limit'))throw e;
      throw Error('Invalid workbook archive.');
    }
    if(!found)throw Error('This file is not a '+(binary?'binary Excel workbook.':'spreadsheet in OpenDocument format.'));
    if(!binary){
      const media=contents.mimetype&&new TextDecoder().decode(contents.mimetype).trim();
      if(media&&!/^application\/vnd\.oasis\.opendocument\.spreadsheet(?:-template)?$/.test(media))
        throw Error('Choose an OpenDocument spreadsheet (.ods or .ots).');
      const xml=contents['content.xml'];
      if(!xml)throw Error('Missing OpenDocument worksheet data.');
      checkOfficeXML(xml,format);
    }
    return;
  }
  // XML declarations are optional. Without one the codec can misidentify
  // a SpreadsheetML <Table> as HTML and silently drop its cells.
  const text=checkOfficeXML(bytes,format);
  return new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8"?>\n'+text.trimStart().replace(/^<\?xml\s[^?]*\?>/i,''));
}
function checkOfficeXML(bytes,format){
  const codec=bytes[0]===255&&bytes[1]===254?'utf-16le':bytes[0]===254&&bytes[1]===255?'utf-16be':'utf-8';
  let text;
  try{text=new TextDecoder(codec,{fatal:true}).decode(bytes)}
  catch{throw Error('Choose an unencrypted UTF-8 or UTF-16 spreadsheet.')}
  if(/<!DOCTYPE|<!ENTITY/i.test(text))throw Error('Unsupported XML declaration.');
  if(format==='xml'){
    if(!/<(?:\w+:)?Workbook\b[^>]*urn:schemas-microsoft-com:office:spreadsheet/i.test(text))
      throw Error('Choose an Excel 2003 XML spreadsheet.');
  }else if(!/<(?:[\w.-]+:)?document(?:-content)?(?:\s)[^>]*urn:oasis:names:tc:opendocument:xmlns:office/i.test(text)||
    !/<(?:[\w.-]+:)?spreadsheet(?:\s|\/?>)/i.test(text))
    throw Error(format==='fods'?'Choose a flat OpenDocument spreadsheet.':'Choose an unencrypted OpenDocument spreadsheet (.ods or .ots).');
  return text;
}
function convertedFormula(text){
  // Some BIFF name records omit the _xlfn. prefix as the file reader
  // expands the implicit-intersection and spill token names.
  const body=text.replace(/^=/,'');
  const explicit=mapStructured(body,({raw})=>raw,part=>part.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\p{L}\p{N}_.])(SINGLE|ANCHORARRAY)(?=\s*\()/giu,
    (word,builtin)=>builtin?'_xlfn.'+word:word));
  return decodeFormula(explicit);
}
function readConvertedTab(tab,warnings,names){
  const s=sheet(tab.name,[]);
  if(tab.hidden)s.hidden=tab.hidden===2?'veryHidden':'hidden';
  if(tab.merges?.length)s.merges=tab.merges;
  if(tab.filter)try{s.autoFilter=rangeOf(tab.filter.replaceAll('$',''))}catch{warnings.add('Invalid filter range.')}
  for(const [items,key,hidden,max] of [[tab.widths,'widths','hiddenCols',2000],[tab.heights,'heights','hiddenRows',600]]){
    for(const [id,hide,size] of items||[]){
      if(hide)(s[hidden]??=[]).push(id);
      if(Number.isFinite(size)&&size>0)(s[key]??={})[id]=Math.max(10,Math.min(max,Math.round(size)));
    }
  }
  const patterns=new Map();
  for(const [addr,type,v,fmt,array,note,link,fill] of tab.records){
    const [x,y]=position(addr);
    if(x>=maxCols||y>=maxRows)throw Error('A converted cell is outside the worksheet.');
    if(fmt&&fmt.length<=512){
      if(!patterns.has(fmt))patterns.set(fmt,publicNumberFormat(fmt));
      s.styles[addr]={...patterns.get(fmt)};
    }else if(fmt)warnings.add('Some number formats were too long.');
    if(fill)(s.styles[addr]??={}).bg=fill;
    if(note)(s.notes??={})[addr]=note;
    if(link){
      const value=link[0]==='#'?{type:'Internal',location:link.slice(1)}:{type:'External',target:link};
      if(linkAllowed(value))(s.links??={})[addr]=value;
      else warnings.add('Unsupported hyperlinks.');
    }
    if(v==='')continue;
    const formula=type==='f';
    const value=formula?convertedFormula(v):type==='s'?excelLiteral(v):v;
    put(s,x,y,value);
    if(!formula)continue;
    if(array){
      const [l,t,r,d]=rangeOf(array.replaceAll('$',''));
      if(x===l&&y===t&&(r-l+1)*(d-t+1)<=blockLimit)(s.arrayTargets??={})[addr]=[r-l+1,d-t+1];
      else warnings.add('Some array sizes could not be converted.');
    }else if(implicitCandidate(value,names))(s.arrayTargets??={})[addr]=[0,0];
  }
  return s;
}
async function convertOfficeFile(bytes,name,format,signal){
  const warnings=new Set();
  bytes=checkOfficeContainer(bytes,format,warnings)??bytes;
  if(format==='xlsb')bytes=normalizeBinarySheets(bytes,warnings);
  const data=await decodeOfficeRecords(bytes,format,signal);
  const names=new Set(data.names.map(n=>n.name.toUpperCase()));
  const next={name,index:data.index,sheets:data.sheets.map(t=>readConvertedTab(t,warnings,names)),
    names:data.names.map(n=>({...n,formula:convertedFormula(n.formula).slice(1)}))};
  if(/^(xls|xlt|xlsb|xml)$/.test(format))next.compatibilityVersion=1;
  if(data.date1904)next.date1904=true;
  const region=formulaRegions.find(([id])=>id.slice(-2)===data.country)?.[0];
  if(region){
    next.region=region;
    next.calendarLanguage=region.slice(0,2);
    if(['GB','DE','FR','IT','ES','MX','BR'].includes(data.country))next.dateOrder='DMY';
  }
  for(const w of data.warnings)warnings.add(w);
  warnings.add('Conversion keeps readable cell formulas and values. Unsupported formulas may use their saved values.');
  warnings.add('Advanced formatting, charts, pivots, sheet protection, scripts and external data connections may be lost.');
  next.importWarnings=[...warnings];
  return next;
}
// Wait briefly before showing progress on a fast local import. The current
// book stays live until conversion and validation have both succeeded.
async function convertPickedFile(filename,bytes){
  if(!convertedFile.test(filename))return openOfficeFile(filename,bytes);
  const controller=new AbortController();
  let ui;
  const show=setTimeout(()=>{
    ui=panel('Opening workbook',null);
    ui.content.append(element('p','','Converting '+filename+' locally. The original file stays unchanged.'));
    ui.dialog.oncancel=()=>controller.abort();
    ui.dialog.addEventListener('close',()=>controller.abort(),{once:true});
    ui.open();
  },350);
  try{
    return await openOfficeFile(filename,bytes,controller.signal);
  }finally{
    clearTimeout(show);
    ui?.dialog.close();
  }
}

// BrtBundleSh (MS-XLSB §2.4, record 156) contains visibility, sheet ID,
// relationship ID and tab name. A few early producers stored an extra
// reserved DWORD before the ID. Recognize only exact length-delimited
// records of that form, without changing any cell or formula stream.
function normalizeBinarySheets(bytes,warnings){
  const path='xl/workbook.bin';
  const data=Codec.unzipSync(bytes,{filter:item=>item.name===path})[path];
  if(!data)return bytes;
  const view=new DataView(data.buffer,data.byteOffset,data.length);
  const int=pos=>view.getUint32(pos,true);
  let i=0,last=0;
  const chunks=[];
  function field(limit){
    let v=0;
    for(let j=0;j<limit&&i<data.length;j++){
      const a=data[i++];v+=(a&127)*2**(7*j);
      if(a<128)return v;
    }
    throw Error('Invalid binary workbook header.');
  }
  while(i<data.length){
    const start=i,type=field(2),length=field(4),end=i+length;
    if(end>data.length)throw Error('Incomplete binary workbook record.');
    if(type===156&&length>=24&&int(i)<=2&&int(i+4)===0&&int(i+8)>0&&int(i+8)<=65535){
      const rel=int(i+12),pos=i+16+2*rel;
      if(rel>=1&&rel<=255&&pos+4<=end&&int(pos)>=1&&int(pos)<=31&&pos+4+int(pos)*2===end){
        const size=length-4;
        const head=Uint8Array.from(size<128?[156,1,size]:[156,1,(size&127)|128,size>>>7]);
        chunks.push(data.subarray(last,start),head,data.subarray(i,i+4),data.subarray(i+8,end));
        last=end;
      }
    }
    i=end;
  }
  if(!chunks.length)return bytes;
  chunks.push(data.subarray(last));
  const normalized=new Uint8Array(chunks.reduce((n,part)=>n+part.length,0));
  i=0;for(const part of chunks){normalized.set(part,i);i+=part.length}
  const files=Codec.unzipSync(bytes,{filter:item=>item.name.startsWith('xl/')||item.name==='[Content_Types].xml'||item.name.startsWith('_rels/')});
  files[path]=normalized;
  warnings.add('Early binary sheet identifiers were converted to the current Excel layout.');
  return Codec.zipSync(files,{level:0});
}

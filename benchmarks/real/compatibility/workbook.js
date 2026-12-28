// Build this with the worksheet's XML and reference helpers. Inspect stored
// definitions only. Results, drawings, queries and macros play no role.
const MiB=1024*1024;
const limits={file:16*MiB,part:20*MiB,expanded:32*MiB,sheets:512,formulas:250000,length:32768,names:4096};
class Limit extends Error{}
function requirePart(condition){
  if(!condition)throw Error('Invalid workbook part');
}

function* worksheetParts(bytes){
  let expanded=0;
  const paths=new Set();
  const workbook='xl/workbook.xml',links='xl/_rels/workbook.xml.rels';
  const files=unzipSync(bytes,{filter({name,originalSize}){
    if(name!==workbook&&name!==links&&!/^xl\/worksheets\/[^/\\]+\.xml$/.test(name))return false;
    expanded+=originalSize;
    if(paths.size>=limits.sheets+2||expanded>limits.expanded||originalSize>limits.part)throw new Limit();
    requirePart(!paths.has(name));
    paths.add(name);
    return true;
  }});
  const root=xmlPart(files,workbook).documentElement;
  requirePart(root.localName==='workbook');
  const sources=new Map();
  for(const rel of descendants(xmlPart(files,links),'Relationship')){
    const id=attr(rel,'Id');
    requirePart(id&&!sources.has(id));
    sources.set(id,rel);
  }
  const seen=new Set();
  for(const tab of descendants(child(root,'sheets'),'sheet')){
    const link=sources.get(relAttr(tab));
    requirePart(link);
    if(!attr(link,'Type').endsWith('/worksheet'))continue;
    requirePart(attr(link,'TargetMode').toLowerCase()!=='external');
    const part=pathOfPart(workbook,attr(link,'Target'));
    requirePart(paths.has(part)&&!seen.has(part));
    seen.add(part);
    const sheet=xmlPart(files,part).documentElement;
    requirePart(sheet.localName==='worksheet');
    const cells=child(sheet,'sheetData');
    requirePart(cells);
    yield {cells,hidden:['hidden','veryHidden'].includes(attr(tab,'state'))};
  }
}

function* stored(input){
  for(const {cells,hidden} of worksheetParts(input)){
    yield {hidden};
    // A shared formula can have thousands of empty followers. The anchor
    // contains the only definition and counts once, like an array formula.
    for(const f of cells.getElementsByTagNameNS('*','f')){
      const cell=f.parentNode,row=cell?.parentNode;
      if(cell?.localName!=='c'||row?.localName!=='row'||row.parentNode!==cells||f.namespaceURI!==cells.namespaceURI)continue;
      const text=f.textContent.trim();
      if(text)yield text;
      else if(attr(f,'t')==='shared')yield null;
      else yield ''; // An empty formula tag may accompany a stored array result.
    }
  }
}
function* nativeCells(sheet){
  if(sheet.cells!=null){
    // serializeBook switches to cell triples for large or sparse grids.
    // Keep only formula candidates and honor the last write to each cell.
    requirePart(Array.isArray(sheet.cells));
    const cells=new Map();
    for(const item of sheet.cells){
      requirePart(Array.isArray(item)&&item.length===3);
      const [x,y,value]=item;
      requirePart(Number.isInteger(x)&&x>=0&&x<16384&&Number.isInteger(y)&&y>=0&&y<1048576&&typeof value==='string');
      const key=y*16384+x;
      if(/^[=+@]/.test(value))cells.set(key,value);
      else cells.delete(key);
      if(cells.size>limits.formulas)throw new Limit();
    }
    yield* cells.values();
    return;
  }
  requirePart(Array.isArray(sheet.rows));
  for(const row of sheet.rows){
    if(row==null)continue;
    requirePart(Array.isArray(row));
    for(const value of row){
      if(value==null)continue;
      requirePart(typeof value==='string');
      if(/^[=+@]/.test(value))yield value;
    }
  }
}
function* native(bytes){
  const book=JSON.parse(new TextDecoder('utf-8',{fatal:true}).decode(bytes));
  requirePart(book?.version===2&&Array.isArray(book.sheets));
  for(const sheet of book.sheets){
    yield {hidden:!!sheet.hidden};
    for(const value of nativeCells(sheet)){
      const text=worksheetScan.inputText(value);
      if(text.startsWith('=')&&text.length>1)yield text;
    }
  }
}

// The returned counts keep neither workbook identifiers nor user text.
// Only the public index can supply names. A custom name may identify the
// author, so count distinct unlisted names locally and discard the strings.
export async function inventory(file,index,signal,progress){
  if(!/\.(?:xlsx|xlsm|khartoum)$/i.test(file.name))return {error:'type'};
  if(file.size>limits.file)return {error:'size'};
  try{
    const bytes=new Uint8Array(await file.arrayBuffer());
    if(signal?.aborted)return null;
    const input=/\.khartoum$/i.test(file.name)?native(bytes):stored(bytes);
    const out={sheets:0,hidden:0,formulas:0,shared:0,empty:0,withCalls:0,unknown:0,known:new Map()};
    const other=new Set();
    let deadline=performance.now()+40,nextStatus=deadline+400;
    for(const item of input){
      if(performance.now()>deadline){
        if(progress&&deadline>=nextStatus&&!signal?.aborted){
          progress(out.sheets,out.formulas);
          nextStatus=deadline+500;
        }
        await new Promise(resolve=>setTimeout(resolve,0));
        deadline=performance.now()+40;
      }
      if(signal?.aborted)return null;
      if(item===null){out.shared++;continue}
      if(item===''){out.empty++;continue}
      if(typeof item!=='string'){
        if(++out.sheets>limits.sheets)throw new Limit();
        if(item.hidden)out.hidden++;
        continue;
      }
      if(++out.formulas>limits.formulas||item.length>limits.length)throw new Limit();
      if(!item.includes('('))continue;
      const names=worksheetScan.calls(item,index);
      if(names.length)out.withCalls++;
      for(const name of names){
        if(index.has(name))out.known.set(name,(out.known.get(name)||0)+1);
        else if(other.add(name).size>limits.names)throw new Limit();
      }
    }
    requirePart(out.sheets);
    out.unknown=other.size;
    return out;
  }catch(error){
    return {error:error instanceof Limit?'limit':'format'};
  }
}

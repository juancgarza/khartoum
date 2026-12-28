"use strict";
const fileEncodings=[['utf-8','UTF-8'],['utf-16le','UTF-16 LE'],['utf-16be','UTF-16 BE'],
  ['windows-1252','Western European · 1252'],['windows-1250','Central European · 1250'],
  ['windows-1251','Cyrillic · 1251'],['shift_jis','Japanese · Shift JIS'],['gbk','Chinese · GBK'],
  ['big5','Chinese · Big5'],['euc-kr','Korean · EUC-KR']];
const textFileNS='urn:khartoum:text-files:1';
function textFileRequest(request){
  return request[0]==='IMPORTTEXT'||request[0]==='IMPORTCSV';
}
function textFileRequests(){
  return (model.requests||[]).filter(textFileRequest);
}
function textFileSize(file){return new TextEncoder().encode(file.text).length}
function checkTextFiles(source){
  const list=source.textFiles;
  if(list==null)return;
  if(!Array.isArray(list)||list.length>64)throw Error('Attach up to 64 text sources.');
  const seen=new Set();
  let size=0;
  for(const f of list){
    if(!f||typeof f.path!=='string'||!f.path.trim()||/[\x00-\x1f]/.test(f.path)||f.path.length>4096||
      Array.from(f.path).length>2048||seen.has(f.path))throw Error('Use a unique file label up to 2,048 characters.');
    seen.add(f.path);
    if(!fileEncodings.some(([value])=>value===f.encoding)||typeof f.text!=='string'||f.text.includes('\0')||
       f.embed!=null&&typeof f.embed!=='boolean')throw Error('Choose a text file and its character encoding.');
    const bytes=textFileSize(f);
    if(bytes>4194304)throw Error('Use up to 4 MiB of decoded text in each file.');
    size+=bytes;
    if(size>12582912)throw Error('Keep up to 12 MiB of text sources per workbook.');
  }
}
function revisedTextFiles(source){
  const list=(book.textFiles||[]).filter(f=>f.path!==source.path);
  list.push(source);
  checkTextFiles({textFiles:list});
  return list;
}
// Only files explicitly marked for inclusion are stored with an XLSX copy.
// Each part stays below the custom XML read limit. Bytes are base64 so XML
// normalization never changes literal CR/LF, tabs, or quotes in the text.
function writeTextFiles(files,rels,warnings){
  checkTextFiles(book);
  let next=1;
  for(const file of book.textFiles){
    if(!file.embed){
      warnings.add('Text sources omitted. Reattach them to refresh file formulas or export a Khartoum workbook.');
      continue;
    }
    const bytes=new TextEncoder().encode(file.text),size=1048576,parts=Math.max(1,Math.ceil(bytes.length/size));
    for(let n=0;n<parts;n++){
      const xml=newDocument('source',textFileNS),root=xml.documentElement;
      root.setAttribute('path',file.path);
      root.setAttribute('encoding',file.encoding);
      root.setAttribute('part',n);
      root.setAttribute('parts',parts);
      root.textContent=toBase64(bytes.subarray(n*size,(n+1)*size));
      while(files['customXml/item'+next+'.xml'])next++;
      const path='customXml/item'+next+'.xml';
      savePart(files,path,xml);
      addRelationship({rels},'customXml','../'+path);
      next++;
    }
  }
}
function readTextFiles(target,files,rels,warnings){
  const sources=new Map();
  let total=0;
  try{
    for(const link of rels.values()){
      const bytes=files[link.target];
      if(link.type!=='customXml'||link.external||!bytes||bytes.length>2097152)continue;
      if(!Codec.strFromU8(bytes.subarray(0,1024)).includes(textFileNS))continue;
      const node=xmlPart(files,link.target).documentElement;
      if(node.namespaceURI!==textFileNS||node.localName!=='source')continue;
      const path=attr(node,'path'),encoding=attr(node,'encoding'),n=+attr(node,'part'),count=+attr(node,'parts');
      if(!Number.isInteger(n)||!Number.isInteger(count)||count<1||count>4||n<0||n>=count)throw Error();
      if(!sources.has(path))sources.set(path,{encoding,parts:Array(count).fill(null)});
      const source=sources.get(path);
      if(source.encoding!==encoding||source.parts.length!==count||source.parts[n]||sources.size>64)throw Error();
      const chunk=fromBase64(node.textContent);
      total+=chunk.length;
      if(chunk.length>1048576||total>12582912||n<count-1&&chunk.length!==1048576)throw Error();
      source.parts[n]=chunk;
    }
    if(!sources.size)return;
    const textFiles=[];
    for(const [path,{parts,encoding}] of sources){
      const data=new Uint8Array(parts.reduce((n,part)=>n+part.length,0));
      parts.forEach((part,j)=>data.set(part,j*1048576));
      const text=new TextDecoder('utf-8',{fatal:true,ignoreBOM:true}).decode(data);
      // Sharing a source with a subsequent XLSX copy requires a fresh choice.
      textFiles.push({path,encoding,text});
    }
    checkTextFiles({textFiles});target.textFiles=textFiles;
  }catch{warnings.add('invalid attached text sources')}
}

function textFilePanel(){
  const ui=panel('Text file sources','Done'),list=element('div','text-sources');
  ui.dialog.classList.add('text-manager');
  const attach=(path,encoding)=>{ui.dialog.close();textImportPanel({mode:'source',path,encoding})};
  function draw(){
    list.replaceChildren();
    for(const [op,path,encoding] of textFileRequests()){
      const box=element('div','text-source');
      box.append(element('strong','',path),element('small','',op+' · '+encoding+' · waiting for a local copy'),
        action('Attach file…',()=>attach(path,encoding)));
      list.append(box);
    }
    for(const file of book.textFiles||[]){
      const box=element('div','text-source');
      const share=checkBox('Include complete source in Excel copies',!!file.embed);
      share.el.onchange=()=>attempt(()=>{
        const value={...file,embed:share.el.checked};
        change(()=>{book.textFiles=revisedTextFiles(value)},true);
        draw();
      });
      const preview=element('details'),excerpt=element('pre','',file.text.slice(0,800)+(file.text.length>800?'…':''));
      preview.append(element('summary','','Preview saved text'),excerpt);
      box.append(element('strong','',file.path),element('small','',file.encoding+' · '+readableSize(textFileSize(file))),
        preview,share.row,group(action('Replace…',()=>attach(file.path,file.encoding)),
          action('Insert formula…',()=>{ui.dialog.close();textImportPanel({mode:'formula',source:file})}),
          action('Forget',()=>{
            change(()=>{
              book.textFiles=book.textFiles.filter(f=>f.path!==file.path);
              if(!book.textFiles.length)delete book.textFiles;
            });
            draw();
          })));
      list.append(box);
    }
    if(!list.childElementCount)list.append(element('p','','No text files attached. Start with a CSV or delimited text file.'));
  }
  ui.content.append(element('p','','IMPORTCSV and IMPORTTEXT read local copies. Replace a file to update its formulas. Paths and URLs are labels only.'),
    action('Attach a file…',()=>attach()),list,element('small','','The workbook saves the entire file, including unused rows. Excel copies omit source files unless you choose to include them here.'));
  draw();ui.open();
}

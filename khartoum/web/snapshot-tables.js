'use strict';
// Keep the ordinary styles, relationship IDs and table definitions from
// the worksheet exporter. Only the data rows are different. Write literal
// cells directly, without building another million-cell calculation model.
function snapshotTablePages(descriptor){
  const maximum=Math.floor(blockLimit/descriptor.columns.length)-1;
  const capacity=Math.ceil(descriptor.count/Math.max(1,Math.ceil(descriptor.count/maximum)));
  const it=descriptor.rows(),pages=[];
  for(let start=0;start<descriptor.count;start+=capacity){
    const name=descriptor.name+(start?String(pages.length+1):'');
    pages.push({...descriptor,name,count:Math.min(capacity,descriptor.count-start),it,
      last:start+capacity>=descriptor.count});
  }
  return pages;
}
function snapshotTableShell(meta,page,rows){
  return snapshotReportSheet(meta,page.name,page.title,page.columns,page.widths,rows,page.caption);
}
function snapshotCellXML(value,addr){
  if(value==null||value==='')return '';
  if(typeof value==='number'){
    if(!Number.isFinite(value))throw Error('Check the report totals.');
    return '<c r="'+addr+'"><v>'+value+'</v></c>';
  }
  if(typeof value==='boolean')return '<c r="'+addr+'" t="b"><v>'+Number(value)+'</v></c>';
  if(typeof value!=='string'||value.length>32767)throw Error('The report contains an invalid or oversized text field.');
  const text=escapeExcelText(value).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
    .replaceAll('\r','&#13;').replace(/[\ufffe\uffff]/g,c=>'_x'+c.charCodeAt(0).toString(16)+'_');
  return '<c r="'+addr+'" t="inlineStr"><is><t xml:space="preserve">'+text+'</t></is></c>';
}
function snapshotTableData(xml,page){
  const sheet=firstTag(xml,'sheetData'),stub=sheet.lastElementChild;
  if(attr(stub,'r')!=='6')throw Error('Unexpected report template.');
  stub.remove();
  const marker='</sheetData>',body=new XMLSerializer().serializeToString(xml.documentElement);
  const pos=body.indexOf(marker);
  if(pos<0)throw Error('The report template has no row section.');
  const pieces=['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',body.slice(0,pos)];
  const names=page.columns.map((_,j)=>col(j));
  let chunk='';
  for(let i=0;i<page.count;i++){
    const {value:values,done}=page.it.next();
    if(done||values.length!==names.length)throw Error('Incomplete report row.');
    const r=i+6;
    chunk+='<row r="'+r+'">';
    for(let j=0;j<names.length;j++)chunk+=snapshotCellXML(values[j],names[j]+r);
    chunk+='</row>';
    if(chunk.length>262144){pieces.push(chunk);chunk=''}
  }
  if(page.last&&!page.it.next().done)throw Error('Unexpected extra report rows.');
  pieces.push(chunk,body.slice(pos));
  return Codec.strToU8(pieces.join(''));
}
function snapshotTableBytes(name,meta,descriptors){
  const pages=descriptors.flatMap(snapshotTablePages);
  const sheets=pages.map(page=>snapshotTableShell(meta,page,[[1]]));
  const files=Codec.unzipSync(snapshotReportBytes({name,index:0,sheets}));
  for(const [i,page] of pages.entries()){
    const path='xl/worksheets/sheet'+(i+1)+'.xml',name='xl/tables/table'+(i+1)+'.xml';
    const sheet=xmlPart(files,path),table=xmlPart(files,name),end=ref(page.columns.length-1,page.count+4);
    if(attr(table.documentElement,'name')!==meta.prefix+page.name)throw Error('Unexpected report table order.');
    table.documentElement.setAttribute('ref','A5:'+end);
    firstTag(table,'autoFilter').setAttribute('ref','A5:'+end);
    firstTag(sheet,'dimension')?.setAttribute('ref','A1:'+end);
    savePart(files,name,table);
    files[path]=snapshotTableData(sheet,page);
  }
  return Codec.zipSync(files,{level:4});
}

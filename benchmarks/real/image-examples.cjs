// Compare each cached web picture with the media selected by a live
// calculation. The only images available are the source XLSX's own bytes.
// Reopen a fresh export, then repeat all checks in the same offline browser.
'use strict';
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.IMAGE_FILES||path.join(root,'benchmarks/.out/pictures'));
const examples=[
  ['im0','32675d33090dd506c641b3c818f1c763df0e9c98e06fc9836fdd55e1eb366126',37,3],
  ['im1','e558cc6f8492ea9dbfa4f2496236d139202ff78a6800749d547bae63636d8b18',24,0]
];
const get=name=>download({
  im0:'https://cdn.ablebits.com/excel-tutorials-examples/excel-image-function.xlsx',
  im1:'https://exceljet.net/functions/image-function/workbooks/exceljet_image_function.xlsx'
}[name]);
async function check({encoded,verbose}){
  const bytes=fromBase64(encoded),files=unpackWorkbook(bytes);
  const wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
  const path='xl/richData/rdRichValueWebImage.xml',parts=relationships(files,path);
  const images=descendants(xmlPart(files,path),'webImageSrd').map(node=>{
    const rel=parts.get(child(node,'blip').getAttributeNS(nsRel,'id'));
    if(rel?.external||rel?.type!=='image')throw Error('Embedded image required');
    return toBase64(files[rel.target]);
  });
  const fields=descendants(xmlPart(files,'xl/richData/rdrichvaluestructure.xml'),'s').map(s=>childrenNamed(s,'k').map(k=>attr(k,'n')));
  const records=descendants(xmlPart(files,'xl/richData/rdrichvalue.xml'),'rv').map(v=>{
    const values=childrenNamed(v,'v');
    return Object.fromEntries(fields[+attr(v,'s')].map((k,i)=>[k,values[i].textContent]));
  });
  const meta=xmlPart(files,'xl/metadata.xml');
  const rich=descendants(meta,'futureMetadata').find(n=>attr(n,'name')==='XLRICHVALUE');
  const bindings=descendants(rich,'rvb').map(el=>records[+attr(el,'i')]);
  const slots=descendants(firstTag(meta,'valueMetadata'),'rc').map(el=>bindings[+attr(el,'v')]);
  const cases=[],queries=[];
  for(const [i,tab] of descendants(wb,'sheet').entries()){
    const xml=xmlPart(files,rels.get(tab.getAttributeNS(nsRel,'id')).target);
    for(const c of descendants(xml,'c')){
      const addr=attr(c,'r'),[x,y]=position(addr),f=child(c,'f');
      if(c.hasAttribute('vm'))cases.push({i,x,y,addr,formula:!!f,record:slots[+attr(c,'vm')-1]});
      else if(f?.textContent.includes('XLOOKUP('))queries.push({i,x,y,addr,expected:child(c,'v').textContent});
    }
  }
  async function test(data){
    loadBook(fromExcel(data,'Picture checks'));
    let pictures=0,lookups=0;
    const issues=[],signatures=[];
    for(const {i,x,y,addr,formula,record} of cases){
      if(book.index!==i)switchTo(i);
      const result=model.getCell(i,y+1,x+1),info=result?.rich?.picture,raw=model.getCellContent(i,y+1,x+1);
      const asset=assetByKey(info?.key);
      const expected=images[+record.WebImageIdentifier];
      const sizes=info&&info.sizing===+record.ImageSizing&&info.height===+(record.ImageHeight||0)&&info.width===+(record.ImageWidth||0);
      if(asset?.data!==expected||!sizes||record.Text&&result.text!==record.Text||formula!==raw.startsWith('=')){
        issues.push({i,addr,asset:asset?.data===expected,sizes,text:!record.Text||record.Text===result?.text,formula});
        continue;
      }
      const img=new Image();img.src=pictureURL(asset);
      try{await img.decode()}catch{issues.push({i,addr,decode:false});continue}
      signatures.push([raw,result.text,img.naturalWidth,img.naturalHeight]);pictures++;
    }
    for(const {i,x,y,addr,expected} of queries){
      const cell=model.getCell(i,y+1,x+1);
      if(cell?.text===expected)lookups++;else issues.push({i,addr,lookup:false});
    }
    return {pictures,lookups,issues,signatures:JSON.stringify(signatures)};
  }
  const a=await test(bytes),b=await test(excelBytes());
  return {cases:cases.length,formulas:cases.filter(v=>v.formula).length,matched:a.pictures,reopened:b.pictures,
    lookups:queries.length,lookupHits:a.lookups,stable:a.signatures===b.signatures&&a.pictures===b.pictures&&
      a.lookups===queries.length&&a.lookups===b.lookups,issues:verbose?[...a.issues,...b.issues]:[]};
}
function verify(name,{issues,...r},n,lookups){
  console.log(name,r.matched+'/'+n,'pictures,',r.lookupHits+'/'+lookups,'lookups,',r.reopened,'on reopen',r.stable?'stable':'changed');
  if(issues.length)console.log(JSON.stringify(issues));
  assert.equal(r.cases,n);assert.equal(r.lookups,lookups);return r;
}
runExamples({suite:'pictures',folder,examples,get,check,verify}).catch(err=>{console.error(err);process.exitCode=1});

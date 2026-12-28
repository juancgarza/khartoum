// Public, hash-pinned rich text and annotation fixtures. Compare complete
// run contents and comment metadata in memory. Publish only counts.
'use strict';
const assert=require('node:assert/strict'),path=require('node:path');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.REVIEW_FILES||path.join(root,'benchmarks/.out/reviews'));
// Count styled segments at each cell, including repeated shared strings.
const examples=[
  ["ClosedXML-UsingRichText","b993d4d2f2f881aef12ef1beadb942b3a65bc4c12163a668c138dbbd888285ac","https://raw.githubusercontent.com/ClosedXML/ClosedXML/057f5976c788d97e8eac86d1a528bd5411d9386e/ClosedXML.Tests/Resource/Examples/Styles/UsingRichText.xlsx",0,19,0],
  ["ClosedXML-kanji-with-new-line-output","f83f7e3ef96635c327a71c6ee5715dcd08c3083fe162f970ed437cf9d447ed12","https://raw.githubusercontent.com/ClosedXML/ClosedXML/057f5976c788d97e8eac86d1a528bd5411d9386e/ClosedXML.Tests/Resource/Other/RichText/kanji-with-new-line-output.xlsx",0,1,0],
  ["lo-threadedComment","47f1813c00f19e88e202f5915b419a0c2e5e2768f95524af0cb11634612d5158","https://raw.githubusercontent.com/LibreOffice/core/d6611c3ccc6458288914ec22078c46fbafaddbce/sc/qa/unit/data/xlsx/threadedComment.xlsx",1,0,2],
  ["apache-SimpleWithComments","d7d337b3436e863487d26439a57ef749950c599862325d7bce7e830acf1df0ba","https://raw.githubusercontent.com/apache/poi/6776fd3a34045d7cb1b2f9539b34ef9dccddbc59/test-data/spreadsheet/SimpleWithComments.xlsx",3,0,0],
  ["ClosedXML-AddingComments","1bfbb2c914344005ba062b1078febd64fbfd1e2a16bb101979265a6ebee27fbc","https://raw.githubusercontent.com/ClosedXML/ClosedXML/057f5976c788d97e8eac86d1a528bd5411d9386e/ClosedXML.Tests/Resource/Examples/Comments/AddingComments.xlsx",28,0,0]
];
function check({encoded,verbose}){
  const bytes=fromBase64(encoded);
  function snapshot(){
    const text=[],notes=[],comments=[];
    for(const [i,s] of book.sheets.entries()){
      for(const addr of Object.keys(s.runs||{}).sort()){
        const [x,y]=position(addr),v=model.getCell(i,y+1,x+1)?.text;
        if(!validTextRuns(v,s.runs[addr]))throw Error('Rich text does not match the displayed value');
        text.push([i,addr,v,s.runs[addr]]);
      }
      for(const addr of Object.keys(s.notes||{}).sort())
        notes.push([i,addr,s.notes[addr],s.noteDetails[addr].author,s.noteDetails[addr].runs]);
      for(const addr of Object.keys(s.threads||{}).sort()){
        const t=s.threads[addr];
        if(s.notes?.[addr])throw Error('Duplicated a fallback annotation');
        for(const message of t.messages)comments.push([i,addr,t.resolved,message]);
      }
    }
    return {text,notes,comments};
  }
  loadBook(fromExcel(bytes,'Review'));
  const a=snapshot();
  const exported=excelBytes(),files=unpackWorkbook(exported);
  const records=Object.entries(files).filter(([path])=>/^xl\/threadedComments\/.*\.xml$/.test(path));
  let linked=0;
  if(records.length){
    const people=new Set(descendants(xmlPart(files,'xl/persons/person.xml'),'person').map(p=>attr(p,'id')));
    for(const [path] of records)for(const m of descendants(xmlPart(files,path),'threadedComment')){
      if(people.has(attr(m,'personId')))linked++;
    }
  }
  const richRuns=a.text.reduce((n,row)=>n+row[3].filter(r=>Object.keys(r.style).length).length,0);
  loadBook(fromExcel(exported,'Reopened'));
  const b=snapshot(),hit=key=>a[key].filter((row,j)=>JSON.stringify(row)===JSON.stringify(b[key][j])).length;
  const notes=a.notes.length,richCells=a.text.length,comments=a.comments.length;
  return {cases:notes+richCells+comments,notes,richCells,richRuns,comments,linked,
    matched:hit('notes')+hit('text')+hit('comments'),stable:JSON.stringify(a)===JSON.stringify(b)};
}
function verify(name,data,url,notes,runs,comments){
  if(process.argv.includes('--verbose'))console.log(name,data);
  assert.equal(data.notes,notes,name+' notes');
  assert.equal(data.comments,comments,name+' threads');
  assert.equal(data.linked,comments,name+' authors');
  assert.equal(data.richRuns,runs,name+' rich runs');
  return data;
}
if(require.main===module)runExamples({suite:'reviews',folder,examples,get:name=>download(examples.find(row=>row[0]===name)[2]),check,verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};

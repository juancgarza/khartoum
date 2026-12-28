const {execFileSync}=require('node:child_process');
require('./harness.cjs')('Phonetic guides, scripts, editing and Excel offsets',async({p,assert,run,menu,press,go})=>{
  const sample='🐴東京 馬屋-42',expected='🐴トウキョウ ウマヤ-42';
  const baseline=await run(sample=>{
    loadBook({name:'Guides',index:0,sheets:[sheet('Tokyo',[
      [sample,'賀','=PHONETIC(A1:B1)','=PHONETIC(A1)','2'],
      ['水','🐴','=PHONETIC(A2:B2)','','1']
    ])]});
    const files=unpackWorkbook(excelBytes()),path='xl/worksheets/sheet1.xml';
    const xml=xmlPart(files,path),get=addr=>descendants(xml,'c').find(n=>attr(n,'r')===addr);
    const add=(n,sb,eb,text)=>xmlChild(xmlChild(n,'rPh',{sb,eb}),'t',{},text);
    const a=child(get('A1'),'is');
    add(a,2,4,'とうきょう');add(a,5,7,'うまや');
    xmlChild(a,'phoneticPr',{fontId:0,type:'fullwidthKatakana'});
    add(child(get('B2'),'is'),1,2,'horse');
    const b=get('B1');
    b.replaceChildren();b.setAttribute('t','s');xmlChild(b,'v',{},'0');
    const sst=newDocument('sst'),si=xmlChild(sst.documentElement,'si');
    xmlChild(xmlChild(si,'r'),'t',{},'賀');add(si,0,1,'が');
    xmlChild(si,'phoneticPr',{fontId:0,type:'halfwidthKatakana'});
    savePart(files,'xl/sharedStrings.xml',sst);
    savePart(files,path,xml);
    loadBook(fromExcel(Codec.zipSync(files),'Guides'));
    return [raw(0,0),valueAt(2,0),valueAt(3,0),valueAt(2,1),book.importWarnings];
  },sample);
  assert.deepEqual(baseline,[sample,expected+'ｶﾞ',expected,'水🐴',['invalid phonetic guides']]);
  const bytes=Buffer.from(await run(()=>Array.from(excelBytes())));
  if(process.env.OPENPYXL)execFileSync('python3',['-c',`
from zipfile import ZipFile
from io import BytesIO
import sys,openpyxl,xml.etree.ElementTree as ET
from openpyxl.cell.text import Text
b=BytesIO(sys.stdin.buffer.read())
s=openpyxl.load_workbook(b,data_only=True).active
assert s['A1'].value=='🐴東京 馬屋-42' and s['C1'].value=='🐴トウキョウ ウマヤ-42ｶﾞ'
root=ET.fromstring(ZipFile(b).read('xl/worksheets/sheet1.xml'))
a=Text.from_tree(root.find('.//{*}c[@r="A1"]/{*}is'))
assert a.phoneticPr.type=='fullwidthKatakana'
assert [(r.sb,r.eb,r.t) for r in a.rPh]==[(2,4,'とうきょう'),(5,7,'うまや')]
`],{input:bytes});
  const read=()=>run(()=>valueAt(2,0));
  await run(()=>loadBook(fromExcel(excelBytes(),'Guides')));
  await go('A1');await menu('Format','Phonetic guide…');
  const editor=p.locator('.guide-editor');
  assert.equal(await editor.locator('ruby').count(),2);
  await editor.getByLabel('Script').selectOption('Hiragana');
  await editor.getByText('馬屋 · うまや').click();
  await editor.getByLabel('Reading',{exact:true}).fill('うまごや');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-guides.png'});
  await editor.locator('.primary').click();
  assert.equal(await read(),'🐴とうきょう うまごや-42ｶﾞ');
  await press('Control+z');
  assert.equal(await read(),expected+'ｶﾞ');
  await run(()=>writeCells(()=>set(0,0,'Osaka')));
  assert.equal(await read(),'Osakaｶﾞ');
  await press('Control+z');
  assert.equal(await read(),expected+'ｶﾞ');
  await go('A2');await menu('Format','Phonetic guide…');
  await editor.getByLabel('Reading',{exact:true}).fill('みず');
  await editor.locator('.primary').click();
  assert.equal(await run(()=>valueAt(2,1)),'みず🐴');
  await go('A2');await menu('Format','Phonetic guide…');
  await editor.getByText('Clear all').click();await editor.locator('.primary').click();
  assert.equal(await run(()=>valueAt(2,1)),'水🐴');
  await press('Control+z');
  assert.deepEqual(await run(()=>{
    sortRecords([0,0,4,1],[{x:4,order:1}]);
    return [valueAt(2,0),valueAt(2,1)];
  }),['みず🐴',expected+'ｶﾞ']);
  assert.deepEqual(await run(()=>{
    selectRect([0,1,2,1]);const clip=captureRange();
    selectRect([0,3,0,3]);pasteCells('all',clip);
    fillRange([0,3,2,3],[0,3,2,4],false);
    selectRect([0,0,0,0]);shiftGrid('column',false);
    loadBook(JSON.parse(serializeBook()));
    return [valueAt(3,3),valueAt(3,4),current().readings.B4.runs[0].start];
  }),[expected+'ｶﾞ',expected+'ｶﾞ',2]);
  await run(()=>{selectRect([1,3,1,3]);const cut=captureRange(true);selectRect([1,400,1,400]);pasteCells('all',cut);loadBook(JSON.parse(serializeBook()))});
  assert.deepEqual(await run(()=>[current().readings.B4??null,current().readings.B401.runs[1].text]),[null,'うまや']);
  assert.equal(await run(()=>{
    const bad=JSON.parse(serializeBook());bad.sheets[0].readings.B401.runs[1].start=1;
    try{validateWorkbook(decodeBook(bad));return false}catch(e){return /Invalid phonetic guide/.test(e.message)}
  }),true);
});

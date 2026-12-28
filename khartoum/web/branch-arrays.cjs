'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Vector choices, ordered tests and first matching cases',async({p,run,assert,exportFile,openFile,press})=>{
  await run(()=>loadBook({name:'Casting',index:0,sheets:[sheet('Casting',[
    ['Points','Stage','','Backwards','','Band','Rate','Tickets','Fee'],
    ['73','East','','=CHOOSE({1,2},B2:B5,A2:A5)','','=IFS(A2:A5>=90,"A",A2:A5>=80,"B",TRUE,"C")',
      '=SWITCH(F2#,"A",3,"B",2,"C",1,0)','=CHOOSE(G2#,10,20,30)','=SUM(CHOOSE(G2#,10,20,30))'],
    ['94','North'],['87','West'],['80','South'],[],
    ['=VLOOKUP("north",CHOOSE({1,2},B2:B5,A2:A5),2,FALSE)','','=SUM(IFS(A2:A5>=90,3,A2:A5>=80,2,TRUE,1))'],
    ['=CHOOSE({0,3,2,1},1/0,77)'],
    ['=SWITCH({1,2,3,4},1,11,2,22,3,33)'],
    ['=IFS({1,0,#N/A,1},8,TRUE,1/0)'],
    ['=SWITCH({1;2},1,{10,11},2,{20,21})']
  ])]}));
  const read=range=>run(r=>{
    const out=[];areaRange(rangeOf(r),(x,y)=>out.push(model.getCell(book.index,y+1,x+1)?.text));return out;
  },range);
  const check=async()=>{
    assert.deepEqual(await read('D2:H5'),[
      'East','73','C','1','10','North','94','A','3','30',
      'West','87','B','2','20','South','80','B','2','20']);
    assert.deepEqual(await read('I2'),['80']);
    assert.deepEqual(await read('A7:C7'),['94',undefined,'8']);
    assert.deepEqual(await read('A8:D8'),['#VALUE!','#VALUE!','77','#DIV/0!']);
    assert.deepEqual(await read('A9:D9'),['11','22','33','#N/A']);
    assert.deepEqual(await read('A10:D10'),['8','#DIV/0!','#N/A','8']);
    assert.deepEqual(await read('A11:B12'),['10','11','20','21']);
  };
  await check();
  const saved=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Casting.xlsx',saved);
  const xml=strFromU8(unzipSync(saved)['xl/worksheets/sheet1.xml']);
  for(const [range,name] of [['D2:E5','CHOOSE'],['F2:F5','_xlfn.IFS'],['G2:G5','_xlfn.SWITCH'],['C7','SUM']])
    assert.ok(xml.includes('<f t="array" ref="'+range+'">'+name+'('),range);
  await openFile('Reopened.xlsx',saved);
  await p.waitForFunction(()=>book.name==='Reopened');
  await check();
  await run(()=>writeCells(()=>set(0,1,'96')));
  assert.deepEqual(await read('D2:I2'),['East','96','A','3','30','100']);
  assert.deepEqual(await read('C7'),['10']);
  await press('Control+z');await check();
});

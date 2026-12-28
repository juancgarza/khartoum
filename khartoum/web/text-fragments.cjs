'use strict';
const fs=require('node:fs'),path=require('node:path'),{strFromU8,unzipSync}=require('fflate');
require('./harness.cjs')('Excel compatibility · retain split UTF-16 units through calculation, copy, manual mode and file exchange',
async({run,p,assert,go,exportFile,openFile,press})=>{
  const high='\ud83d',low='\udc0e',horse='🐎',marker='_xD83D_',ctrl='\x01u55357';
  const range=async(row,n)=>JSON.parse(await run(([row,n])=>JSON.stringify(seq(n).map(x=>model.getCell(0,row,x+1)?.text)),[row,n]));
  const xml=b=>strFromU8(unzipSync(b)['xl/worksheets/sheet1.xml']);
  const open=async(name,bytes)=>{
    await openFile(name+'.xlsx',bytes);await p.waitForFunction(name=>book.name===name,name);
  };
  await run(()=>{
    const s=sheet('Text',[
      ['🐎','=MID(A1,1,1)','=MID(A1,2,1)','=B1&C1','=CONCAT(B1:C1)','=TEXTJOIN("",TRUE,B1:C1)','=UNICODE(D1)'],
      ['=REPLACE(A1,2,0,"x")','=SUBSTITUTE(A2,"x","")','=B1=C1','=EXACT(B1,"�")','=FIND(C1,A1)','=LEN(B1&C1)','=UNICODE(C1)'],
      ['=MID(A1,{1,2},1)','','=CONCAT(A3#)'],
      ['�','𐀀𐐀','_xD83D_','\x01u55357','=C4&D4'],
      ['1','=IF(A5,B1,C1)&C1'],
      ['','','=A6&B6']
    ]);
    loadBook({name:'Fragments',compatibilityVersion:1,index:0,sheets:[s]});
  });
  const validate=async()=>{
    assert.deepEqual(await range(1,7),[horse,high,low,horse,horse,horse,'128014']);
    assert.deepEqual(await range(2,7),[high+'x'+low,horse,'FALSE','FALSE','2','2','#VALUE!']);
    assert.deepEqual(await range(3,3),[high,low,horse]);
    assert.deepEqual(await range(4,5),['�','𐀀𐐀',marker,ctrl,marker+ctrl]);
    assert.deepEqual(await range(5,2),['1',horse]);
  };
  await validate();
  await run(()=>writeCells(()=>set(0,4,'2')));
  assert.deepEqual(await range(5,2),['2',horse]);
  await p.click('#undo');
  await go('B1:C1');await run(()=>{captureRange()});await go('A6');await run(()=>pasteCells('values'));
  assert.deepEqual(await range(6,3),[high,low,horse]);
  await validate();
  const live=await exportFile('Excel workbook (.xlsx)'),flat=await exportFile('Excel values only (.xlsx)');
  for(const data of [live,flat]){
    const sheet=xml(data);
    assert.match(sheet,/_xd83d_/i);assert.match(sheet,/_xdc0e_/i);
    assert.match(sheet,/_x005f_xD83D_/i);
    assert.match(sheet,/🐎/u);
  }
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Fragments.xlsx'),live);
  await open('Live',live);await validate();
  assert.deepEqual(await range(6,3),[high,low,horse]);
  assert.equal(await run(()=>importChecks.get(book)?.changes||0),0);
  await open('Flat',flat);await validate();
  assert.deepEqual(await range(6,3),[high,low,horse]);
  await run(()=>writeCells(()=>set(2,5,'=A6&B6')));
  assert.deepEqual(await range(6,3),[high,low,horse]);
  await open('Manual',live);
  await run(()=>{
    change(()=>{book.calculation={...calculationDefaults,mode:'manual',onSave:false}});
    writeCells(()=>set(0,0,'🙂'));
  });
  assert.deepEqual(await range(3,3),[high,low,horse]);
  const held=await run(()=>serializeBook());
  await run(text=>loadBook(JSON.parse(text)),held);
  assert.deepEqual(await range(1,4),['🙂',high,low,horse]);
  assert.deepEqual(await range(3,3),[high,low,horse]);
  await press('F9');
  assert.deepEqual(await range(1,4),['🙂',high,'\ude42','🙂']);
  assert.deepEqual(await range(3,3),[high,'\ude42','🙂']);
  assert.deepEqual(await range(6,3),[high,low,horse]);
},{offline:true});

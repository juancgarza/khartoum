'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
const ExcelJS=require('exceljs');
require('./harness.cjs')('Classic formula intersection, fixed array entry, clipboard and XLSX ranges',
async({p,run,go,menu,press,click,assert,exportFile,openFile})=>{
  const wb=new ExcelJS.Workbook(),src=wb.addWorksheet('Classic');
  src.addRows([[-3],[-4],[-5]]);
  src.getCell('B2').value={formula:'ABS(A1:A3)',result:777};
  src.getCell('B3').value={formula:'SUM(A1:A3)',result:888};
  src.fillFormula('D6:E7','A1:A2*{2,3}',[101,102,103,104],'array');
  wb.definedNames.add("Classic!$A$1:$A$3","Amounts");
  // These came from older Excel with scalar formulas and stale values.
  src.getCell('S1').value={formula:'ISBLANK(Amounts)',result:true};
  src.getCell('S2').value={formula:'ABS(Amounts)',result:777};
  src.getCell('S3').value={formula:'"@"&ABS(Amounts)',result:'wrong'};
  src.getCell('S4').value={formula:'MAX(1,2,3,+Amounts)',result:777};
  src.fillFormula('S5:S5','COUNTIF(IF(A1:A3<0,A1:A3,0),-4)',[777],'array');
  const conditional='SUM(IF(A1:A3<-3,A1:A3,0))';
  src.getCell('P1').value={formula:conditional,result:888};
  src.getCell('P2').value={formula:conditional,result:888};
  src.getCell('R2').value={formula:'SUMPRODUCT(IFERROR(A1:A3,0))',result:999};
  src.getCell('R3').value={formula:'SUMPRODUCT(A1:A3,TRANSPOSE(A1:C1))',result:998};
  src.fillFormula('P3:P3',conditional,[888],'array');
  await openFile('Classic.xlsx',Buffer.from(await wb.xlsx.writeBuffer()));
  await p.waitForFunction(()=>book.name==='Classic');
  const values=area=>run(area=>{
    const vals=[];
    areaRange(rangeOf(area),(x,y)=>vals.push(valueAt(x,y)));
    return vals;
  },area);
  const tags=()=>run(()=>current().arrayTargets);
  const at=async addr=>{await go(addr);return run(()=>[bar.value,bar.readOnly,worksheetStatus()])};
  const notice=()=>p.locator('#toast').textContent();
  const paste=async(src,to,cut=false)=>{
    await go(src);await run(c=>{captureRange(c)},cut);
    await go(to);await run(()=>pasteCells());
  };
  const original=async()=>{
    assert.deepEqual(await values('B1:B3'),['','4','-12']);
    assert.deepEqual((await tags()).B2,[0,0]);
    assert.deepEqual(await values('S1:S5'),['FALSE','4','@5','#VALUE!','#VALUE!']);
    const meta=await tags();
    for(const key of ['S1','S2','S3','S4'])assert.deepEqual(meta[key],[0,0],key);
    assert.deepEqual(meta.S5,[1,1]);
    assert.deepEqual((await tags()).D6,[2,2]);
    assert.deepEqual(await values('D6:E7'),['-6','-9','-8','-12']);
  };
  await original();
  assert.deepEqual(await at('E7'),['=A1:A2*{2,3}',true,'Fixed array D6:E7']);
  await press('Delete');assert.match(await notice(),/whole array D6:E7/);
  await original();
  await go('D2:F3');
  await p.keyboard.type('={10,20}');await press('Control+Shift+Enter');
  const cse=['10','20','#N/A','10','20','#N/A'];
  assert.deepEqual(await values('D2:F3'),cse);
  assert.deepEqual((await tags()).D2,[3,2]);
  await press('Control+z');assert.equal((await tags()).D2,undefined);
  await press('Control+y');assert.deepEqual(await values('D2:F3'),cse);
  await paste('D2:E2','H8');
  assert.deepEqual(await run(()=>[raw(7,7),raw(8,7)]),['10','20']);
  await paste('D2:F3','H2');
  assert.deepEqual((await tags()).H2,[3,2]);
  assert.deepEqual(await values('H2:J3'),cse);
  await paste('H2:J3','H5',true);
  assert.equal((await tags()).H2,undefined);
  assert.deepEqual(await values('H5:J6'),cse);
  await go('H5:J6');await press('Delete');
  assert.equal((await tags()).H5,undefined);
  assert.deepEqual(await values('H5:J6'),Array(6).fill(''));
  await go('D7');
  assert.match(await run(()=>{try{shiftGrid('row',false)}catch(e){return e.message}}),/split.*D6:E7/);
  await go('A5');await run(()=>shiftGrid('row',false));
  assert.deepEqual((await tags()).D7,[2,2]);
  await press('Control+z');
  await original();
  const dialog=p.locator('dialog[open]').last();
  const control=name=>dialog.getByLabel(name,{exact:true});
  await go('E3');await menu('Edit','Array formula…');
  assert.equal(await control('Output range').inputValue(),'D2:F3');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-array-formula.png'});
  await control('Array behavior').selectOption('dynamic');
  await click('Apply');
  assert.deepEqual(await values('D2:F3'),['10','20','','','','']);
  assert.equal((await tags()).D2,undefined);
  await go('H2');await p.keyboard.type('=SEQUENCE(4)');await press('Control+Shift+Enter');
  assert.deepEqual((await tags()).H2,[1,1]);
  assert.deepEqual(await values('H2:H3'),['1','']);
  await go('J2');await p.keyboard.type('=SEQUENCE(3)');await press('Enter');
  assert.deepEqual(await values('J2:J4'),['1','2','3']);
  await run(()=>writeCells(()=>{
    set(11,0,'=TOROW(A1:A3)');
    set(13,0,'Barrier');
    set(11,2,'=L1');
    set(11,3,'=ERROR.TYPE(L3)');
    set(11,4,'=FILTER({1;2},{0;0})');
    set(11,5,'#BLOCKED!');
  }));
  const blocked=async()=>{
    assert.deepEqual(await values('L1:L6'),['#SPILL!','','#SPILL!','9','#CALC!','#BLOCKED!']);
    assert.deepEqual(await run(()=>model.getCell(0,1,12).blocked),[3,1]);
  };
  await blocked();
  assert.deepEqual(await run(()=>{
    const names=new Set(['AMOUNTS']);
    return ['=ABS(Amounts)','=ABS(Classic!Amounts)','=LET(Amounts,1,ABS(Amounts))','=LEN("Amounts")']
      .map(f=>usesExcelName(f,names));
  }),[true,true,false,false]);
  await run(conditional=>writeCells(()=>{
    set(19,0,'=SUM(ABS(Amounts))');
    set(19,1,'=TEXTJOIN("|",TRUE,ABS(Amounts))');
    set(19,2,'=SUM(Amounts)');
    [conditional,'SUM(ABS(A1:A3))','SUM(A1:A3+1)','SUM(A1:A3)','SUMPRODUCT(A1:A3,A1:A3)',
      'IF(TRUE,MAX(IF(A1:A3<-3,A1:A3)),0)','SUM(IF(FALSE,A1:A3+1,5))','SUMPRODUCT(IFERROR(A1:A3,0))',
      'SUMPRODUCT(A1:A3,TRANSPOSE(A1:C1))']
      .forEach((formula,y)=>set(16,y,'='+formula));
  }),conditional);
  const checkSummaries=async()=>{
    assert.deepEqual(await values('P1:P3'),['0','-12','-9']);
    assert.deepEqual(await values('Q1:Q9'),['-9','12','-9','-12','50','-4','5','-12','9']);
    assert.deepEqual(await values('R2:R3'),['-4','#VALUE!']);
    assert.deepEqual(await values('T1:T3'),['12','3|4|5','-12']);
    const t=await tags();
    assert.deepEqual([t.P1,t.P2,t.P3],[[0,0],[0,0],[1,1]]);
    for(const addr of ['Q1','Q2','Q3','Q6','Q7','Q8','Q9'])assert.equal(t[addr],undefined);
  };
  await checkSummaries();
  const saved=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/LegacyArrays.xlsx',saved);
  const xml=strFromU8(unzipSync(saved)['xl/worksheets/sheet1.xml']);
  assert.match(xml,/<c r="D6"[^>]*><f t="array" ref="D6:E7">/);
  assert.doesNotMatch(xml,/<c r="(?:D6|H2)"[^>]*\bcm=/);
  assert.match(xml,/<c r="J2"[^>]*\bcm="1"[^>]*><f t="array" ref="J2:J4">/);
  assert.match(xml,/<c r="L1"[^>]*cm="1"[^>]*vm="\d+"[^>]*><f t="array" ref="L1">[^<]+<\/f><v>#VALUE!<\/v>/);
  for(const id of ['Q1','Q2','Q3','Q6','Q7','Q8','Q9','T1','T2'])
    assert.match(xml,new RegExp('<c r="'+id+'"[^>]* cm="1"[^>]*><f t="array" ref="'+id+'">'),id);
  assert.doesNotMatch(xml,/<c r="(?:P[123]|Q[45]|R[23]|S[1-5]|T3)"[^>]*\bcm=/);
  const files=unzipSync(saved),rich=part=>strFromU8(files['xl/richData/'+part+'.xml']);
  assert.match(rich('rdrichvaluestructure'),/<s t="_error"><k n="errorType" t="i"\/>/);
  assert.match(rich('rdrichvalue'),/<v>8<\/v><v>1<\/v><v>2<\/v><v>0<\/v>/);
  const snapshot=await run(()=>{
    const next=fromExcel(excelBytes(true),'Static');
    return [0,2,4,5].map(y=>next.sheets[0].rows[y][11]);
  });
  assert.deepEqual(snapshot,['#SPILL!','#SPILL!','#CALC!','#BLOCKED!']);
  await openFile('Roundtrip.xlsx',saved);
  await p.waitForFunction(()=>book.name==='Roundtrip');
  await original();
  assert.deepEqual((await tags()).H2,[1,1]);
  assert.deepEqual(await values('J2:J4'),['1','2','3']);
  await blocked();await checkSummaries();
  await run(()=>writeCells(()=>set(0,0,'-8')));
  assert.deepEqual(await values('P1:P3'),['-17','-17','-17']);
  assert.deepEqual(await values('Q1:Q7'),['-17','17','-14','-17','105','-4','5']);
  assert.deepEqual(await values('T1:T3'),['17','8|4|5','-17']);
  await press('Control+z');await checkSummaries();
  await go('N1');await press('Delete');
  assert.deepEqual(await values('L1:N1'),['-3','-4','-5']);
  assert.deepEqual(await values('L3:L4'),['-3','#N/A']);
  await press('Control+z');await blocked();
  await go('B2');await menu('Edit','Array formula…');
  await control('Array behavior').selectOption('dynamic');
  await click('Apply');
  assert.deepEqual(await values('B2:B3'),['#SPILL!','-12']);
  await go('B3');await press('Delete');
  assert.deepEqual(await values('B2:B4'),['3','4','5']);
  await press('Control+z');await press('Control+z');await original();
});

'use strict';
// Create the reference once under the intended settings. Remove just the
// optional Khartoum region extension to model a file from another office.
const fs=require('node:fs'),{join,resolve}=require('node:path');
const Excel=require('exceljs');
require('./harness.cjs')('Premiere bilingual tour schedule, date review, reversible changes and saved-result checks across files',
async({p,run,press,assert,menu,go,openFile,exportFile})=>{
  const shot=async key=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'premiere-'+key+'.png')})};
  const source=await run(()=>{
    const s=sheet('Gira',[]),black='#221320',plum='#561328',cherry='#a9163e',gold='#ffda90',
      cream='#fffaf1',pale='#f6ebdc',pine='#1b5747',white='#fffdf5';
    const widths=[19,164,120,124,105,124,111,94,125,19];
    const heights=[46,24,12,26,44,12,32,29,...Array(8).fill(30),12,31,31,10,31];
    Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
      hideGrid:true,tabColor:cherry,merges:[],print:{paper:'A4',orientation:'landscape',fit:'page',headings:false,grid:false},
      page:{areas:[[0,0,9,20]],horizontalCentered:true,verticalCentered:true},watches:{D9:true,E9:true,F5:true,H5:true}});
    const left={align:'left',indent:1},right={align:'right',indent:1},title=(size,bg=black,color=white)=>({size,bg,color,bold:true});
    function line(n,x,end,raw,fmt){
      if(end>x)s.merges.push([x,n-1,end,n-1]);
      for(let j=x;j<=end;j++)s.styles[ref(j,n-1)]={font:'Arial',size:14,color:black,align:'center',...fmt};
      put(s,x,n-1,String(raw));
    }
    for(let y=0;y<heights.length;y++)for(let x=0;x<widths.length;x++)
      s.styles[ref(x,y)]={bg:y<2||y===20?black:cream};
    line(1,1,4,'PREMIERE',{...title(27),...left});
    line(1,5,8,'GIRA  DE  PRIMAVERA     /     2027',{...title(17,black,gold),...right});
    line(2,1,4,'THE VELVET SPUR     /     CINE ITINERANTE',{...title(11,black,gold),...left});
    line(2,5,8,'TOUR DESK     /     MADRID   –   BILBAO',{...title(11),...right});
    for(const [x,label,v,bg,color] of [[1,'SCREENINGS','=COUNT(F9:F16)',pale,black],
      [3,'TICKETS','=SUM(H9:H16)',pale,black],[5,'DATES VERIFIED','=COUNTIF(I9:I16,"Listo")',plum,gold],
      [7,'TOUR STATUS','=IF(F5=B5,"READY","REVIEW")',black,white]]){
      line(4,x,x+1,label,title(11,cherry));
      line(5,x,x+1,v,{...title(22,bg,color),numFmt:x===3?'#,##0':'General'});
    }
    line(7,1,4,'01    /    BOOKING FILE     ·     FECHAS',{...title(12,plum),...left});
    line(7,5,8,'02    /    TOUR CONTRACT     ·     PROGRAMA',{...title(12,pine),...left});
    ['City','Text date','Read as','Month','Contract','Mes','Tickets','Control'].forEach((label,j)=>{
      line(8,j+1,j+1,label,{...title(13,black),...(j===0?left:{})});
    });
    const stops=[['Madrid',3,4,143],['Toledo',5,4,96],['Valencia',9,4,110],['Barcelona',16,4,167],
      ['Zaragoza',4,5,135],['Pamplona',10,5,114],['San Sebastián',16,5,125],['Bilbao',21,5,158]];
    for(const [j,[city,d,m,tickets]] of stops.entries()){
      const n=j+9,bg=j%2?pale:cream,serial=Date.UTC(2027,m-1,d)/86400000+25569;
      const date={bg,format:'date',numFmt:'yyyy-mm-dd'};
      line(n,1,1,city,{...left,bg,bold:true});
      line(n,2,2,"'"+String(d).padStart(2,'0')+'/0'+m+'/2027',{bg});
      line(n,3,3,'=IFERROR(DATEVALUE(C'+n+'),"—")',{...date,color:plum});
      line(n,4,4,'=IF(ISNUMBER(D'+n+'),TEXT(D'+n+',"mmmm"),"—")',{bg,color:plum});
      line(n,5,5,serial,{...date,color:pine});
      line(n,6,6,m===4?'abril':'mayo',{bg,color:pine});
      line(n,7,7,tickets,{bg});
      line(n,8,8,'=IF(AND(D'+n+'=F'+n+',E'+n+'=G'+n+'),"Listo","Revisar")',{bg,bold:true,color:plum});
    }
    line(18,1,8,'Fechas en formato día / mes / año.    The tour contracts fix the dates and Spanish month names.',{...left,...title(14,pale,plum)});
    line(19,1,8,'Open Agent → Inspect → Check date settings. Compare the suggested dates with the signed schedule before accepting.',{...left,bg:cream,size:13});
    line(21,1,4,'SPRING TOUR     /     CALENDAR REVIEW',{...left,...title(12)});
    line(21,5,8,'TRAINING COPY     /     ES    +    EN',{...right,...title(12,black,gold)});
    loadBook({name:'Premiere',index:0,sheets:[s],dateOrder:'DMY',calendarLanguage:'es'});
    if(valueAt(7,4)!=='READY')throw Error('Reference schedule did not reconcile.');
    const parts=Codec.unzipSync(excelBytes()),key='xl/workbook.xml';
    const doc=new DOMParser().parseFromString(new TextDecoder().decode(parts[key]),'application/xml');
    const ext=doc.getElementsByTagNameNS(officeRegionNS,'region')[0].parentNode,parent=ext.parentNode;
    ext.remove();if(!parent.childElementCount)parent.remove();
    parts[key]=new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
    return toBase64(Codec.zipSync(parts,{mtime:new Date('2000-01-01T00:00:00Z')}));
  });
  const input=Buffer.from(source,'base64');
  await openFile('Premiere.xlsx',input);await p.waitForFunction(()=>book.importKind==='xlsx');
  const inspect=()=>run(()=>[valueAt(5,4),valueAt(7,4),valueAt(4,8),model.dateOrder,model.calendarLanguage]);
  const job={format:'khartoum.recipe/v1',steps:[{tool:'check_excel',args:{suggestDates:true,requireMatch:true,limit:6}}]};
  const test=()=>run(job=>agentSession().call('check_excel',job.steps[0].args),job);
  const before=await test();
  assert.deepEqual([before.checked,before.passed,before.failed,before.ok],[28,2,26,false]);
  assert.deepEqual(await inspect(),['0','REVIEW','March','MDY','en']);
  assert.deepEqual(before.dateReview.suggestion,{calendar:'es',dateOrder:'DMY',checked:28,matched:28,improved:26,regressed:0});
  await go('D9');await shot('before');
  const desk=p.locator('.agent-workbench[open]');
  const enter=async()=>{
    await menu('Review','Agent workbench…');
    await desk.getByRole('button',{name:'Check date settings'}).click();
    await desk.getByRole('button',{name:'Review suggestion…'}).waitFor();
  };
  await enter();await shot('suggestion');
  const change=async()=>{
    await desk.getByRole('button',{name:'Review suggestion…'}).click();
    const dates=p.getByRole('dialog',{name:'Date & region'});
    await dates.getByRole('button',{name:'Recalculate'}).click();
    const result=p.getByRole('dialog',{name:'Excel compatibility'});
    await result.getByText(/28 of 28 saved formula results match now/).waitFor();
    await press('Escape');
    assert.deepEqual(await inspect(),['8','READY','abril','DMY','es']);
  };
  await change();await shot('after');
  const reviewed=await exportFile('Excel workbook (.xlsx)');
  await press('Control+z');assert.deepEqual(await test(),before);
  await openFile('Premiere-Reviewed.xlsx',reviewed);await p.waitForFunction(()=>book.name==='Premiere-Reviewed');
  assert.equal((await test()).ok,true);
  const report=await run(async({first,second,job})=>{
    const files=[new File([fromBase64(first)],'Premiere.xlsx'),new File([fromBase64(second)],'Premiere-Reviewed.xlsx')];
    const result=await agentRunFiles(files,job,true,new AbortController().signal,()=>{});
    const bytes=toBase64(snapshotReportBytes(agentBatchWorkbook(result,true)));
    return {result,bytes,safe:agentBatchExport(result,false)};
  },{first:source,second:reviewed.toString('base64'),job});
  assert.deepEqual(report.result.totals,{files:2,passed:1,review:1,observed:0,errors:0,verified:2,checked:56,failed:26});
  assert.doesNotMatch(JSON.stringify(report.safe),/Gira|Premiere|abril|March|D9|\.xlsx/);
  assert.equal(report.safe.files[0].steps[0].excel.suggestion.matched,28);
  assert.equal(report.safe.files[1].steps[0].excel.reason,'no_gain');
  const reportBytes=Buffer.from(report.bytes,'base64'),copy=new Excel.Workbook();await copy.xlsx.load(reportBytes);
  assert.deepEqual(copy.worksheets.map(s=>s.name),['Files','Steps','Excel','Issues']);
  for(const s of copy.worksheets)s.eachRow(r=>r.eachCell(c=>assert(!c.formula)));
  const details=copy.getWorksheet('Excel');
  assert.equal(details.getCell('E6').value,2);assert.equal(details.getCell('L6').value,28);
  assert.equal(details.getCell('E7').value,28);assert.equal(details.getCell('K6').value,'ES');
  for(const [name,bytes] of [['Premiere.xlsx',input],['Premiere-Reviewed.xlsx',reviewed],['Premiere-Report.xlsx',reportBytes],
    ['Excel-Review.khrecipe.json',JSON.stringify(job,null,2)+'\n']]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,name),bytes);
    if(process.argv.includes('--write'))fs.writeFileSync(resolve(__dirname,'../examples',name),bytes);
  }
},{offline:true});

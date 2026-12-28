'use strict';
const Excel=require('exceljs'),fs=require('node:fs'),{join}=require('node:path');
const {unzipSync,zipSync}=require('fflate');
const recipe={format:'khartoum.recipe/v1',steps:[{tool:'check_excel',args:{requireMatch:true}}]};
const date='2021-03-01T12:00:00Z',earlier='2021-03-01',later='2024-02-29';
const save=(folder,name,data)=>fs.writeFileSync(join(folder,name),data);
// Synthetic closing statement. Set caches explicitly so the training exercise
// doesn't depend on the wall clock of the machine packaging the examples.
async function archive(){
  const wb=new Excel.Workbook();
  wb.creator='Khartoum';wb.created=wb.modified=new Date(date);
  const sheet=wb.addWorksheet('Archive',{views:[{showGridLines:false}],properties:{tabColor:{argb:'FFB01C44'}},
    pageSetup:{paperSize:9,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:1,printArea:'A1:H17'}});
  const ink='321723',film='230F1D',wine='721332',paper='FFFAF1',line='F5E9D9',
    white='FFFDF8',mint='C3F5DA',green='0E5346',gold='FFDB91',edit='FFE5B4';
  const color=v=>({argb:'FF'+v});
  const item=(row,col,span,value,bg=paper,fg=ink,size=11,bold=false,format='General',horizontal='center')=>{
    if(span>1)sheet.mergeCells(row,col,row,col+span-1);
    const cell=sheet.getCell(row,col);cell.value=value;
    cell.font={name:'Arial',size,bold,color:color(fg)};
    cell.alignment={vertical:'middle',horizontal,indent:horizontal==='center'?0:1};
    cell.fill={type:'pattern',pattern:'solid',fgColor:color(bg)};cell.numFmt=format;
  };
  for(let col=1;col<=8;col++)sheet.getColumn(col).width=15;
  [34,19,9,23,33,9,21,22,23,23,23,23,9,26,9,23,23].forEach((height,i)=>{sheet.getRow(i+1).height=height});
  for(const row of [3,6,13,15])item(row,1,8,null);
  const edge=(row,col,value,fg,size)=>item(row,col,4,value,film,fg,size,true,'General',col===1?'left':'right');
  edge(1,1,'ENCORE    /    ARCHIVE',white,18);edge(1,5,'01 MAR 2021    /    12 PM UTC',gold,13);
  edge(2,1,'THE VELVET SPUR    /    BOX OFFICE',gold,9);edge(2,5,'CLOSING REPORT    /    TRAINING COPY',white,9);
  for(const [x,label,formula,result,fmt,bg,fg] of [
    [1,'Closing date','TODAY()',44256,'mmm d, yyyy',wine,white],
    [3,'Closing time · UTC','NOW()',44256.5,'hh:mm:ss',film,gold],
    [5,'Report year','YEAR(DATEVALUE("1 Jan"))',2021,'0',green,mint],
    [7,'September 1','TEXT(DATEVALUE("01-Sep"),"dddd")','Wednesday','General',film,white]
  ]){
    item(4,x,2,label,bg,fg,11,true);
    item(5,x,2,{formula,result},bg,fg,16,true,fmt);
  }
  item(7,1,2,'MONTHLY TOTAL',wine,white,10,true);
  item(7,3,6,'PAID ADMISSIONS    /    TWO SEASONS',film,gold,10,true);
  for(const [i,label] of ['Month','Show date','Paid seats','Program'].entries())item(8,1+2*i,2,label,line,ink,11,true);
  item(9,1,2,'Jan',edit,ink,12,true);
  item(10,1,2,'in the report year');
  item(11,1,2,'Seats in January',green,mint,10,true);
  item(12,1,2,{formula:'SUMIFS(E9:E12,C9:C12,">="&DATEVALUE("1 "&A9),C9:C12,"<"&EDATE("1 "&A9,1))',result:220},green,mint,15,true,'#,##0');
  for(const [i,[day,seats,name]] of [
    ['2021-01-04',100,'Opening night'],['2021-01-29',120,'Winter double'],
    ['2021-02-06',96,'Second run'],['2024-01-04',84,'Anniversary']
  ].entries()){
    const bg=i%2===0?paper:line;
    item(i+9,3,2,Date.parse(day)/86400000+25569,bg,ink,11,false,'mmm d, yyyy');
    item(i+9,5,2,seats,bg,ink,11,true,'#,##0');item(i+9,7,2,name,bg,ink);
  }
  item(14,1,2,{formula:'SUM(E9:E12)',result:400},wine,white,13,true,'#,##0');
  item(14,3,6,'Total paid seats for every show. The reporting date leaves this total unchanged.',line,ink,10);
  item(16,1,8,'REPLAY    /    Review  ›  Agent workbench  ›  Inspect  ›  Check a reporting date',film,gold,11,true);
  item(17,1,8,'Compare 2024-02-29, 2021-03-01 and 2021-03-01T12:00:00Z to the six saved results.',film,white,11);
  // ExcelJS 4.4 emits font children out of order. Put this fixture's
  // limited font vocabulary in the order expected by the Open XML SDK.
  const parts=unzipSync(await wb.xlsx.writeBuffer()),styles='xl/styles.xml';
  const order=['b','sz','color','name','family','scheme'];
  const rank=node=>order.indexOf(node.match(/^<(\w+)/)[1]);
  const xml=Buffer.from(parts[styles]).toString().replace(/<font>(.*?)<\/font>/g,(_,content)=>{
    const children=content.match(/<[^<>]+\/>/g);
    if(!children||children.join('')!==content||children.some(c=>rank(c)<0))throw Error('Unexpected font');
    return '<font>'+children.sort((a,b)=>rank(a)-rank(b)).join('')+'</font>';
  });
  parts[styles]=Buffer.from(xml);
  return Buffer.from(zipSync(parts,{mtime:new Date(2021,2,1,12)}));
}

require('./harness.cjs')('Encore Archive · UTC replay, reporting date history, private exports and file checks',
async({p,run,assert,menu,press,openFile})=>{
  const data=await archive(),recipeBytes=Buffer.from(JSON.stringify(recipe,null,2)+'\n');
  const name='Encore-Archive.xlsx',rules='Encore-Archive.khrecipe.json',out=process.env.AUDIT_OUT;
  if(process.argv.includes('--write')){
    const dir=join(__dirname,'../examples');save(dir,name,data);save(dir,rules,recipeBytes);
  }
  if(out)save(out,name,data);
  const desk=p.locator('.agent-workbench[open]'),action=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>action(name).click(),when=desk.getByLabel('Calculation time in UTC',{exact:true});
  const state=()=>run(()=>[serializeBook(),undo.length,redo.length,model.lastCalculation]);
  const shot=async label=>{if(out&&process.env.SHOTS)await p.screenshot({path:join(out,'clock-'+label+'.png')})};
  const download=async label=>{
    const pending=p.waitForEvent('download');await click(label);
    return fs.readFileSync(await (await pending).path());
  };
  const xml=bytes=>Object.values(unzipSync(bytes)).map(b=>Buffer.from(b).toString()).join('\n');
  const sheets=bytes=>run(raw=>fromExcel(fromBase64(raw),'X').sheets.map(t=>t.name),bytes.toString('base64'));
  const traffic=[];
  p.on('request',r=>{if(/^https?:/.test(r.url()))traffic.push(r.resourceType())});
  await openFile(name,data);await p.waitForFunction(()=>book.name==='Encore-Archive');
  const before=await state();
  await shot('sheet');
  await menu('Review','Agent workbench…');await click('Check a reporting date');
  await when.fill('2021-02-29');await click('Test date');await desk.getByText(/Enter a UTC date/).waitFor();
  assert(!await action('Excel report').count());
  const table=desk.getByRole('table',{name:'Reporting dates'});
  const check=async(input,count)=>{
    const canonical=input.includes('T')?input:input+'T00:00:00Z';
    await when.fill(input);await press('Enter');
    await desk.locator('.aw-hint[role=status]').filter({hasText:'At '+canonical+','}).waitFor();
    const row=table.getByRole('row').filter({hasText:canonical});
    assert.equal(await row.locator('td:nth-child(2)').innerText(),count+' of 6');
  };
  await check(later,1);await check(earlier,5);
  assert.match(await desk.locator('.aw-date-evidence').innerText(),/Archive!C5/);
  await check(date,6);await check(date,6);
  assert.equal(await table.getByRole('row').count(),4);
  await shot('dates');
  const safe=await download('Excel report');
  assert.deepEqual(await sheets(safe),['Dates']);
  assert.doesNotMatch(xml(safe),/Archive|C5<|SUMIFS|Wednesday|Winter double/);assert(xml(safe).includes(date));
  await click(earlier+'T00:00:00Z');assert.equal(await when.inputValue(),earlier+'T00:00:00Z');
  await desk.getByLabel('Include example addresses in Excel').check();
  const detailed=await download('Excel report');
  assert.deepEqual(await sheets(detailed),['Dates','Examples']);
  assert.match(xml(detailed),/Archive!C5/);assert.doesNotMatch(xml(detailed),/SUMIFS|Wednesday|Winter double/);
  if(out){save(out,'ReportingDates.xlsx',safe);save(out,'ReportingExamples.xlsx',detailed)}
  await p.setViewportSize({width:390,height:844});await shot('narrow');
  assert(await desk.locator('.aw-view').evaluate(e=>e.scrollWidth<=e.clientWidth+2));
  assert(await table.evaluate(e=>e.parentElement.scrollWidth<=e.parentElement.clientWidth+2));
  assert(await action(earlier+'T00:00:00Z').evaluate(e=>e.scrollHeight<36));
  await click('Clear dates');assert(!await table.count());
  await p.setViewportSize({width:1320,height:884});
  await click('Back to workbook check');await click('Recipes');
  const pick=(name,buffer)=>desk.locator('input[type=file]').setInputFiles({name,buffer,mimeType:'application/octet-stream'});
  await pick(rules,recipeBytes);
  await action('Remove step 1 · Check Excel results').waitFor();await click('Check files…');
  await pick(name,data);await when.fill('2024-02-30');await click('Run on files');
  await desk.getByText(/Use a real UTC date/).waitFor();
  await when.fill(date);await click('Run on files');await action('Excel report').waitFor();
  const report=JSON.parse(await download('Save JSON'));
  assert.equal(report.asOf,date);assert.equal(report.totals.verified,1);
  assert.equal(report.totals.checked,6);assert.equal(report.totals.failed,0);
  assert(xml(await download('Excel report')).includes(date));await shot('file');
  assert.deepEqual(await state(),before);assert.deepEqual(traffic,[]);
},{offline:true});

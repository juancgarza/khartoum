'use strict';
// Read the walkthroughs themselves. Copying their inputs into a fixture
// would allow a typo in a published formula or example to go undetected.
const {readFileSync}=require('node:fs'),{join}=require('node:path');
const ExcelJS=require('exceljs');
const guide=name=>readFileSync(join(__dirname,'../docs',name+'.md'),'utf8');
const blocks=name=>[...guide(name).matchAll(/```text\n([\s\S]*?)\n```/g)].map(m=>m[1]);
require('./harness.cjs')('Examples in the formula, analysis and forecasting guides',
async({p,run,assert,press,go,menu,exportFile,openFile})=>{
  const section=(heading,next)=>guide('excel').split(heading)[1].split(next)[0];
  const list=md=>[...md.matchAll(/^\| `([A-Z]+\d+)` \| `(=[^`]+)` \|/gm)].map(([,a,f])=>[a,f]);
  const lines=list(section('## Calculate and debug formulas','### Calculate several results'));
  assert.equal(lines.length,5);
  await run(()=>loadBook({name:'Examples',index:0,sheets:[sheet('Arrays'),sheet('Analysis')]}));
  for(const [address,formula] of lines){
    await go(address);await p.keyboard.type(formula);await press('Enter');
  }
  const read=(index,addresses)=>run(([i,list])=>list.map(address=>{
    const [x,y]=position(address);
    return Number(model.getCell(i,y+1,x+1)?.text);
  }),[index,addresses]);
  async function arrays(){
    assert.deepEqual(await read(0,'A1 B1 A2 B2 A3 B3 D1 D2 D3 E1 E2 E3 F1 G1'.split(' ')),
      [1,2,3,4,5,6,3,7,11,3,10,21,10,18]);
  }
  await arrays();
  const original=await exportFile('Excel workbook (.xlsx)');
  await openFile('Reopened.xlsx',original);await p.waitForFunction(()=>book.name==='Reopened');await arrays();
  const seats=section('### Calculate several results','### Summarize a list');
  const rows=seats.match(/\x60{3}tsv\n([\s\S]*?)\n\x60{3}/)[1];
  const spills=list(seats);assert.equal(spills.length,6);
  await run(({rows,spills})=>{
    const s=sheet('Seats',rows.split('\n').map(line=>line.split('\t')));
    for(const [address,f] of spills)put(s,...position(address),f);
    loadBook({name:'Tickets',index:0,sheets:[s]});
  },{rows,spills});
  async function seatChecks(){
    assert.deepEqual(await read(0,'E2 F2 E3 E4 E5 F7 F8 F9 F11 F12 F13'.split(' ')),
      [6,18,3,1,2,6,4,8,6,4,8]);
    assert.deepEqual(await run(()=>['F3','F4','F5','E7','E11','E15','F15'].map(k=>valueAt(...position(k)))),
      ['12','56','78','East','East','07','42']);
  }
  await seatChecks();
  await run(()=>loadBook(fromExcel(excelBytes(),'Tickets again')));await seatChecks();
  const inline=md=>[...md.matchAll(/`(=[^`]+)`/g)].map(m=>m[1]);
  const scalar=inline(section('### When a formula returns','### Build a lookup table'));
  const columns=inline(section('### Build a lookup table','### Return more than one field'));
  assert.equal(scalar.length,4);
  assert.equal(columns.length,5);
  // The guide introduces the third formula in a pre-dynamic-array file.
  // Give it a stale cache and enter the fourth formula in the open sheet.
  const legacy=new ExcelJS.Workbook(),amounts=legacy.addWorksheet('Classic');
  amounts.addRows([[-3],[-4],[-5]]);
  legacy.definedNames.add('Classic!$A$1:$A$3','Amounts');
  amounts.getCell('B2').value={formula:scalar[2].slice(1),result:999};
  await openFile('Classic.xlsx',Buffer.from(await legacy.xlsx.writeBuffer()));
  await p.waitForFunction(()=>book.name==='Classic');
  await run(f=>writeCells(()=>set(2,1,f)),scalar[3]);
  assert.deepEqual(await read(0,['B2','C2']),[4,12]);
  await run(()=>loadBook(fromExcel(excelBytes(),'Classic again')));
  assert.deepEqual(await read(0,['B2','C2']),[4,12]);
  const formulas=[...scalar.slice(0,2),...columns];
  await run(({table,formulas})=>{
    const [max,maxifs,columns,vertical,lookup,bands,points]=formulas;
    const s=sheet('Stages',table.split('\n').map(row=>row.split('\t')));
    for(const [x,y,text] of [[3,1,columns],[5,1,bands],[6,1,points],[8,1,vertical],[8,2,lookup]])put(s,x,y,text);
    const t=sheet('Maximum',[['Group','Price'],['N','3',max,maxifs],['S','50'],['N','15'],['S','7']]);
    loadBook({name:'Choices',index:0,sheets:[s,t]});
  },{table:blocks('excel').at(-2),formulas});
  assert.deepEqual(await read(0,['G2','G3','G4','I2','I3']),[1,3,2,94,94]);
  assert.deepEqual(await read(1,['C2','D2']),[15,15]);
  await run(()=>writeCells(()=>set(0,1,'96')));
  assert.deepEqual(await read(0,['G2','G3','G4']),[3,3,2]);
  const lookup=[...section('### Return more than one field','### Give a reusable function')
    .matchAll(/`(=[^`]+)`/g)].map(m=>m[1]);
  assert.equal(lookup.length,3);
  await run(({table,lookup})=>{
    const s=sheet('Codes',table.split('\n').map(row=>row.split('\t')));
    put(s,4,1,lookup[0]);put(s,4,5,lookup[1]);put(s,4,6,lookup[2]);
    loadBook({name:'Lookup',index:0,sheets:[s]});
  },{table:blocks('excel').at(-1),lookup});
  const tickets=()=>run(()=>[valueAt(4,1),valueAt(5,1),valueAt(4,2),valueAt(5,2),
    valueAt(4,3),valueAt(5,3),valueAt(4,5),valueAt(5,5),valueAt(4,6)]);
  assert.deepEqual(await tickets(),['25','Ground','#N/A','#N/A','12','Balcony','Ground','25','3']);
  await run(()=>writeCells(()=>set(0,4,'KH-43')));
  assert.deepEqual((await tickets()).slice(-3),['Balcony','10','3']);
  await run(()=>loadBook({name:'Analysis',index:0,sheets:[sheet('Arrays'),sheet('Analysis')]}));
  const examples=blocks('analysis');
  const sales=examples.find(text=>text.startsWith('Region\tVenue\tLevel\tTickets\tAmount\n'));
  const sample=examples.find(text=>text.startsWith('Return\tUnits\tDays\n'));
  assert(sales&&sample,'Missing box office or regression example');
  await run(input=>{select(0,0);pasteExternal(input)},sales);
  await go('A1:E7');await menu('Data','PivotTable Fields…');
  const fields=p.locator('#pivotFieldList');
  for(const name of ['Region','Venue','Amount'])await fields.getByRole('checkbox',{name,exact:true}).check();
  await fields.getByRole('button',{name:'Create PivotTable'}).click();
  assert.deepEqual(await read(2,['B2','B5','B8']),[225,226,451]);
  await go('Arrays!E3');await p.keyboard.type('90');await press('Enter');
  assert.deepEqual(await read(2,['B2','B5','B8']),[235,226,461]);
  await run(()=>loadBook({name:'Regression',index:0,sheets:[sheet('Arrays'),sheet('Analysis')]}));
  await run(input=>{switchTo(1);select(0,0);pasteExternal(input)},sample);
  await go('A1:C9');await menu('Data','Data analysis…');
  const dlg=p.locator('.analysis-panel');
  await dlg.getByLabel('Analysis tool',{exact:true}).selectOption('regression');
  await dlg.getByText('Preview',{exact:true}).click();
  await dlg.locator('.primary').click();
  const params=await read(2,['B6','B18','B19','B20']);
  assert.deepEqual(params.map(n=>n.toFixed(4)),['0.9790','15.6058','3.8745','-0.3927']);
  const source=JSON.parse(readFileSync(join(__dirname,'../examples/Paddock.khartoum'),'utf8')).sheets[0].rows;
  const data=blocks('forecasting').join('\n').split('\n');
  assert.equal(data.length,4);
  await run(({source,data})=>{
    const times=sheet('Forecast',source);
    for(let k=0;k<6;k++)put(times,0,37+k,'=EDATE($A$37,'+(k+1)+')');
    for(const [i,formula] of data.entries())put(times,2+i,37,formula);
    loadBook({name:'Forecast',index:0,sheets:[times]});
  },{source,data});
  const forecasts=await read(0,['C38','E38','F38','C43','E43','F43']);
  assert.deepEqual(forecasts.slice(0,3).map(n=>n.toFixed(2)),['237.45','211.29','263.61']);
  assert(forecasts[4]<forecasts[3]&&forecasts[3]<forecasts[5]);
  const order=readFileSync(join(__dirname,'../examples/Playbill.xlsx'));
  await openFile('Playbill.xlsx',order);
  await p.waitForFunction(()=>book.name==='Playbill');
  await run(()=>{switchTo(1);writeCells(()=>set(2,7,'236'));switchTo(0)});
  const revision=await exportFile('Excel workbook (.xlsx)');
  await run(()=>loadBook({name:'Totals',index:0,sheets:[sheet('Summary')]}));
  const link=async(buffer,refresh=false)=>{
    await menu('Data','Workbook links…');
    await p.getByRole('button',{name:refresh?'Refresh…':'New link…',exact:true}).click();
    const form=p.locator('.file-link-dialog[open]');
    await form.getByLabel('Source file').setInputFiles({name:'Playbill.xlsx',mimeType:'application/octet-stream',buffer});
    if(!refresh)await form.getByLabel('Source range').fill('A5:H9');
    await form.locator('.file-link-preview').waitFor();
    await form.locator('.primary').click();
    await form.waitFor({state:'hidden'});
  };
  await link(order);
  const example=guide('excel').match(/=SUM\('Linked Quarter'![^)]+\)/)[0];
  await run(formula=>{switchTo(0);writeCells(()=>set(0,0,formula))},example);
  assert.equal(await run(()=>valueAt(0,0)),'20791');
  await link(revision,true);
  assert.equal(await run(()=>valueAt(0,0)),'20792');

  const local=guide('formula-language');
  const ticketFormulas=[...local.matchAll(/^\| `(B[1-4])` \| `(=[^`]+)` \|/gm)];
  assert.equal(ticketFormulas.length,4);
  await run(()=>loadBook({name:'Local formulas',formulaLanguage:'es',formulaSyntax:'decimalComma',index:0,sheets:[sheet('Sales')]}));
  for(const [,cell,v] of [...local.matchAll(/`(\d+,\d+)` in `(A\d+)`/g)].map(([,n,a])=>[null,a,n]).concat(ticketFormulas)){
    await go(cell);await p.keyboard.type(v);await press('Enter');
  }
  const output=()=>run(()=>[0,1,2,3].map(y=>valueAt(1,y)));
  assert.deepEqual(await output(),['18.27','OK',ticketFormulas[0][2],'10.75']);
  await go('B1');await menu('View','Formula language…');
  const locale=p.getByRole('dialog',{name:'Formula language'});
  await locale.getByLabel('Function names').selectOption('de');
  const box=locale.getByLabel('Local formula',{exact:true});
  assert.equal(await box.inputValue(),local.match(/`(=RUNDEN[^`]+)`/)[1]);
  await locale.getByLabel('Formula separators').selectOption('standard');
  await locale.getByLabel('Function names').selectOption('en');
  const english=local.match(/`(=ROUND[^`]+)`/)[1];
  assert.equal(await box.inputValue(),english);
  await locale.getByRole('button',{name:'Apply settings'}).click();
  assert.deepEqual(await output(),['18.27','OK',english,'10.75']);
});

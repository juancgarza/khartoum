'use strict';
// The two source files, editable workbook and native Power Query copy
// all pass through the same commands as an interactive folder import.
const fs=require('node:fs'),{resolve,join}=require('node:path'),{pathToFileURL}=require('node:url');
const {spawnSync}=require('node:child_process'),{zipSync}=require('fflate');
const build=process.argv.includes('--write');
require('./harness.cjs')('May and June ticket files, editable source table and Excel refresh copy',
async({browser,p,run,assert,press,click,go,menu,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  const make=async june=>{
    const name=june?'June':'May';
    await run(({june,name})=>{
      const data=june?[[9,22],[5,32],[8,24],[4,40],[6,28]]:[[8,18],[4,30],[6,22],[3,40],[5,24]];
      const order=row=>june?[row[0],row[1],row[3],row[2]]:row;
      const lines=[['Date','Section','Qty','Price'],...data.map(([n,m],i)=>[
        '2026-'+(june?'06':'05')+'-'+(11+i),['Balcony','Stalls','Circle','Box','Gallery'][i],String(n),String(m)
      ])].map(order);
      const s=sheet('Bookings',lines);
      s.widths={0:155,1:164,2:124,3:124};
      for(let y=1;y<=5;y++){
        s.styles[ref(0,y)]={numFmt:'mmm d, yyyy'};
        s.styles[ref(june?2:3,y)]={numFmt:'"$"0.00'};
      }
      loadBook({name,index:0,sheets:[s],date1904:june});
      select(0,1);createTable([0,0,3,5],'Orders');
    },{name,june});
    return {name:name+'.xlsx',buffer:await exportFile('Excel workbook (.xlsx)'),mimeType:'application/octet-stream'};
  };
  const inputs=[await make(false),await make(true)];
  await run(()=>{
    const s=sheet('Close',[]);
    loadBook({name:'House Close',index:0,sheets:[s]});
  });
  const nav=p.locator('.query-navigator[open]'),get=p.locator('.transform-editor[open]'),args=p.locator('.query-settings[open]');
  const button=(el,name)=>el.getByRole('button',{name,exact:true}).click();
  const field=(el,name)=>el.getByLabel(name,{exact:true});
  await menu('Data','Combine files…');
  await field(nav,'Choose files').setInputFiles(inputs);
  await nav.locator('.file-sample').waitFor();
  assert.match(await nav.locator('.file-import-status').textContent(),/2 of 2 files.*10 rows.*5 columns/);
  await button(nav,'Use source');
  await field(get,'Add column').selectOption('formula');
  await field(args,'New column').fill('Gross');await field(args,'Column formula').fill('=[@Qty]*[@Price]');
  await button(args,'Add step');await field(get,'Load to').selectOption('table');await field(get,'Query name').fill('Receipts');
  await button(get,'Load');await get.waitFor({state:'detached'});
  await menu('Data','Queries & Connections…');
  await button(p.locator('.query-manager[open]'),'Make inputs editable…');
  const makeInputs=p.locator('.query-input-tables[open]');
  await makeInputs.getByRole('checkbox').check();
  await field(makeInputs,'Table name 1').fill('TicketInput');
  await button(makeInputs,'Create tables');await makeInputs.waitFor({state:'detached'});
  await run(()=>{
    switchTo(0);
    const s=current(),ink='#231823',berry='#861639',red='#bd1836',paper='#fffaf0',gold='#ffd784',
      pale='#f8ecdf',grey='#705063';
    const currency='"$"#,##0',units='#,##0',base={font:'Arial',align:'center',color:ink,bg:paper,size:14};
    const label={bg:berry,color:paper,size:12,bold:true},foot={...label,bg:ink,size:15};
    const heights=[12,46,24,31,50,12,28,33,33,36,14,28,30,30,30,30,30,10,37,12];
    const widths=[16,162,134,145,139,136,152,16];
    Object.assign(s,{hideGrid:true,tabColor:red,merges:[],widths:Object.fromEntries(widths.entries()),
      heights:Object.fromEntries(heights.entries()),print:{paper:'A4',fit:'page',orientation:'landscape',grid:false,headings:false},
      page:{horizontalCentered:true,verticalCentered:true}});
    for(let y=0;y<heights.length;y++)for(let x=0;x<widths.length;x++)s.styles[ref(x,y)]={...base};
    function block(x,y,value,style={},end=x){
      if(end!==x)s.merges.push([x,y-1,end,y-1]);
      for(let i=x;i<=end;i++)s.styles[ref(i,y-1)]={...base,...style};
      put(s,x,y-1,value);
    }
    block(1,2,'HOUSE CLOSE',{size:25,bold:true,bg:ink,color:paper,align:'left',indent:1},4);
    block(5,2,'MAY + JUNE   /   2026',{...foot,color:gold},6);
    block(1,3,'Ticket sales by file and section',{...base,color:grey,align:'left',indent:1,size:13},6);
    for(const [x,title,v,fmt] of [[1,'TICKETS','=SUM(Receipts[Qty])',units],[3,'GROSS','=SUM(Receipts[Gross])',currency],
      [5,'PER TICKET','=IFERROR(D5/B5,0)','"$"0.00']]){
      block(x,4,title,label,x+1);block(x,5,v,{size:25,bg:x===3?gold:pale,bold:true,numFmt:fmt},x+1);
    }
    for(const [j,h] of ['SOURCE','SALES','TICKETS','GROSS','AVG. PRICE','SHARE'].entries())block(j+1,7,h,label);
    for(const [i,file] of ['May.xlsx','June.xlsx'].entries()){
      const y=i+8,st={bg:i?pale:paper};
      block(1,y,file,{...st,bold:true,color:berry});block(2,y,'=COUNTIF(Receipts[Source.Name],B'+y+')',st);
      block(3,y,'=SUMIF(Receipts[Source.Name],B'+y+',Receipts[Qty])',st);
      block(4,y,'=SUMIF(Receipts[Source.Name],B'+y+',Receipts[Gross])',{...st,bold:true,numFmt:currency});
      block(5,y,'=IFERROR(E'+y+'/D'+y+',0)',{...st,numFmt:'"$"0.00'});
      block(6,y,'=IFERROR(E'+y+'/$D$5,0)',{...st,numFmt:'0.0%'});
    }
    block(1,10,'TOTAL',foot);
    for(const x of [2,3,4,6])block(x,10,'=SUM('+col(x)+'8:'+col(x)+'9)',{...foot,numFmt:x===4?currency:x===6?'0%':units});
    block(5,10,'=F5',{...foot,numFmt:'"$"0.00'});
    for(const [j,h] of ['SECTION','SALES','TICKETS','GROSS','AVG. PRICE','SHARE'].entries())block(j+1,12,h,label);
    for(const [i,title] of ['Balcony','Stalls','Circle','Box','Gallery'].entries()){
      const y=i+13,st={bg:i%2?pale:paper};
      block(1,y,title,{...st,color:berry,bold:true});
      block(2,y,'=COUNTIF(Receipts[Section],B'+y+')',st);
      block(3,y,'=SUMIF(Receipts[Section],B'+y+',Receipts[Qty])',st);
      block(4,y,'=SUMIF(Receipts[Section],B'+y+',Receipts[Gross])',{...st,numFmt:currency,bold:true});
      block(5,y,'=IFERROR(E'+y+'/D'+y+',0)',{...st,numFmt:'"$"0.00'});
      block(6,y,'=IFERROR(E'+y+'/$D$5,0)',{...st,numFmt:'0.0%'});
    }
    s.rules=[{range:[6,12,6,16],rule:{type:'DataBar',min:{Num:0},max:'Max',minLength:0,maxLength:98,
      positive_color:gold,negative_color:red,show_value:true,is_gradient:false}}];
    block(1,19,'Change TicketInput!D2 to 12, then choose Data → Refresh All.',{...label,align:'left',indent:1,bg:ink},4);
    block(5,19,'=IF(AND(B5=SUM(TicketInput[Qty]),D5=SUMPRODUCT(TicketInput[Qty],TicketInput[Price])),"TOTALS MATCH","REFRESH NEEDED")',
      {...label,color:ink,bg:gold},6);
    for(const [i,t] of book.sheets.entries())if(i){
      t.tabColor=i===2?gold:berry;t.widths={0:151,1:160,2:131,3:110,4:117,5:124};
      for(let y=1;y<=10;y++){
        t.styles[ref(4,y)]={numFmt:currency};
        if(i===1)t.styles[ref(5,y)]={numFmt:currency,bold:true};
      }
    }
    book.sheets[2].styles.D2={bg:gold,color:ink,bold:true};
    clearBounds(s);compute();render();select(3,4);
  });
  const check=async(qty,gross,may,expected='TOTALS MATCH')=>{
    assert.deepEqual(await run(()=>['B5','D5','E8','E9','F19'].map(v=>valueAt(...position(v)))),
      [String(qty),String(gross),String(may),'878',expected]);
  };
  await check(58,1514,636);
  if(process.env.SHOTS)await p.screenshot({path:(process.env.AUDIT_OUT||'/tmp')+'/kh-close.png'});
  const first=await run(()=>serializeBook());
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  const printed=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(printed.status===0){
    const pages=printed.stdout.toString().split('\f').filter(t=>t.trim());
    assert.equal(pages.length,1);assert.match(pages[0],/TOTALS MATCH/);assert.match(pages[0],/\$1,514/);
  }
  await p.click('#export');await click('Excel with Power Query…');
  const power=p.locator('.power-export[open]');
  assert.match(await power.locator('.power-counts').textContent(),/1 of 1 query.*1 result table/);
  const pending=p.waitForEvent('download');await button(power,'Download XLSX');
  const file=fs.readFileSync(await (await pending).path());
  const editAndRefresh=async()=>{
    await run(()=>switchTo(2));await go('D2');await p.keyboard.type('12');await press('Enter');
    await run(()=>switchTo(0));await check(58,1514,636,'REFRESH NEEDED');
    await press('Control+Alt+F5');await p.waitForFunction(()=>!refreshingQueries&&valueAt(5,18)==='TOTALS MATCH');
    await check(62,1586,708);
    await press('Control+z');await check(58,1514,636,'REFRESH NEEDED');
  };
  await editAndRefresh();
  await openFile('House Close.xlsx',file);await p.waitForFunction(()=>book.name==='House Close'&&book.transforms?.length===1&&valueAt(5,18)==='TOTALS MATCH');
  await check(58,1514,636);await editAndRefresh();
  if(!build)return;
  const dir=resolve(__dirname,'../examples'),out=resolve(dir,'monthly'),release=resolve(dir,'../../release');
  for(const folder of [out,release])fs.mkdirSync(folder,{recursive:true});
  for(const {name,buffer} of inputs)fs.writeFileSync(join(out,name),buffer);
  fs.writeFileSync(join(dir,'House-Close.xlsx'),file);
  fs.writeFileSync(join(dir,'House-Close.khartoum'),first+'\n');
  fs.writeFileSync(join(release,'Khartoum-House-Close.pdf'),pdf);
  // Same file and query, now with two unposted tickets. Provide a separate
  // control total so an operator can challenge the proposed refresh.
  const job={format:'khartoum.recipe/v1',steps:[
    {tool:'check_refresh',args:{table:'Receipts'}},
    {tool:'check_cells',args:{checks:[{address:'Close!D5',expected:1550}]}}
  ]};
  const pair=await run(async({text,job})=>{
    loadBook(decodeBook(JSON.parse(text)));
    change(()=>put(book.sheets[2],3,1,'10'));
    const save=()=>{
      const list=powerQueryCandidates();
      const config=powerQueryExport(list,new Set(list.filter(query=>query.ready)));
      return toBase64(excelBytes(false,new Set(),false,config));
    };
    const before=save();
    const standalone=toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    const review=reviewAgentRefresh({table:'Receipts'});
    review.requirement={job};
    const summary=runRefreshChecks(review);
    await applyReviewedRefresh(review);
    return {before,after:save(),standalone,summary};
  },{text:first,job});
  assert.deepEqual([pair.summary.before.passed,pair.summary.after.passed,pair.summary.after.failed],[64,67,0]);
  await check(60,1550,672);
  for(const [tag,bytes] of [['Stale',pair.before],['Reviewed',pair.after]]){
    const name='House-Close-'+tag,data=Buffer.from(bytes,'base64');
    await openFile(name+'.xlsx',data);
    await p.waitForFunction(title=>book.name===title,name);
    assert.equal(await run(job=>agentBatch.replay(agentSession(),job).checks.failed,job),tag==='Stale'?3:0);
    fs.writeFileSync(join(dir,name+'.xlsx'),data);
  }
  fs.writeFileSync(join(dir,'House-Close.khrecipe.json'),JSON.stringify(job,null,2)+'\n');
  fs.writeFileSync(join(release,'Khartoum-House-Close-Review.html'),Buffer.from(pair.standalone,'base64'));
  const pack=Object.fromEntries(inputs.map(f=>['monthly/'+f.name,f.buffer]));
  fs.writeFileSync(join(release,'Khartoum-Monthly-Files.zip'),zipSync(pack,{mtime:new Date('2001-01-01T00:00:00Z')}));
  const data=await run(async text=>{loadBook(decodeBook(JSON.parse(text)));return toBase64(new Uint8Array(await portableFile().arrayBuffer()))},first);
  const target=join(release,'Khartoum-House-Close.html');
  fs.writeFileSync(target,Buffer.from(data,'base64'));
  const page=await browser.newPage({offline:true,viewport:{width:1100,height:880}});
  const errors=[];page.on('pageerror',e=>errors.push(e.message));
  page.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Network request')});
  await page.goto(pathToFileURL(target).href,{timeout:60000});await page.waitForFunction(()=>window.khartoumReady);
  assert.equal(await page.evaluate(()=>valueAt(3,4)),'1514');
  await page.evaluate(()=>{change(()=>put(book.sheets[2],3,1,'12'));return refreshQueries(book.sheets)});
  assert.equal(await page.evaluate(()=>valueAt(3,4)),'1586');
  await page.close();assert.deepEqual(errors,[]);
},{offline:true});

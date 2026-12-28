'use strict';
const fs=require('node:fs'),{resolve,join}=require('node:path'),{pathToFileURL}=require('node:url');
const {spawnSync}=require('node:child_process');

// A worked example for group editing, 3-D references, custom views and print.
// Six performances of each production per month. No clock or random inputs.
const ledger=[
  [235,278,265,318,342,317,185,215,223,271,294,315,222,210,209,250,283,310,265,280,301,335,346,360],
  [270,256,294,320,333,347,204,231,248,300,328,354,201,239,245,222,297,304,269,317,322,304,359,360],
  [266,292,312,338,343,360,253,261,298,315,355,360,231,201,187,257,279,288,306,318,342,356,360,360]
];
const prices=[48,56,40,64],months=['Jan','Feb','Mar'];
function expected(share){
  const sales=ledger.map(counts=>counts.reduce((a,v,i)=>a+v*prices[Math.floor(i/6)],0));
  return {sales,tickets:ledger.flat().reduce((a,b)=>a+b),gross:sales.reduce((a,b)=>a+b),
    net:sales.map(v=>v*(100-share)/100-24*550)};
}
function build({ledger,prices,months}){
  const ink='#22151d',wine='#541832',red='#bc1639',gold='#ffd391',muted='#f0a6b9';
  const paper='#fffaf1',linen='#f7e8dc',taupe='#71545a',blush='#fad8ce';
  const shows=['Night Train','The Last Paddock','Red Moon','Silk & Thunder'];
  const numFmt='#,##0',money='"$"#,##0;[Red]("$"#,##0);"$0"',precise='"$"#,##0.00;[Red]("$"#,##0.00);"$0.00"';
  const base={font:'Arial',color:ink,align:'center',size:14};
  const left={align:'left',indent:1},tag={bg:wine,color:paper,bold:true,size:12};
  const dark={...tag,bg:ink,color:gold},hot={...tag,bg:red};
  const pick={bg:gold,color:wine,size:17,bold:true},help={bg:linen,color:wine,size:14,...left};
  const keys=['Quarter','Box office','Print returns'].map((name,k)=>({
    id:'{54619ACF-05DC-4F43-959C-8F64C702BCD'+k+'}',name,print:true,hidden:true
  }));
  function page(name,j){
    const main=!j,s=sheet(name,[]);
    const widths=main?[160,131,109,109,126,114,125,143]:[127,176,90,89,126,122,98,134];
    const heights=main?[52,28,51,10,32,38,38,38,42,12,32,38,38,38,38,12,33,33,33]:
      [47,25,39,7,37,7,28,...seq(24).map(()=>31)];
    Object.assign(s,{widths:Object.fromEntries(widths.entries()),heights:Object.fromEntries(heights.entries()),
      hideGrid:true,merges:[],tabColor:[red,wine,'#8d354c','#ab5e3d'][j],freezeRows:main?0:7,
      print:{paper:'A4',fit:main?'page':'width',orientation:'landscape',grid:false,headings:false,repeat:true,titles:true},
      page:{areas:[[0,0,7,heights.length-1]],margins:{...defaultMargins,top:.43,bottom:.52},horizontalCentered:true,
        headers:{oddFooter:'&LVELVET SPUR     /     2027&C&A&R&P   /   &N'},...main?{}:{rows:[0,6],rowBreaks:[19]}}});
    s.customViews=keys.map(({id},i)=>{
      const cell=i===0||main?[0,2]:[1,4],from=i===1&&!main,proof=i===2&&!main;
      const active=main?i===0:j===1&&i!==0;
      return {id,active,cell,ranges:[[...cell,...cell]],topLeft:[0,0],hideGrid:true,
        freezeRows:s.freezeRows,print:{...s.print},page:{...s.page},zoom:from?115:proof?70:100,
        ...from?{hiddenCols:[4,5,6,7]}:{},...proof?{pageBreakPreview:true,normalZoom:100,breakZoom:70}:{}};
    });
    function cell(n,x,value,style={},right=x){
      if(right!==x)s.merges.push([x,n-1,right,n-1]);
      for(let k=x;k<=right;k++)s.styles[ref(k,n-1)]={...base,...style};
      if(value!=null)put(s,x,n-1,String(value));
    }
    function line(n,labels,style){
      labels.forEach((label,i)=>cell(n,i,label,{...style,...i?{}:left}));
    }
    function metrics(labels,values,formats){
      for(let k=0;k<4;k++){
        const col=k*2,style=k?{bg:ink,color:muted}:{bg:red,color:paper};
        cell(2,col,labels[k],{...style,size:11,bold:true,...left},col+1);
        cell(3,col,values[k],{...style,color:k?paper:gold,size:main?25:22,bold:true,numFmt:formats[k],...left},col+1);
      }
    }
    cell(1,0,main?'Playbill':['January','February','March'][j-1],{...dark,...left,size:main?28:23,color:paper},1);
    cell(1,2,main?'T H E    V E L V E T    S P U R':'HOUSE    /    0'+j,{...dark,size:13},main?5:3);
    if(!main)cell(1,4,'THE VELVET SPUR',dark,5);
    cell(1,6,main?'FIRST QUARTER     /     2027':'EVENING SHOWS     /     2027',{...dark,color:paper},7);
    if(!main){
      metrics(['NET RECEIPTS','TICKETS SOLD','GROSS SALES','HOUSE SHARE'],
        ['=SUM(H8:H31)','=SUM(C8:C31)','=SUM(E8:E31)','=SUM(F8:F31)'],[precise,numFmt,money,precise]);
      cell(5,0,'House share',{...tag,...left});cell(5,1,'0.12',{...pick,numFmt:'0%'});
      cell(5,2,'Nightly cost',tag,3);cell(5,4,550,{...pick,numFmt:money});
      cell(5,5,'Seats per show',tag,6);cell(5,7,360,{...tag,size:17});
      line(7,['Date','Performance','Sold','Price','Gross','House','Costs','Net'],dark);
      for(let i=0;i<24;i++){
        const n=8+i,k=Math.floor(i/6),bg=i%2?linen:paper;
        cell(n,0,'=DATE(2027,'+j+','+(i+1)+')',{...left,bg,color:taupe,numFmt:'ddd  d mmm'});
        cell(n,1,shows[k],{...left,bg,bold:true});
        cell(n,2,ledger[j-1][i],{bg:blush,color:wine,bold:true});
        cell(n,3,prices[k],{bg,numFmt:money});
        cell(n,4,'=C'+n+'*D'+n,{bg,numFmt:money});
        cell(n,5,'=ROUND(E'+n+'*$B$5,2)',{bg,numFmt:precise});
        cell(n,6,'=$E$5',{bg,numFmt:money});
        cell(n,7,'=E'+n+'-F'+n+'-G'+n,{bg:ink,color:gold,bold:true,numFmt:precise});
      }
      s.validations=[{kind:'number',op:'between',first:'0',second:'1',range:[1,4,1,4],allowBlank:false,message:'Enter a share from 0% to 100%.'},
        {kind:'whole',op:'between',first:'0',secondFormula:'$H$5',range:[2,7,2,30],allowBlank:false,message:'Use a whole number up to the house capacity.'}];
      s.notes={B5:'Group Jan through Mar before editing to apply the same percentage across the season.'};
      s.rules=[{range:[2,7,2,30],rule:{type:'Formula',formula:'C8=$H$5',format:{fill:{color:red},font:{color:paper,b:true}}}}];
      return s;
    }
    metrics(['NET RECEIPTS','TICKETS SOLD','GROSS SALES','PERFORMANCES'],
      ['=SUM(Jan:Mar!A3)','=SUM(Jan:Mar!C3)','=SUM(Jan:Mar!E3)','=COUNT(Jan:Mar!A8:A31)'],[precise,numFmt,money,numFmt]);
    line(5,['Month','Sold','Fill rate','Avg. ticket','Gross','House','Costs','Net'],tag);
    for(let n=6;n<=9;n++){
      const month=months[n-6],bg=n%2?linen:paper,roll=n===9;
      const values=roll?['Quarter','=C3','=B9/SUM(Jan:Mar!H5)/24','=E9/B9','=E3','=SUM(Jan:Mar!G3)','=SUM(G6:G8)','=A3']:
        [month+'  2027','='+month+'!C3','=B'+n+'/('+month+'!H5*24)','=E'+n+'/B'+n,'='+month+'!E3','='+month+'!G3','=SUM('+month+'!G8:G31)','='+month+'!A3'];
      const formats=['General',numFmt,'0.0%',precise,money,precise,money,precise];
      values.forEach((v,i)=>cell(n,i,v,{numFmt:formats[i],bg,...roll?{bg:ink,bold:true,color:i===7?gold:paper,size:15}:
        {bold:!i||i===7,color:i===7?red:ink},...!i?left:{}}));
    }
    cell(11,0,'Tickets by production',{...tag,...left},1);
    ['Jan','Feb','Mar','Trend','Sold','Net'].forEach((v,i)=>cell(11,i+2,v,tag));
    const series=[];
    for(const [k,name] of shows.entries()){
      const n=12+k,bg=k%2?linen:paper;
      cell(n,0,name,{bg,...left,bold:true},1);
      const total=(m,x)=>'SUMIF('+m+'!B8:B31,A'+n+','+m+'!'+x+'8:'+x+'31)';
      months.forEach((m,i)=>cell(n,2+i,'='+total(m,'C'),{bg,numFmt}));
      cell(n,5,null,{bg});series.push({address:'F'+n,data:'Quarter!C'+n+':E'+n});
      cell(n,6,'=SUM(C'+n+':E'+n+')',{bg,numFmt,bold:true});
      cell(n,7,'='+months.map(m=>total(m,'H')).join('+'),{bg,color:red,bold:true,numFmt:precise});
    }
    s.sparklines=[sparkGroup({kind:'line',series,weight:1.8,last:true,markers:true,colors:{series:wine,last:red,markers:wine}})];
    s.rules=[{range:[2,5,2,7],rule:{type:'DataBar',min:{Num:0},max:{Num:1},minLength:0,maxLength:96,
      positive_color:'#ffb471',negative_color:red,show_value:true,is_gradient:false}}];
    ['Edit every month','Check the till','Print the ledger'].forEach((v,k)=>cell(17+k,0,v,{...hot,...left},1));
    [ 'Click Jan, then Shift-click Mar. Set B5 to 10%. Click Quarter to see the new net.',
      'Choose View → Custom views → Box office to show ticket sales without costs.',
      'Show the Print returns view. Move the blue page break to change where page 2 starts.'
    ].forEach((v,k)=>cell(17+k,2,v,{...help,bg:k%2?paper:linen},7));
    return s;
  }
  loadBook({name:'Playbill',index:0,customViews:keys,sheets:['Quarter',...months].map(page)});
  select(0,2);
}

require('./harness.cjs')('Playbill, a quarterly 3-D summary and six printable returns',
async({p,run,browser,assert,press,go,menu,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  await run(build,{ledger,prices,months});
  const screenshot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/playbill-'+name+'.png'})};
  const tab=j=>p.locator('#tabs [data-sheet="'+j+'"]');
  const read=()=>run(()=>{
    const get=(t,r,c)=>+model.getCell(t,r,c)?.text;
    return {results:[get(0,3,1),get(0,3,3),get(0,3,5),get(0,3,7),...seq(3).map(i=>get(0,i+6,7+1))],
      showNet:seq(4).reduce((a,i)=>a+get(0,12+i,8),0),
      errors:book.sheets.map((s,i)=>[...entries(s)].filter(([x,y])=>model.getCell(i,y+1,x+1)?.type===16).map(([x,y])=>ref(x,y)))};
  });
  async function check(share){
    const {tickets,gross,net}=expected(share),sum=net.reduce((a,b)=>a+b);
    const {results,errors,showNet}=await read();
    assert.deepEqual(errors,[[],[],[],[]]);assert(Math.abs(showNet-sum)<1e-6,'Show totals '+showNet+' and monthly net '+sum);
    assert.deepEqual(results.map(n=>Math.round(n*100)),[sum,tickets,gross,72,...net].map(n=>Math.round(n*100)));
  }
  async function show(name){
    await menu('View','Custom views…');
    const d=p.getByRole('dialog',{name:'Custom views',exact:true});
    await d.getByLabel('Saved views',{exact:true}).selectOption({label:name});
    await d.getByRole('button',{name:'Show',exact:true}).click();
  }
  async function group(){
    await tab(1).click();await tab(3).click({modifiers:['Shift']});
    assert.deepEqual(await run(()=>groupedSheets()),[1,2,3]);
    await go('B5');await p.keyboard.type('10%');await press('Enter');await check(10);
    await press('Control+z');await check(12);
  }
  await screenshot('season');await check(12);
  const initial=await run(()=>serializeBook()),xlsx=await exportFile('Excel workbook (.xlsx)');
  const pdfOpts={preferCSSPageSize:true,printBackground:true};
  const first=await p.pdf(pdfOpts);
  await group();
  await screenshot('months');
  const returns=await p.pdf(pdfOpts);
  function pages(bytes,n){
    const result=spawnSync('pdftotext',['-layout','-','-'],{input:bytes});
    if(result.error?.code==='ENOENT')return;
    assert.equal(result.status,0);
    const parts=result.stdout.toString().split('\f').filter(t=>t.trim());
    assert.equal(parts.length,n);
    for(const [i,part] of parts.entries()){
      if(n===1){assert.match(part,/Playbill/);assert.match(part,/Silk & Thunder/);continue}
      assert.match(part,new RegExp(['January','February','March'][Math.floor(i/2)]));
      assert.match(part,/Performance/);
      assert.match(part,i%2?/Silk & Thunder/:/Night Train/);
      assert.doesNotMatch(part,i%2?/Night Train/:/Silk & Thunder/);
    }
  }
  pages(first,1);pages(returns,6);
  await openFile('Playbill check.xlsx',xlsx);
  await p.waitForFunction(()=>book.name==='Playbill check');
  await check(12);
  assert.deepEqual(await run(()=>book.customViews.map(v=>v.name)),['Quarter','Box office','Print returns']);
  await show('Box office');
  assert.deepEqual(await run(()=>[book.index,current().hiddenCols,zoom]),[1,[4,5,6,7],115]);await screenshot('till');
  await show('Print returns');
  await p.waitForFunction(()=>pageLayerState?.plan?.pages.length===2);
  assert.deepEqual(await run(()=>[book.index,current().page.rowBreaks,current().page.rows,zoom]),[1,[19],[0,6],70]);
  await screenshot('proof');
  await show('Quarter');await group();
  console.log('Checked 72 shows',expected(12),expected(10));
  if(!process.argv.includes('--write'))return;
  const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
  for(const dir of [out,release])fs.mkdirSync(dir,{recursive:true});
  fs.writeFileSync(join(out,'Playbill.khartoum'),initial+'\n');
  fs.writeFileSync(join(out,'Playbill.xlsx'),xlsx);
  fs.writeFileSync(join(release,'Khartoum-Quarter.pdf'),first);
  fs.writeFileSync(join(release,'Khartoum-Returns.pdf'),returns);
  const data=await run(async text=>{
    loadBook(decodeBook(JSON.parse(text)));
    return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
  },initial);
  const target=join(release,'Khartoum-Playbill.html');
  fs.writeFileSync(target,Buffer.from(data,'base64'));
  const phone=await browser.newPage({offline:true,viewport:{width:390,height:844}});
  const errors=[];
  phone.on('pageerror',e=>errors.push(e.message));
  phone.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Network request')});
  await phone.goto(pathToFileURL(target).href,{timeout:60000});
  await phone.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  assert.equal(await phone.evaluate(()=>book.customViews.length),3);
  assert.equal(await phone.evaluate(()=>valueAt(6,2)),'72');
  if(process.env.SHOTS)await phone.screenshot({path:'/tmp/playbill-phone.png'});
  await phone.close();assert.deepEqual(errors,[]);
});

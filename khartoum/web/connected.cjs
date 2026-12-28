'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Local price history, RTD, language models and controlled web responses',async({p,assert,run,press,menu,exportFile,openFile})=>{
  const requests=[],url='https://public.example.test/track?meet=5';
  await p.route('https://public.example.test/**',async route=>{
    const req=route.request();
    requests.push([req.method(),req.url(),req.headers().referer,req.headers().cookie]);
    const headers={'access-control-allow-origin':'*'};
    if(req.url()===url)return route.fulfill({headers,status:200,contentType:'text/xml',body:'<race><name>Sunrise</name></race>'});
    return route.fulfill({headers:{...headers,location:url},status:302});
  });
  await run(url=>{
    const report=sheet('Stand',[
      ['=STOCKHISTORY("RACE",DATE(2024,1,4),DATE(2024,2,12),2,1,0,1,2,3,4,5)'],
      [],[],[],
      ['=RTD("Track",,"RACE","Bid")','=RTD("Track","West","RACE","Bid")'],
      ['=TRANSLATE("hola","ES","en")','=DETECTLANGUAGE("hola")'],
      ['=WEBSERVICE(A8)','=FILTERXML(A7,"//name")','=WEBSERVICE(A8)'],
      [url],['=WEBSERVICE("https://public.example.test/redir")'],
      ['=DETECTLANGUAGE("per favore")','=TRANSLATE("per favore",,"es")'],
      ['=WEBSERVICE("https://public.example.test/fromfile")'],
      ['=WEBSERVICE("https://user:pass@public.example.test/denied")']
    ]);
    report.widths={0:167,1:143,2:135};
    const prices=sheet("Raw prices",[
      ['Symbol','Date','Close','Open','High','Low','Volume'],
      ['RACE','2024-02-03','22','20','25','17','55'],
      ['RACE','2024-01-02','16','13','17','12','120'],
      ['RACE','2024-01-04','19','15','21','14','35']
    ]);
    const topics=sheet('Ticks',[['ProgID','Server','Topic1','Topic2','Value'],
      ['Track','','RACE','Bid','17.25'],['Track','West','RACE','Bid','17.5']]);
    topics.query={source:'local',sql:'SELECT 1',width:5,height:3};
    loadBook({name:'Connections',index:0,sheets:[report,prices,topics,
      sheet('Terms',[['Text','Source','Target','Translation'],['hola','es','en','hello']])
    ]});
  },url);
  const dlg=p.getByRole('dialog',{name:'Connected formulas'}),input=name=>dlg.getByLabel(name,{exact:true});
  const action=(name,loc=dlg)=>loc.getByRole('button',{name,exact:true}).click();
  const tabs=dlg.locator('.service-nav button');
  const open=()=>menu('Data','Connected formulas…');
  const done=()=>dlg.locator('form>div:last-child button.primary').click();
  const cell=(x,y)=>run(([x,y])=>valueAt(x,y),[x,y]);
  assert.deepEqual(requests,[]);
  assert.equal(await cell(0,0),'#BLOCKED!');
  assert.equal(await cell(0,4),'#N/A');
  await open();await input('PriceHistory source').fill("'Raw prices'!A1:G4");
  await input('Choose RealTime').selectOption({label:'Ticks · query'});
  await input('Phrasebook source').fill("Terms!A1:D2");
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-feeds.png'});
  await done();
  assert.equal(await dlg.count(),0,await dlg.locator('.problem').allTextContents().then(x=>x.join(' ')));
  assert.deepEqual(await run(()=>values.slice(0,3).map(row=>row.slice(0,6))),[
    ['Date','Close','Open','High','Low','Volume'],['2024-01-01','19','13','21','12','155'],['2024-02-01','22','20','25','17','55']
  ]);
  assert.deepEqual(await run(()=>[valueAt(0,4),valueAt(1,4),valueAt(0,5),valueAt(1,5)]),['17.25','17.5','hello','es']);
  await run(()=>change(()=>updateQuerySheet(book.sheets[2],{columns:['ProgID','Server','Topic1','Topic2','Value'],
    rows:[['Track','','RACE','Bid',17.25],['Track','West','RACE','Bid',17.5],['Track','','RACE','Bid',18.5]]})));
  assert.equal(await cell(0,4),'18.5');
  assert.equal(await run(()=>feedBinding(feeds[1]).formula),'Ticks!$A$1:$E$4');
  await run(()=>{switchTo(1);writeCells(()=>set(2,3,'20'));switchTo(0)});
  assert.equal(await cell(1,1),'20');
  await open();await tabs.nth(1).click();
  const row=str=>dlg.locator('.service-source').filter({hasText:str});
  assert.equal(await row(url).count(),1);
  assert.ok(await row('denied').getByRole('button',{name:'Load'}).isDisabled());
  assert.deepEqual(requests,[]);
  await action('Load',row(url));
  await row(url).getByText('Saved offline').waitFor();
  assert.deepEqual(requests,[['GET',url,undefined,undefined]]);
  assert.equal(await cell(1,6),'Sunrise');
  await action('Load',row('/redir'));await row('/redir').getByText('Unavailable').waitFor();
  assert.equal(requests.length,2);
  assert.equal(await cell(0,8),'#CONNECT!');
  const upload=text=>row('/fromfile').locator('input[type=file]').setInputFiles({name:'Answer.txt',mimeType:'text/plain',buffer:Buffer.from(text)});
  await upload('x'.repeat(32768));
  await dlg.getByText(/32,767/).waitFor();assert.equal(await cell(0,10),'#BLOCKED!');
  await upload('=1+1\nSalt & "pepper"');
  await row('/fromfile').getByText('Saved offline').waitFor();
  assert.equal(await cell(0,10),'=1+1\nSalt & "pepper"');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-requests.png'});
  // Simulate installed on-device APIs. No model, site or remote API is
  // downloaded for this test. Exercise both language paths and disposal.
  await run(()=>{
    window.testModels=[];
    Object.defineProperty(window,'LanguageDetector',{configurable:true,value:{
      async availability(){return 'available'},
      async create(){return {async detect(text){window.testModels.push(text);return [{detectedLanguage:'it'}]},destroy(){window.testModels.push('done')}}}
    }});
    Object.defineProperty(window,'Translator',{configurable:true,value:{
      async availability(){return 'available'},
      async create({sourceLanguage,targetLanguage}){
        window.testModels.push([sourceLanguage,targetLanguage]);
        return {async translate(){return 'por favor'},destroy(){window.testModels.push('done')}};
      }
    }});
  });
  await tabs.nth(2).click();await action('Detect on device');await row('DETECTLANGUAGE').getByText('Saved offline').waitFor();
  await action('Translate on device');await row('TRANSLATE').getByText('Saved offline').waitFor();
  assert.deepEqual(await run(()=>[valueAt(0,9),valueAt(1,9),window.testModels]),['it','por favor',['per favore','done','per favore','done',['it','es'],'done']]);
  await action('Enter result',row('TRANSLATE'));await input('Response text').fill('por favor 🙏');await action('Save result');
  await done();assert.equal(await cell(1,9),'por favor 🙏');
  await run(()=>{const meta=document.createElement('meta');meta.name='kh-network';meta.content='offline';document.head.append(meta)});
  await open();await tabs.nth(1).click();
  assert.equal(await dlg.getByRole('button',{name:/^(Load|Refresh)$/}).count(),0);
  await action('Forget',row('/redir'));await done();
  await run(()=>document.querySelector('meta[name="kh-network"]').remove());
  assert.equal(await cell(0,8),'#BLOCKED!');
  const snapshot=await run(()=>serializeBook());
  await run(snapshot=>loadBook(JSON.parse(snapshot)),snapshot);
  assert.equal(await cell(1,6),'Sunrise');
  assert.equal(await cell(1,9),'por favor 🙏');
  assert.equal(await run(async()=>openPortableFile(await portableFile({responses:false}).text()).responses),undefined);
  await run(()=>{writeCells(()=>set(0,7,'https://public.example.test/other'))});
  assert.equal(await cell(0,6),'#BLOCKED!');
  assert.equal(requests.length,2);
  await press('Control+z');assert.equal(await cell(1,6),'Sunrise');
  const file=await exportFile('Excel workbook (.xlsx)'),parts=unzipSync(file);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Connections.xlsx',file);
  const xml=strFromU8(parts['xl/worksheets/sheet1.xml']);
  for(const fn of ['STOCKHISTORY','WEBSERVICE','DETECTLANGUAGE','TRANSLATE'])assert.ok(xml.includes('_xlfn.'+fn+'('),fn);
  assert.match(xml,/<f[^>]*>RTD\(/);
  await openFile('Reloaded.xlsx',file);await p.waitForFunction(()=>book.name==='Reloaded');
  assert.deepEqual(await run(()=>[valueAt(1,1),valueAt(0,4),valueAt(0,5),valueAt(1,5)]),['20','18.5','hello','es']);
  assert.equal(await cell(0,6),'#BLOCKED!');
  assert.equal(requests.length,2);
});

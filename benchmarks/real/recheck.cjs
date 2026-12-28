'use strict';
// Targeted, untimed troubleshooting examples. Do not add these to the
// default run or choose a setting based on the match count.
const {pathToFileURL}=require('node:url');
const {root,manifest,fs,path,assert,runtime,write}=require('./common.cjs');
const {sha}=require('./recorded.cjs');
const examples=[
  ['31202','Spanish calendar'],['33157','Day first'],['49196','Day first'],
  ['14240','Saved source'],['247-24','Saved source'],['54590','Saved source'],
  ['56786','Local table'],['50051','Trailing spaces']
];
const app=path.resolve(__dirname,'../../khartoum/Khartoum.html');
function review({b64,action}){
  loadBook(fromExcel(fromBase64(b64),'Check',true));
  const initial=serializeBook(),history=undo.length;
  const brief=r=>({checked:r.checked,matched:r.matched,changes:r.changes,improved:r.improved,
    regressed:r.regressed,held:r.held,unavailable:r.unavailable,trailing:r.trailing||0});
  const before=brief(recheckImport());
  let preview,dateTrial;
  if(action==='Spanish calendar'||action==='Day first'){
    const settings=action==='Day first'?{dateOrder:'DMY'}:{calendarLanguage:'es'};
    // The intended option above is fixed in advance. The agent must
    // independently identify it from the scoped results on another copy.
    const trial=agentSession({tools:['check_excel']}).call('check_excel',{suggestDates:true,requireMatch:true,limit:1});
    const best=trial.dateReview.suggestion;
    if(!best||best.dateOrder!==(settings.dateOrder||model.dateOrder)||best.calendar!==(settings.calendarLanguage||model.calendarLanguage))
      throw Error('The proposed setting differs from the independent recheck.');
    dateTrial={...best,current:trial.matched,settings:trial.dateReview.alternatives.length+1};
    preview=brief(previewExcelSettings(settings));
    if(initial!==serializeBook()||history!==undo.length)throw Error('Settings preview changed the file');
    change(()=>Object.assign(book,settings));
  }else if(action==='Saved source'){
    for(const link of workbookLinkGroups()){
      const saved=savedLinkSource(link);
      if(saved)reconnectWorkbookLink(link,snapshotChoice,saved);
    }
  }else if(action==='Local table'){
    const candidate=workbookLinkGroups().find(v=>v.type==='table');
    reconnectWorkbookLink(candidate,'Table1');
  }
  const after=brief(recheckImport()),edits=undo.length-history;
  for(let i=0;i<edits;i++)historyStep(undo,redo);
  const restored=brief(recheckImport());
  return {before,preview,after,edits,restored,dateTrial};
}
async function run(){
  const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  const appSha256=sha(fs.readFileSync(app)),cases=[],unexpected=[];
  try{
    const page=await browser.newPage({offline:true});
    page.on('pageerror',e=>unexpected.push(e.name));
    page.on('request',r=>{if(/^https?:/.test(r.url()))unexpected.push('network')});
    await page.goto(pathToFileURL(app).href);
    await page.waitForFunction(()=>window.khartoumReady);
    for(const [id,action] of examples){
      const file=fs.readFileSync(path.join(root,'xlsx',id+'.xlsx'));
      assert.equal(sha(file),manifest.items.find(r=>r.id===id).sha256);
      const result=await page.evaluate(review,{b64:file.toString('base64'),action});
      const {before,preview,after,edits,restored}=result;
      console.log(id,action,before.matched,after.matched,after.checked,'trailing',after.trailing,'undo',edits);
      if(preview)assert.deepEqual(preview,after);
      assert.deepEqual(restored,before);
      cases.push({id,action,...result});
    }
    assert.deepEqual(unexpected,[]);
    assert.equal(sha(fs.readFileSync(app)),appSha256);
    write('recheck',{appSha256,wasmSha256:runtime.sha256,sha256:manifest.sha256,chromium:browser.version(),cases});
  }finally{await browser.close()}
}
if(require.main===module)run().catch(e=>{console.error(e);process.exitCode=1});

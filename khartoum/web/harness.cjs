const {chromium}=require('playwright-core');
const assert=require('node:assert/strict'),path=require('node:path'),{pathToFileURL}=require('node:url');
const fs=require('node:fs');
module.exports=async function test(title,fn,options={},launchOptions={}){
  const browser=await chromium.launch({executablePath:process.env.CHROME,...launchOptions});
  const file=pathToFileURL(path.resolve(__dirname,process.env.KH_TEST_HTML||(process.env.REACT_SITE?'dist/index.html':'../Khartoum.html'))).href;
  const errors=[];
  try{
    const context=await browser.newContext({viewport:{width:1320,height:884},...options});
    const p=await context.newPage();
    p.setDefaultTimeout(15000);
    p.setDefaultNavigationTimeout(45000);
    p.on('pageerror',e=>{errors.push(e.message);console.error('pageerror',e.stack)});
    const run=(fn,arg)=>p.evaluate(fn,arg);
    const press=k=>p.keyboard.press(k);
    const go=async addr=>{
      await p.fill('#address',addr);
      await press('Enter');
    };
    const click=(label)=>p.getByText(label,{exact:true}).click();
    const menu=async (name,label)=>{await p.getByRole('button',{name,exact:true}).click();if(label)await click(label)};
    const exportFile=async(label)=>{
      const pending=p.waitForEvent('download');
      await p.click('#export');await click(label);
      return fs.readFileSync(await (await pending).path());
    };
    const openFile=async(name,buffer)=>{
      await p.click('#file');await click('Open workbook…');
      await p.setInputFiles('#upload',{name,mimeType:'application/octet-stream',buffer});
    };
    await p.goto(file);
    try{
      await fn({p,browser,assert,run,press,go,click,menu,exportFile,openFile,errors,file});
    }catch(e){
      console.error('Test context',await run(()=>({cell:document.querySelector('#address')?.value,sheet:document.querySelector('#tabs .on')?.textContent,toast:document.querySelector('#toast')?.textContent,active:document.activeElement?.id})).catch(()=>null));
      if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-failed.png'});
      throw e;
    }
    assert.deepEqual(errors,[]);
    console.log(title+' passed');
  }finally{await browser.close()}
};

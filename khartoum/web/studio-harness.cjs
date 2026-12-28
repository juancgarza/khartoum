const fs=require('node:fs');
const path=require('node:path');
const os=require('node:os');
const net=require('node:net');
const {once}=require('node:events');
const {spawn}=require('node:child_process');

async function withVault(fn,credentials,demo=false){
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'khartoum-data-'));
  const probe=net.createServer();
  probe.listen(0,'127.0.0.1');
  await once(probe,'listening');
  const {port}=probe.address();
  await new Promise(resolve=>probe.close(resolve));
  const root=path.resolve(__dirname,'../..');
  const env={...process.env,VAULT_DIR:dir};
  delete env.VAULT_ACCESS_KEY;delete env.VAULT_SECRET_KEY;
  if(credentials)Object.assign(env,{VAULT_ACCESS_KEY:credentials.id,VAULT_SECRET_KEY:credentials.secret});
  const app=path.resolve(__dirname,process.env.KH_TEST_HTML||(process.env.REACT_SITE?'dist/index.html':'../Khartoum.html'));
  // launch.sh always picks its own built app. Keep a candidate passed by
  // KH_TEST_HTML in scope when the test switches to a connected worksheet.
  const binary=process.env.VAULT_BIN||(process.env.KH_TEST_HTML&&path.resolve(root,'vault/vault'));
  const server=binary
    ?spawn(path.resolve(binary),[String(port),'--app',app,...(demo?['--demo',path.resolve(root,'khartoum/examples')]:[])],{env,cwd:dir})
    :spawn(path.resolve(root,'launch.sh'),[...(process.env.REACT_SITE?['--react']:[]),...(demo?['--demo']:[]),String(port)],{env,cwd:dir});
  const done=once(server,'exit');
  try{
    await new Promise((resolve,reject)=>{
      let out='';
      const failed=()=>reject(Error('Vault startup failed. '+out));
      const watchdog=setTimeout(failed,20000);
      server.on('error',reject);
      server.on('exit',()=>{clearTimeout(watchdog);failed()});
      server.stderr.on('data',str=>{
        out+=str;
        if(out.includes('Vault listening')){clearTimeout(watchdog);resolve()}
      });
    });
    await fn('http://127.0.0.1:'+port+'/_vault/app'+(demo?'?demo=stable':''),dir);
  }finally{
    server.kill();
    if(server.pid)await done;
    fs.rmSync(dir,{recursive:true,force:true});
  }
}
function studioTools({p,assert}){
  const studio=p.locator('#studio');
  const modal=p.locator('.studio-modal[open]').last();
  const byName=(node,name)=>node.getByRole('button',{name,exact:true});
  const button=name=>byName(studio,name).click();
  async function submit(name){
    await byName(modal,name).click();
    await p.waitForFunction(()=>!document.querySelector('.studio-modal[open]')||
      document.querySelector('.studio-modal[open] .studio-problem')?.textContent);
    const error=p.locator('.studio-modal[open] .studio-problem');
    if(await error.count())assert.fail(await error.innerText());
  }
  const label=(name,parent=studio)=>parent.getByLabel(name,{exact:true});
  const fill=(name,text)=>label(name,modal).fill(text);
  const shown=async selector=>{
    await p.waitForFunction(selector=>document.querySelector(selector)||document.querySelector('.studio-message.failed'),selector);
    if(!await p.locator(selector).count())assert.fail(await studio.locator('.studio-message').textContent());
  };
  const results=async()=>{
    await shown('.studio-results .sql-table');
    return studio.locator('.sql-table tbody tr').evaluateAll(rows=>rows.map(r=>Array.from(r.cells,c=>c.textContent)));
  };
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-'+name+'.png'})};
  const download=async name=>{
    await byName(studio,name).waitFor(); const pending=p.waitForEvent('download');await button(name);
    return fs.readFileSync(await(await pending).path());
  };
  const choose=async(buttonText,name,buffer,mimeType='application/octet-stream')=>{
    const pending=p.waitForEvent('filechooser');await button(buttonText);
    await (await pending).setFiles({name,mimeType,buffer});
  };
  return {studio,button,modal,byName,submit,label,fill,shown,results,download,shot,choose};
}
module.exports={withVault,studioTools};

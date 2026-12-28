import {spawn} from "node:child_process";
import {once} from "node:events";
import {createServer} from "node:net";
import assert from "node:assert/strict";
import {resolve} from "node:path";
import {setTimeout as delay} from "node:timers/promises";

// Use an empty working folder so Pages cannot pick up unrelated Functions
// or project configuration. Workers uses our explicit static assets config.
export async function withCloudflare(target,temp,check){
  const probe=createServer();
  probe.listen(0,"127.0.0.1");
  await once(probe,"listening");
  const {port}=probe.address();
  await new Promise(done=>probe.close(done));
  const url="http://127.0.0.1:"+port+"/";
  const command=target==="Workers"
    ? ["dev","--config",resolve("wrangler.workers.jsonc"),"--local"]
    : ["pages","dev",resolve("dist-cloudflare"),"--compatibility-date","2026-06-01"];
  const child=spawn("wrangler",[...command,"--ip","127.0.0.1",
    "--port",String(port),"--inspector-port","0"],{
      cwd:temp,stdio:["ignore","inherit","inherit"],
      env:{...process.env,CI:"true",WRANGLER_SEND_METRICS:"false"}
    });
  const finished=new Promise(done=>child.once("exit",done));
  try{
    await once(child,"spawn");
    for(let n=0;n<100;n++){
      if(child.exitCode!==null)throw Error("Wrangler exited during startup");
      // Wrangler can finish sending headers before its first response
      // body. Retry an interrupted startup read, including that body.
      const result=await fetch(url+"missing",{signal:AbortSignal.timeout(5000)})
        .then(async r=>({status:r.status,body:await r.text()})).catch(()=>null);
      if(result){
        assert.equal(result.status,404);
        assert.match(result.body,/Page not found/);
        break;
      }
      if(n===99)throw Error("Wrangler startup timed out");
      await delay(200);
    }
    // _headers is a configuration file consumed by Wrangler. Check
    // its effects on the document response, not a URL for the file itself.
    for(const path of ["_vault/app","_vault/health","package.json"]){
      const result=await fetch(url+path);
      assert.equal(result.status,404,path);
      assert.match(await result.text(),/Page not found/);
    }
    await check(url);
  }finally{
    if(child.pid){
      child.kill();
      await finished;
    }
  }
}

// The benchmark film and timing tables refer to the published build. Verify
// its original receipts even when a newer workbook is installed locally.
// check-parity.cjs verifies the current HTML and its embedded Wasm separately.
'use strict';
const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto');
const assert=require('node:assert/strict');
const sha=b=>crypto.createHash('sha256').update(b).digest('hex');
const archived={
  revision:'7aea6c6b9a28065c30db5201238ccd687d69b0e8',
  appSha256:'921999312b109161e7b8c8dddc1c51e6881cd3137b9a06e93f1e466bd7123c71',
  wasmSha256:'18d4c21cd0209bd535810957ae712c3b12ae1cf1597afd7d184ad1a55e0ff93e',
  functions:492,
  receipts:{
    verified:'656bc6e97dcaf8965638261f76e22b246243b0f49d0577f3e899b3897c955923',
    retention:'5fa49c683f8719061ac4ab164b728bf77252b2136b155765892df98f0591caaf',
    engines:'c998b2fb74b05064ea8af9bae1a462f482241b3ecb76c3ec542f54fe175c7916',
    browser:'35cb16cd699bfc6720ff9391be47bff679d57535ae24de65563168e4e515c3a1'
  }
};
function installed(){
  const html=fs.readFileSync(path.resolve(__dirname,'../../khartoum/Khartoum.html'));
  const data=/new WebAssembly\.Module\(\s*Uint8Array\.from\(atob\("([A-Za-z0-9+/=]+)"\)/.exec(html.toString());
  assert(data,'Missing Blood engine in Khartoum.html');
  const wasmSha256=sha(Buffer.from(data[1],'base64'));
  const wasm=require('../../khartoum/web/model-node.cjs').loadModel();
  assert.equal(wasm.sha256,wasmSha256,'Offline and local engines differ. Rebuild Khartoum.html.');
  return {appSha256:sha(html),wasmSha256,functions:wasm.supportedFunctions(wasm.engine).size};
}
function recorded(browser){
  if(browser.appSha256===archived.appSha256){
    for(const [name,digest] of Object.entries(archived.receipts)){
      assert.equal(sha(fs.readFileSync(path.resolve(__dirname,'../results/'+name+'.json'))),
        digest,'Published measurements changed in '+name);
    }
    assert.equal(browser.wasmSha256,archived.wasmSha256);
    return archived;
  }
  const build=installed();
  for(const key of ['appSha256','wasmSha256'])assert.equal(build[key],browser[key]);
  return build;
}
module.exports={installed,recorded,sha};

// The live sheet is a second copy of the offline Vite app. Use its existing
// portable workbook slot, so it needs no extra scripts or HTTP requests.
'use strict';
const assert=require('node:assert/strict');
const {createHash}=require('node:crypto');
const {isDeepStrictEqual}=require('node:util');
const {crc32,deflateSync}=require('node:zlib');

function render(app,workbook){
  const marker='<script id="kh-snapshot" type="application/octet-stream">';
  assert.equal(app.split(marker+'</script>').length,2,'Expected one empty snapshot slot');
  assert(app.includes('<meta name="kh-network" content="offline">'));
  const index=workbook.sheets.findIndex(s=>s.name==='Lookup');
  assert(index>=0&&workbook.sheets[index].rows[1][1]==='XLOOKUP');
  const bytes=Buffer.from(JSON.stringify({...workbook,index}));
  // A new public report gets its own browser library. Returning to the same
  // report reopens the visitor's changes, just like a local portable file.
  const id=createHash('sha256').update('kh-scorecard-1\0').update(bytes).digest('hex').slice(0,32);
  const payload=[id,bytes.length,crc32(bytes),deflateSync(bytes,{level:9}).toString('base64')].join('.');
  return app.replace(marker+'</script>',marker+payload+'</script>');
}

function publish(app,write,native,report,data){
  // Only emit the workbook rebuilt from the public result tables. An
  // unrelated, annotated or stale example file must stop deployment.
  const workbook=require('../../benchmarks/real/scorecard.cjs').publicWorkbook(report,data);
  assert.equal(report.appSha256,data.appSha256);
  assert.equal(report.wasmSha256,data.wasmSha256);
  assert(isDeepStrictEqual(JSON.parse(native),workbook),'Regenerate the public scorecard before publishing.');
  write('scorecard/index.html',render(app,workbook));
}
module.exports={render,publish};

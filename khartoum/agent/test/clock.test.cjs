'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {spawnSync}=require('node:child_process'),fs=require('node:fs'),{join}=require('node:path');
const {tmpdir}=require('node:os');
const {clock}=require('../../web/agent-batch.js');
const cli=join(__dirname,'../dist/khartoum.cjs');
const create=require('../dist/workbook.cjs');
function run(status,...args){
  const r=spawnSync(process.execPath,[cli,...args],{env:{...process.env,TZ:'America/Los_Angeles'},encoding:'utf8',timeout:60000});
  assert.equal(r.status,status,r.stderr);return JSON.parse(status===1?r.stderr:r.stdout);
}
const sample=(date1904=false)=>Buffer.from(JSON.stringify({name:'Time',index:0,date1904,sheets:[
  {name:'Report',styles:{},rows:[['=TODAY()','=NOW()','=YEAR(DATEVALUE("1 Jan"))','=TEXT(DATEVALUE("01-Sep"),"dddd")'],
    ['=YEAR(TODAY())','=HOUR(NOW())','=DAY(TODAY())','=YEAR(NOW())-2020']]}
]}));
test('UTC calendar parsing rejects normalization, ambiguous timestamps and real dates outside the workbook calendar',()=>{
  assert.deepEqual(clock('1900-01-01'),{now:1,asOf:'1900-01-01T00:00:00Z'});
  assert.equal(clock('1900-02-28').now,59);
  assert.equal(clock('1900-03-01').now,61);
  assert.equal(clock('1904-01-01').now,1462);
  assert.equal(clock('2024-02-29T12:00:00.000Z').now,45351.5);
  assert.equal(clock('2024-02-29T12:00:00.123Z').asOf,'2024-02-29T12:00:00.123Z');
  assert.equal(clock('9999-12-31').now,2958465);
  for(const invalid of ['','1900-02-29','2023-02-29','1899-12-31','2024-04-31','2024-13-01','2024-02-00',
    '2024-02-29T24:00:00Z','2024-02-29T01:00:00','2024-02-29T01:00:00+01:00','2024-02-01Z','2024-02-29\n',
    '2024-2-1','10000-01-01',[],null,undefined,'2024-02-01T12:00:00.000Z\n'])assert.equal(clock(invalid),null);
});
test('A real instant selects the missing year and the correct worksheet epoch',()=>{
  for(const epoch of [false,true]){
    const r=create().openWorkbook(sample(epoch),'khartoum','Time',{},clock('2021-03-01T12:00:00Z').now);
    const values=r.call('read_range',{range:'Report!A1:D1'}).cells.map(v=>v.value);
    const date=44256-(epoch?1462:0);
    assert.deepEqual(values,[date,date+.5,2021,'Wednesday']);
    assert.throws(()=>r.call('read_range',{range:'Report!A1',asOf:'2028-02-01'}),/arguments/);
    assert.throws(()=>r.recipes.validate({format:r.recipes.format,asOf:'2028-02-01',steps:[{tool:'overview'}]}),/recipe/);
  }
});
test('One operator-selected clock governs CLI reads, recipe replay, verification, both versions and file workers',t=>{
  const root=fs.mkdtempSync(join(tmpdir(),'kh-time-'));
  t.after(()=>fs.rmSync(root,{recursive:true,force:true}));
  const current=join(root,'Test.khartoum'),prior=join(root,'Earlier.khartoum'),file=join(root,'test.khrecipe.json');
  fs.writeFileSync(current,sample());fs.writeFileSync(prior,sample());
  const flags=['--as-of','2021-03-01T12:00:00Z'],date=flags[1];
  assert.match(run(1,'--as-of','2023-02-29',current,'overview').error,/real UTC/);
  const raw=run(0,...flags,current,'read_range','Report!A1:D2');
  assert.equal(raw.asOf,date);
  assert.deepEqual(raw.cells.map(v=>v.value),[44256,44256.5,2021,'Wednesday',2021,12,1,1]);
  const first=run(0,...flags,'--recipe-out',file,'--verify',current,'capture_checks','Report!A1:D2');
  assert(first.verification.identical);assert.equal(first.asOf,date);
  assert(!fs.readFileSync(file,'utf8').includes('asOf'));
  const repeated=run(0,...flags,'--require-pass','--verify',current,'run',file);
  assert.equal(repeated.checks.passed,8);assert(repeated.verification.identical);
  const late=run(2,'--as-of','2024-02-29','--require-pass',current,'run',file);
  assert(late.checks.failed>=7);assert.equal(late.asOf,'2024-02-29T00:00:00Z');
  const versions=run(0,...flags,'--against',prior,'--formulas','--require-pass',current,'compare_range','Report!A1:D2');
  assert.equal(versions.passed,8);assert.equal(versions.asOf,date);
  const batch=run(0,...flags,'--verify','--require-pass','batch',file,current,prior);
  assert.equal(batch.totals.verified,2);assert.equal(batch.totals.passed,2);assert.equal(batch.asOf,date);
  assert(!('asOf' in run(0,current,'overview')));
  assert.deepEqual(fs.readFileSync(current),sample());assert.deepEqual(fs.readFileSync(prior),sample());
});

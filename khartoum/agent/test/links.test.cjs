'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {resolve}=require('node:path'),fs=require('node:fs'),{spawnSync}=require('node:child_process');
const {zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
const create=require('../dist/workbook.cjs'),batch=require('../../web/agent-batch.js');
const fixture=ext=>resolve(__dirname,'../../examples/Marquee'+ext);
const raw=fs.readFileSync(fixture('.xlsx')),job=JSON.parse(fs.readFileSync(fixture('.khrecipe.json')));
const check='check_links',preview='preview_links',access={savedLinks:true};
const reader=(bytes=raw,grant=access)=>create().openWorkbook(bytes,'xlsx','Marquee',grant,46383.25);
function alter(...edits){
  const files=unzipSync(raw);
  for(const [name,find,replace] of edits){
    const path='xl/'+(typeof name==='number'?'externalLinks/externalLink'+name+'.xml':name);
    const xml=strFromU8(files[path]),updated=xml.replace(find,replace);
    assert.notEqual(updated,xml);files[path]=strToU8(updated);
  }
  return zipSync(files);
}
const noSource=out=>assert.doesNotMatch(JSON.stringify(out),/Counts|Rates|Auditorium|Gallery|Distribution|Marquee|2924|\[1\]|\.xlsx|file:|\.xml/);
test('Inventory is a paged visible-cell check independent of saved inputs and formula access',()=>{
  const s=reader(raw,{tools:[check]});
  const r=s.call(check,{limit:4}),more=s.call(check,{offset:r.next});
  assert.deepEqual([r.total,r.files,r.sheets,r.tables,r.checked,r.failed,r.ok,r.next,more.next],[9,2,2,0,1,1,false,4,null]);
  const rows=r.items.concat(more.items);
  assert.equal(new Set(rows.map(r=>r.address)).size,9);
  for(const row of rows)assert.deepEqual(row,{address:row.address,kind:'sheet'});
  noSource(rows);
  assert.deepEqual(s.call(check,{offset:100}).items,[]);
  assert.equal(s.call(check,{offset:100}).ok,false);
  for(const bad of [{sheet:'Rates'},{path:'link.xlsx'},{formula:true},{limit:0},{offset:-1}])
    assert.throws(()=>s.call(check,bad));
  for(const grant of [{},{formulas:true},{savedLinks:1},{savedLinks:true,tools:[check]}]){
    const scoped=reader(raw,grant);
    assert(!scoped.tools().some(t=>t.name===preview));
    assert.throws(()=>scoped.call(preview));
  }
  assert.throws(()=>reader(raw,{tools:[preview]}),/saved workbook inputs/);
  const focused=reader(raw,{tools:[check,'overview'],sheets:['Settlement']});
  for(const q of ['Check external links','Are there any workbook links?','¿Hay vínculos externos?','Revisa referencias externas']){
    const step=focused.planQuestion('Settlement!E5',q);
    assert.equal(step.tool,check);assert.equal(step.args.sheet,'Settlement');
  }
});
test('An explicit grant permits counts on a fresh copy, never a recipe step, a write or a source leak',()=>{
  const s=reader(),before=s.call(check),r=s.call(preview);
  assert.deepEqual([r.linked,r.sources,r.values,r.rewritten,r.unresolved,r.missingPoints,r.unrecorded],[9,2,13,9,0,0,0]);
  assert.deepEqual(r.comparison,{checked:29,before:0,after:29,improved:29,regressed:0,changedMismatches:0,savedErrorsToValues:0});
  assert.deepEqual(r.effects,{changed:29,downstream:20,clearedErrors:24,newErrors:0});
  noSource(r);assert.doesNotMatch(JSON.stringify(r),/Settlement!|C9|B6|3440|0\.15/);
  assert.deepEqual(s.call(check),before);
  assert.throws(()=>s.recipes.validate({format:job.format,steps:[{tool:preview}]}));
  for(const args of [{sheet:'Other'},{file:'new.xlsx'},{source:1},{commit:true},{values:true},{limit:4}])
    assert.throws(()=>s.call(preview,args));
  r.items[0].values=-1;
  assert.equal(s.call(preview,{sheet:'Settlement'}).items[0].values,8);
  const a=batch.replay(s,job);
  assert.deepEqual(a.checks,{checked:35,passed:0,failed:35,ok:false});
  assert(batch.verify(a,batch.replay(reader(),job)).identical);
  const reopened=reader(fs.readFileSync(fixture('-Reviewed.xlsx')),{});
  assert.deepEqual(batch.replay(reopened,job).checks,{checked:35,passed:35,failed:0,ok:true});
  assert.equal(reopened.call(check).total,0);
});
test('Incomplete, ambiguous and stale source data are counted without opening another file',()=>{
  const rate='<cell r="B6" t="n"><v>0.15</v></cell>';
  const p=(...edits)=>reader(alter(...edits)).call(preview);
  const missing=p([2,rate,''],[1,'sheetId="0"','sheetId="0" refreshError="1"']);
  assert.deepEqual([missing.values,missing.unrecorded,missing.missingPoints,missing.refreshErrors],[12,1,1,1]);
  assert(missing.comparison.after<29&&missing.comparison.changedMismatches>0);noSource(missing);
  const range=p([1,/<cell r="B2".*?<\/cell>/,'']);
  assert.deepEqual([range.values,range.unrecorded,range.missingPoints],[12,1,0]);
  for(const edits of [[[2,rate,rate+rate]],[[2,rate,rate+'<cell r="B6" t="n"><v>NaN</v></cell>']],
    [[2,'</sheetNames>','<sheetName val="rates"/></sheetNames>']],
    [[2,'</sheetDataSet>','<sheetData sheetId="0"/></sheetDataSet>']],
    [[2,'sheetId="0"','sheetId="1"']],[[2,/<externalBook.*<\/externalBook>/,'<oleLink/>']]]){
    const data=p(...edits);
    assert.deepEqual([data.unavailable,data.rewritten,data.unresolved,data.values],[1,4,5,8]);
    noSource(data);
  }
  const hidden=p(['worksheets/sheet1.xml',/<row r="9"/,'<row r="9" hidden="1"']);
  assert.deepEqual([hidden.linked,hidden.rewritten,hidden.values],[7,7,10]);
});
test('CLI differentiates an incomplete check, a denied preview and a count-only preview',()=>{
  const invoke=(...args)=>spawnSync(process.execPath,[resolve(__dirname,'../dist/khartoum.cjs'),...args],
    {encoding:'utf8',timeout:30000});
  const file=fixture('.xlsx');
  const open=invoke('--require-pass',file,check);
  assert.equal(open.status,2,open.stderr);assert.equal(JSON.parse(open.stdout).total,9);
  const blocked=invoke('--formulas',file,preview);
  assert.equal(blocked.status,1);assert.equal(blocked.stdout,'');
  const accepted=invoke('--tools',preview,'--saved-links',file,preview,'Settlement');
  assert.equal(accepted.status,0,accepted.stderr);
  assert.equal(JSON.parse(accepted.stdout).comparison.after,29);noSource(accepted.stdout);
  assert.deepEqual(raw,fs.readFileSync(file));
});

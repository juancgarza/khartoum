// Publish an example anyone can replay with the included local agent.
// Only the bundled Intermission example is read. Generate the amounts and
// verify the plan again at build time before writing the static page.
'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const {execFileSync}=require('node:child_process');
const {createHash}=require('node:crypto');
const {open}=require('../../khartoum/agent/api.cjs');
const root=path.resolve(__dirname,'../..');
const examples=path.join(root,'khartoum/examples');
const archive='Khartoum-Agent-Starter.zip';
const sha=data=>createHash('sha256').update(data).digest('hex');
const money=new Intl.NumberFormat('en-US',{style:'currency',currency:'USD'});
function verifyExample(){
  const file=path.join(examples,'Intermission.xlsx');
  const json=name=>JSON.parse(fs.readFileSync(path.join(examples,'Intermission.'+name+'.json'),'utf8'));
  const session=open(file,{formulas:true,tools:['preview_inputs','preview_recovery','trace_issues','check_cells']});
  const input='Shows!D4',result='Statement!E5',target=4380,values=[17,18,19];
  const response=session.call('preview_recovery',{input,values,checks:[{address:result,expected:target}]});
  assert.deepEqual(response.proposal,json('khplan'));
  assert.deepEqual(response.checks,json('khrecipe'));
  const {search}=response;
  assert.equal(search.status,'proposed');
  assert.deepEqual([search.initial,search.starts,search.candidates,search.matches],[13,4,3,1]);
  const trials=values.map((value,i)=>{
    const trial=session.call('preview_inputs',{edits:[{address:input,value}],watch:[result]});
    assert.equal(trial.clearedErrors,13);
    assert.equal(trial.newErrors,0);
    assert.deepEqual(trial.inputs,[{address:input,from:0,to:value}]);
    const [output]=trial.outputs;
    assert.equal(output.address,result);
    assert.equal(output.before.value,'#DIV/0!');
    assert.equal(output.after.type,'number');
    const amount=output.after.value;
    assert(Number.isFinite(amount));
    const row=search.rows[i];
    assert.deepEqual([row.value,row.remaining,row.introduced],[value,0,0]);
    assert.equal(row.status,amount===target?'match':'mismatch');
    return {value,amount,status:row.status};
  });
  const review=session.review(response.proposal,response.checks,{verify:true});
  assert.deepEqual([review.edits,review.clearedErrors,review.newErrors],[1,13,0]);
  assert.deepEqual([review.before.failed,review.after.passed,review.after.checked],[14,72,72]);
  assert(review.verification.identical&&review.after.ok);
  return {target,trials};
}
function render(zip){
  const {target,trials}=verifyExample();
  const sizes=new Intl.NumberFormat('en-US',{maximumFractionDigits:1});
  const fields={
    WEIGHT:sizes.format(zip.length/1024**2)+' MiB',SHA:sha(zip),TARGET:money.format(target),
    CSS:fs.readFileSync(path.join(__dirname,'agent.css'),'utf8')
  };
  for(const {value,amount,status} of trials){
    const delta=Math.round((amount-target)*100)/100;
    fields['TOTAL'+value]=money.format(amount);
    fields['GAP'+value]=status==='match'?'Matches the receipt':
      money.format(Math.abs(delta))+(delta>0?' above the receipt':' below the receipt');
  }
  return fs.readFileSync(path.join(__dirname,'agent.html'),'utf8')
    .replace(/@@([A-Z0-9]+)@@/g,(_,key)=>{
      assert(Object.hasOwn(fields,key),key);
      return fields[key];
    });
}
function publish(out,write,headers){
  const here=path.join(out,'dist-cloudflare','agent');
  fs.mkdirSync(here);
  // Assemble from the explicit package list, independent of any ZIPs in release/.
  execFileSync('python3',['-B',path.join(root,'scripts/package_agent.py'),'--starter','--out',out],
    {cwd:root,stdio:['ignore','ignore','inherit']});
  const zip=fs.readFileSync(path.join(out,archive));
  write('agent/'+archive,zip);
  write('agent/SHA256SUMS.txt',sha(zip)+'  '+archive+'\n');
  write('agent/index.html',render(zip));
  headers.push('/agent/*',"  Content-Security-Policy: default-src 'none'; img-src 'self'; style-src 'unsafe-inline'; font-src 'self'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'",
    '/agent/'+archive,'  Content-Type: application/zip','  Content-Disposition: attachment; filename="'+archive+'"');
}
module.exports={publish,render,verifyExample};

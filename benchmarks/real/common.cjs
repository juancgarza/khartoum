'use strict';
const path=require('node:path');
const fs=require('node:fs');
const assert=require('node:assert/strict');

const root=path.join(__dirname,'..','.out','verified');
const read=name=>JSON.parse(fs.readFileSync(path.join(root,name+'.json'),'utf8'));
const write=(name,data)=>fs.writeFileSync(path.join(root,name+'.json'),JSON.stringify(data));
const manifest=read('manifest');
assert.equal(manifest.items.length,400);
const pool=manifest.items.filter(r=>r.excluded===null);
const data=id=>read('cells/'+id);
const engines=['khartoum','calc','hyperformula'];

function same(a,b){
  if(typeof a==='number'&&typeof b==='number'){
    return Number.isFinite(a)&&Number.isFinite(b)&&Math.abs(a-b)<=1e-9*Math.max(1,Math.abs(a),Math.abs(b));
  }
  if(a&&b&&typeof a==='object'&&typeof b==='object')return !!a.error&&a.error===b.error;
  return a===b;
}
function compare(values,goals){
  if(!values||values.length!==goals.length)return 0;
  let n=0;
  for(let i=0;i<values.length;i++)if(same(values[i],goals[i]))n++;
  return n;
}
function distinct(a,b){
  return a.map((x,i)=>same(x,b[i])?null:i).filter(n=>n!=null);
}
function checkAll(values,goals,id){
  assert.equal(compare(values,goals),goals.length,'Result mismatch on '+id);
}
const runtime=require('../../khartoum/web/model-node.cjs').loadModel();
module.exports={fs,path,assert,root,manifest,read,write,pool,data,engines,same,compare,distinct,checkAll,runtime};

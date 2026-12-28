// Deterministic pairs from SpreadsheetBench, selected without loading
// Khartoum. These are related files. The direction is a convention, not
// chronological evidence. Never choose an easier cell after a refusal.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,basename,dirname,parse} from 'node:path/posix';
import {indexDigest} from './corpus-score.mjs';
import recorded from './recorded.cjs';
const {sha}=recorded;
const selectedHash='5c55e9d6620764105b0088ff490172861954e378c2dee3f0a61e7b0802e421cb';
const kinds=['input','answer','edit'];
const compare=(a,b)=>a===b?0:a<b?-1:1;
function checked(file,expected){
  const bytes=readFileSync(file);
  if(sha(bytes)!==expected)throw Error('Pinned corpus file has changed. Run corpus.py again.');
  return bytes;
}
function numbers({names,cells}){
  const result=new Map();
  for(const [tab,key,t,saved] of cells){
    if(t!==1)continue;
    const sheet=names[tab].toLowerCase(),value=Number(saved);
    assert(Number.isFinite(value));
    result.set(sheet+'\0'+key,{sheet,tab,key,value});
  }
  return result;
}
function firstChange(a,b){
  let selected=null;
  for(const [id,v] of a){
    const w=b.get(id);
    if(!w||Math.abs(v.value-w.value)<=1e-10*Math.max(1,Math.abs(v.value),Math.abs(w.value)))continue;
    if(selected&&(compare(selected.sheet,v.sheet)||selected.key-v.key)<=0)continue;
    selected={sheet:v.sheet,key:v.key,from:v.tab,to:w.tab};
  }
  if(!selected)return null;
  const {key,from,to}=selected;
  return {key,from,to};
}
function select(manifest,files,read){
  const groups=new Map(),pairs=[];
  for(const {sha256:id,path} of manifest){
    const entry=files.get(id);
    if(!entry||entry.macro||!entry.hashMatch||!entry.references)continue;
    const family=basename(dirname(path)),parts=parse(path).name.split('_');
    const variant=parts[0],role=parts.at(-1);
    if(!['input','answer'].includes(role))continue;
    if(!groups.has(family))groups.set(family,[]);
    const group=groups.get(family);
    assert(!group.some(v=>v.variant===variant&&v.role===role));
    group.push({id,variant,role});
  }
  for(const family of [...groups.keys()].sort()){
    const group=groups.get(family);
    if(group.length<2)continue;
    group.sort((a,b)=>kinds.indexOf(a.role)-kinds.indexOf(b.role)||compare(a.variant,b.variant));
    const values=group.map(({id})=>numbers(read(files.get(id))));
    for(const [i,a] of group.entries())for(let j=i+1;j<group.length;j++){
      const b=group[j];
      if(a.variant!==b.variant&&a.role!==b.role)continue;
      const cell=firstChange(values[i],values[j]);
      if(cell)pairs.push({family,kind:a.role===b.role?a.role:'edit',a:a.id,b:b.id,...cell});
    }
  }
  return pairs;
}
function loadCases(root){
  const index=JSON.parse(checked(join(root,'index.json'),indexDigest));
  const files=new Map(index.files.map(r=>[r.key,r]));
  const manifest=checked(join(root,'manifest.jsonl'),index.pins['manifest.jsonl']).toString().trim().split('\n').map(line=>JSON.parse(line));
  const pairs=select(manifest,files,entry=>JSON.parse(checked(join(root,'files',entry.key+'.json'),entry.answers)));
  assert.equal(sha(JSON.stringify(pairs)),selectedHash,'Different selection of addresses or files');
  return {index,files,pairs};
}
export {loadCases,selectedHash,kinds,select,checked};

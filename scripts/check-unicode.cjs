#!/usr/bin/env node
'use strict';
// node scripts/check-unicode.cjs /path/to/ucd
// Read the two test files from https://www.unicode.org/Public/17.0.0/ucd/.
// This checks equality through the actual worksheet evaluator. It does
// not rewrite the source text or require a particular displayed casing.
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const {createHash}=require('node:crypto');
const {engine,runBloodWorkbook,bloodResults}=require('../khartoum/web/model-node.cjs').loadModel();
const dir=process.argv[2];
if(!dir)throw Error('Pass a directory containing NormalizationTest.txt and CaseFolding.txt from Unicode 17.');
function* rows(name,hash){
  const bytes=fs.readFileSync(path.join(dir,name));
  assert.equal(createHash('sha256').update(bytes).digest('hex'),hash,'Check Unicode 17 file '+name);
  for(const line of bytes.toString('utf8').split(/\r?\n/)){
    const body=line.split('#')[0].trim();
    if(!body||body.startsWith('@'))continue;
    yield body.split(';').map(s=>s.trim());
  }
}
const literal=hex=>'"'+String.fromCodePoint(...hex.split(' ').map(h=>parseInt(h,16))).replaceAll('"','""')+'"';
const pairs=new Set();
function compare(a,b){if(a!==b)pairs.add(a+';'+b)}
for(const [source,nfc,nfd,nfkc,nfkd] of rows('NormalizationTest.txt','5019ffd530751a741900c849c0e010332f142a3612234639bd200b82138a87db')){
  compare(source,nfc);compare(source,nfd);compare(nfc,nfd);compare(nfkc,nfkd);
}
const canonical=pairs.size;
for(const [source,status,fold] of rows('CaseFolding.txt','ff8d8fefbf123574205085d6714c36149eb946d717a0c585c27f0f4ef58c4183')){
  if(status==='C'||status==='F')compare(source,fold);
}
const requests=Array.from(pairs);
for(let offset=0;offset<requests.length;offset+=1024){
  const batch=requests.slice(offset,offset+1024);
  const lines=batch.map((pair,i)=>i*16384+'\t='+pair.split(';').map(literal).join('='));
  const out=Array.from(bloodResults(runBloodWorkbook(engine,'T\tUnicode\n'+lines.join('\n'),46000)));
  assert.equal(out.length,batch.length);
  out.forEach(({id,type,text},i)=>{
    assert.equal(id,i*16384);assert.equal(type,4,batch[i]);
    assert.equal(text,'TRUE',batch[i]);
  });
}
console.log(canonical+' distinct canonical pairs and '+(pairs.size-canonical)+' additional case folds matched in Blood Wasm.');

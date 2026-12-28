'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {parse}=require('acorn'),{analyze}=require('eslint-scope');
const {readFileSync}=require('node:fs'),{resolve}=require('node:path');
// Check the actual reader after tree shaking. Catch a new worksheet module
// dependency here, before a particular file happens to need it in production.
test('The reader is closed over explicit codecs and local primitives',()=>{
  const source=readFileSync(resolve(__dirname,'../dist/workbook.cjs'),'utf8');
  const ast=parse(source,{ecmaVersion:'latest',ranges:true,sourceType:'script'});
  const free=analyze(ast,{ecmaVersion:2024,sourceType:'script',optimistic:true}).globalScope.through;
  const permitted=new Set(('Array Boolean Buffer DataView Date Error Float64Array JSON Map Math NaN Number Object Promise RegExp Set String Symbol '+
    'TextDecoder TextEncoder URL Uint32Array Uint8Array WeakMap WeakSet WebAssembly atob btoa crypto encodeURIComponent globalThis module parseInt require structuredClone').split(' '));
  assert.deepEqual([...new Set(free.map(r=>r.identifier.name).filter(k=>!permitted.has(k)))],[]);
  const imports=[];
  for(const ref of free)if(ref.identifier.name==='require'){
    const call=source.slice(ref.identifier.start,ref.identifier.start+50);
    const match=call.match(/^require\('([^']+)'\)/);
    assert(match);imports.push(match[1]);
  }
  assert.deepEqual(imports.sort(),['@xmldom/xmldom','fflate','ssf']);
  for(const ref of free)if(ref.identifier.name==='globalThis')
    assert(source.slice(ref.identifier.start).startsWith('globalThis.navigator?.language'));
  assert(!/new Function\s*\(|\beval\s*\(|\bimport\s*\(/.test(source));
});

'use strict';
const assert = require('node:assert/strict');
const os = require('node:os');
const path = require('node:path');
const {spawnSync} = require('node:child_process');
const {HyperFormula} = require('hyperformula');
const {loadModel} = require('../khartoum/web/model-node.cjs');

function workload(rows, kind='numeric') {
  const id=kind+'-'+rows;
  if (kind==='conditional') {
    const amount=rows*(rows+1)/2, premium=Math.ceil(rows/2)**2;
    const data=Array.from({length:rows},(_,i)=>[i+1, i%2?'REG':'PRO',
      '=IF(B'+(i+1)+'="PRO",A'+(i+1)+'*$E$1,A'+(i+1)+')',
      i ? null : '=SUM(C1:C'+rows+')', i ? null : 2]);
    return {id,kind,rows,data,expected:amount+premium,last:rows*(rows%2?2:1),slope:premium};
  }
  const data = Array.from({length:rows}, (_,i) => [i+1, 2, '=A'+(i+1)+'*B'+(i+1)+'*$E$1',
    i ? null : '=SUM(C1:C'+rows+')', i ? null : 1]);
  return {id,kind,rows,data,expected:rows*(rows+1),last:2*rows,slope:rows*(rows+1)};
}

function bloodAdapter({BloodWorkbook}, spec) {
  const entries = [];
  spec.data.forEach((row,y) => row.forEach((v,x) => {
    if (v !== null) entries.push([y+1,x+1,String(v)]);
  }));
  const book = new BloodWorkbook(['Data']);
  const read = (row, col) => +book.getFormattedCellValue(0,row,col);
  return {
    load() {
      for (const [row,col,text] of entries) book.setUserInput(0,row,col,text);
      book.evaluate();
      return read(1,4);
    },
    last() {return read(spec.rows,3)},
    edit(col, value) {
      const prior = book.getCellContent(0,1,col+1), next = String(value);
      book.setUserInput(0,1,col+1,next);
      book.evaluateEdits(0,[[col,0,prior,next]]);
      return read(1,4);
    },
    close() {book.dispose?.()}
  };
}

function hyperAdapter(spec) {
  // A single bulk update to an empty sheet, as in the other adapters.
  const book = HyperFormula.buildEmpty({licenseKey:'gpl-v3'});
  const sheet = book.getSheetId(book.addSheet('Data'));
  const total = {sheet,row:0,col:3};
  return {
    load() {
      book.setSheetContent(sheet, spec.data);
      return book.getCellValue(total);
    },
    last() {return book.getCellValue({sheet,row:spec.rows-1,col:2})},
    edit(col, value) {
      book.setCellContents({sheet,row:0,col}, [[value]]);
      return book.getCellValue(total);
    },
    close() {book.destroy()}
  };
}

function time(model, spec, repeats, edits) {
  const out = {load:[],edit:[],fanout:[]};
  for (let iteration=-1; iteration<repeats; iteration++) {
    const book = model(spec);
    try {
      const start = process.hrtime.bigint();
      const total = book.load();
      const load = Number(process.hrtime.bigint()-start)/1e6;
      assert.equal(total,spec.expected);
      assert.equal(book.last(),spec.last);
      if (iteration>=0) out.load.push(load);
      for (const [label, col] of [['edit',0],['fanout',4]]) {
        for (let j=0; j<edits; j++) {
          const original = spec.data[0][col];
          const next = original+1+j%5;
          const start = process.hrtime.bigint();
          const actual = book.edit(col,next);
          const elapsed = Number(process.hrtime.bigint()-start)/1e6;
          assert.equal(actual,spec.expected+(next-original)*(col===0?2:spec.slope));
          if (iteration>=0) out[label].push(elapsed);
        }
        assert.equal(book.edit(col,spec.data[0][col]),spec.expected);
      }
    } finally {
      book.close();
    }
  }
  return out;
}

function calc(request) {
  const proc = spawnSync(process.env.PYTHON || 'python3',[path.join(__dirname,'calc.py')],{
    encoding:'utf8', input:JSON.stringify(request), maxBuffer:64*1024*1024
  });
  if (proc.error) throw proc.error;
  if (proc.stderr) process.stderr.write(proc.stderr);
  if (proc.status!==0) throw Error('Calc failed with status '+proc.status);
  return JSON.parse(proc.stdout);
}

function stats(samples) {
  const v = samples.slice().sort((a,b)=>a-b);
  const mid = Math.floor(v.length/2);
  return {n:v.length, median:v.length%2?v[mid]:(v[mid-1]+v[mid])/2,
    p95:v[Math.ceil(v.length*.95)-1]};
}

function run() {
  const sizes = (process.env.ROWS || '1000,10000').split(',').map(Number);
  const repeats = Number(process.env.REPEATS || 9), edits = Number(process.env.EDITS || 9);
  for (const i of [...sizes,repeats,edits]) assert(Number.isSafeInteger(i)&&i>=1);
  assert(sizes.every(i=>i<=200000));
  const model = loadModel();
  const request = {workloads:['numeric','conditional'].flatMap(k=>sizes.map(n=>workload(n,k))), repeats, edits};
  const report = {
    measuredAt:new Date().toISOString(), unit:'ms', warmups:1, repeats, edits,
    system:{cpu:os.cpus()[0].model, platform:os.platform(), release:os.release(),
      arch:os.arch(), parallelism:os.availableParallelism(), node:process.version},
    workload:request.workloads.map(({id,kind,rows,expected,data})=>({id,kind,rows,expected,
      formulas:rows+1,filled:rows*3+2,first:data[0]})),
    engines:{
      khartoum:{version:'Blood / WebAssembly', wasmSha256:model.sha256,
        functions:model.supportedFunctions(model.engine).size,samples:{}},
      hyperformula:{version:HyperFormula.version, samples:{}},
    }
  };
  const adapters={khartoum:s=>bloodAdapter(model,s),hyperformula:hyperAdapter};
  report.order=(process.env.ENGINE_ORDER||'khartoum,hyperformula,calc').split(',');
  assert.deepEqual([...report.order].sort(),['calc','hyperformula','khartoum']);
  for (const name of report.order) {
    if(name==='calc'){
      console.error('LibreOffice Calc through UNO');
      report.engines.calc=calc(request);
      continue;
    }
    for (const spec of request.workloads) {
      console.error(name, spec.id);
      report.engines[name].samples[spec.id]=time(adapters[name],spec,repeats,edits);
    }
  }
  for (const [name, engine] of Object.entries(report.engines)) {
    engine.summary = {};
    for (const {id:n} of request.workloads) {
      const results = engine.summary[n]={};
      for (const k of ['load','edit','fanout']) {
        const samples=engine.samples[n][k];
        assert.equal(samples.length,k==='load'?repeats:repeats*edits);
        assert(samples.every(v=>Number.isFinite(v)&&v>0));
        results[k]=stats(samples);
      }
      console.error([name,n,...Object.values(results).map(s=>s.median.toFixed(3))].join('\t'));
    }
  }
  return report;
}

if (require.main===module) console.log(JSON.stringify(run(),null,2));
module.exports={workload,stats};

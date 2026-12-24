// The exact Wasm payload and JS model the worksheet uses. No browser, no DOM.
const fs = require('node:fs');
const path = require('node:path');
const {compileFunction} = require('node:vm');
const {createHash} = require('node:crypto');
const {engines} = require('./pack.cjs');

function loadModel() {
  const wasm = Buffer.from(engines().sheet, 'base64');
  const module = new WebAssembly.Module(wasm);
  const engine = new WebAssembly.Instance(module, {
    env: {kh_sheet_request() {throw Error('Unexpected macro request')}}
  }).exports;
  engine.__wasm_call_ctors();
  const scripts = ['dependencies.js', 'numeric.js', 'conditional.js', 'blood-model.js']
    .map(file => fs.readFileSync(path.resolve(__dirname, file), 'utf8'));
  const api = compileFunction([
    'const maxCols=16384, maxRows=1048576, blockLimit=250000, book={sheets:[{name:"Data"}]};',
    ...scripts,
    'return {BloodWorkbook,runBloodWorkbook,bloodResults,supportedFunctions};'
  ].join('\n'), ['engine','Codec'])(engine,{SSF:require('ssf')});
  return {...api, engine, sha256:createHash('sha256').update(wasm).digest('hex')};
}
module.exports = {loadModel};

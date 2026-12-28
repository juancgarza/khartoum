// Add only explicitly named launch assets to an isolated copy of the site.
'use strict';
const path=require('node:path');
const fs=require('node:fs');
const {createHash}=require('node:crypto');
const assert=require('node:assert/strict');
const root=path.resolve(__dirname,'../..');
const cache=path.join(root,'launch/.cache/benchmark');
const web=path.join(root,'khartoum/web');
const bench=path.join(root,'benchmarks');
const delivery=path.join(root,'launch/output/Benchmarks');
const stage=process.argv[2];
assert(['short','wide','both'].includes(stage),'Select short, wide or both');
const short=stage==='short',vertical=stage==='both';
const src=short?'preview':'film';
const out=fs.mkdtempSync(path.join(cache,'site-'));
const dist=path.join(out,'dist-cloudflare');
const summary=require('../../benchmarks/results/verified.json').summary;
const read=file=>fs.readFileSync(file,'utf8');
const contentHash=data=>"'sha256-"+createHash('sha256').update(data).digest('base64')+"'";
const write=(file,value)=>{
  assert(Buffer.byteLength(value)<25*1024*1024&&value.length,file);
  fs.writeFileSync(path.join(dist,file),value,{flag:'wx'});
};
const add=(name,file)=>{
  assert(fs.lstatSync(file).isFile());
  write('benchmarks/'+name,fs.readFileSync(file));
};
fs.mkdirSync(path.join(dist,'benchmarks'),{recursive:true});
const base=path.join(web,'dist-cloudflare');
for(const file of ['index.html','404.html'])write(file,fs.readFileSync(path.join(base,file)));
const cfg=JSON.parse(read(path.join(web,'wrangler.workers.jsonc')));
assert.equal(cfg.assets.directory,'./dist-cloudflare');
assert.equal(cfg.name,'khartoum');
fs.writeFileSync(path.join(out,'wrangler.workers.jsonc'),JSON.stringify(cfg,null,2));
add('mark.svg',path.join(web,'mark.svg'));
for(const name of ['anton.woff2','openmono-regular-latin.woff2','Anton-OFL.txt','OpenMono-OFL.txt']){
  add(name,path.join(web,'fonts',name));
}
add('cover.jpg',path.join(cache,'cover.jpg'));
add('film.mp4',path.join(cache,src+'.mp4'));
add('film.webm',path.join(cache,src+'.webm'));
add('film.vtt',short?path.join(cache,'preview.vtt'):path.join(delivery,'Khartoum-Benchmarks.vtt'));
if(!short)for(const ext of ['mp4','vtt']){
  add('short.'+ext,path.join(delivery,'Khartoum-Benchmarks-Short.'+ext));
}
if(vertical)add('portrait.mp4',path.join(cache,'portrait.mp4'));
add('Khartoum-Nocturne.mp3',path.join(delivery,'Khartoum-Nocturne.mp3'));
for(const ext of ['xlsx','khartoum']){
  const filename='Khartoum-Benchmarks.'+ext;
  add(filename,path.join(bench,filename));
}
for(const filename of ['verified.json','retention.json','engines.json','browser.json']){
  add(filename,path.join(bench,'results',filename));
}
const n=x=>x.toLocaleString('en-US');
const title='Khartoum · '+summary.corpus.files+' real workbooks';
const desc='Watch a spreadsheet engine written in Blood take on a horse show and a school timetable. Compare its results with LibreOffice Calc and HyperFormula.';
const url='https://khartoum.jcgarzar.workers.dev/benchmarks/';
const alt='A red chess knight on the Enter key next to the title Khartoum and the words '+summary.corpus.files+' real workbooks.';
const head=[
  '<title>'+title+'</title><link rel="icon" href="mark.svg">',
  '<link rel="canonical" href="'+url+'"><meta name="description" content="'+desc+'">',
  '<meta property="og:type" content="website"><meta property="og:url" content="'+url+'">',
  '<meta property="og:title" content="'+title+'"><meta property="og:description" content="'+desc+'">',
  '<meta property="og:image" content="'+url+'cover.jpg"><meta property="og:image:alt" content="'+alt+'">',
  '<meta property="og:image:width" content="1280"><meta property="og:image:height" content="720">',
  '<meta name="twitter:card" content="summary_large_image">',
  '<meta name="twitter:title" content="'+title+'"><meta name="twitter:description" content="'+desc+'">',
  '<meta name="twitter:image" content="'+url+'cover.jpg"><meta name="twitter:image:alt" content="'+alt+'">'
].join('\n');
const hero=[
  '<header><a class="brand" href="/"><img src="mark.svg" alt="">KHARTOUM</a><a href="/">Open worksheet ↗</a></header>',
  '<video controls playsinline preload="metadata" aria-label="Khartoum benchmark film" poster="cover.jpg" data-offset="'+(short?4:0)+'">',
  '<source type="application/vnd.apple.mpegurl" src="stream/movie.m3u8">',
  '<source type="video/mp4" src="film.mp4"><source type="video/webm" src="film.webm">',
  '<track kind="captions" label="English" srclang="en" src="film.vtt"></video>',
  '<div class="meta"><span>'+(short?'00:36 · SHORT FILM':'00:48 · FILM')+' &nbsp; / &nbsp; BLOOD + WEBASSEMBLY</span><a href="film.mp4" download="Khartoum-Benchmarks.mp4">Download film ↓</a></div>',
  '<h1>'+summary.corpus.files+' real workbooks</h1>',
  '<p class="lede">Khartoum opened all '+summary.corpus.files+' files from SpreadsheetBench Verified in a browser. We compared saved answers in <b>'+summary.screened.files+' workbooks</b> and timed only the files where all three engines agreed. See the <a href="#case-35742">horse show</a> or the <a href="#case-50916">school timetable</a>.</p>',
  '<p class="newer"><a href="/agent/">Try Khartoum Agent →</a> Trace a settlement to one exchange rate and test it against a receipt.</p>'
].join('\n');
const notes=[
  '<aside><h2>Explore the measurements</h2>',
  '<p>Open the workbook to trace each median back to its trials. The BySize sheet groups files by formula count. FileRuns contains the original observations.</p>',
  '<div class="assets"><a href="Khartoum-Benchmarks.xlsx" download>Excel workbook ↓</a><a href="Khartoum-Benchmarks.khartoum" download>Khartoum file ↓</a>',
  '<a href="verified.json" download>Raw measurements ↓</a><a href="retention.json" download>Save checks ↓</a></div>',
  '<h2>What the numbers mean</h2>',
  '<p>These are independent engine tests using completed files from <a href="https://github.com/RUCKBReasoning/SpreadsheetBench">SpreadsheetBench Verified</a>. The official benchmark scores instruction following. We used saved formula answers, which can be stale. We did not recalculate in Microsoft Excel. An open file can still have errors.</p>',
  '<p>Each file contributes the median of 27 trials. The workload is mostly small. The typical load file had '+summary.load.medianFormulas+' formulas and the typical edit file had '+summary.edit.medianFormulas+'. A local UNO call is included for Calc. Khartoum and HyperFormula run in Node. Times exclude file parsing and painting. The import test measures a separate pass through Chromium.</p>',
  '<p>After an XLSX save and reopen, all '+n(summary.corpus.formulas)+' formulas retained their positions and text in Khartoum. Replacing the '+n(summary.screened.formulas)+' saved answers in comparable files with a marker left the calculated results unchanged. Those checks measure consistency. Formatting, drawings and macros were outside the test.</p>',
  '<p>Adapted case metadata and measurements from <a href="https://arxiv.org/abs/2406.14991">Zeyao Ma et al.</a> and the Verified team with Shortcut.ai. Shared under <a href="https://creativecommons.org/licenses/by-sa/4.0/">CC BY-SA 4.0</a>. We selected one completed file per task, counted formulas, screened files and measured engine behavior.</p>',
  '<div class="assets"><a href="Khartoum-Nocturne.mp3" download>Khartoum Nocturne · MP3 ↓</a><a href="film.vtt" download>Captions ↓</a>',
  vertical?'<a href="portrait.mp4" download="Khartoum-Vertical.mp4">Vertical film ↓</a>':'',
  short?'':'<a href="short.mp4" download="Khartoum-Short.mp4">36-second film ↓</a><a href="short.vtt" download="Khartoum-Short.vtt">Short captions ↓</a>',
  '<a href="engines.json" download>Control trials ↓</a><a href="browser.json" download>Browser trials ↓</a></div></aside>'
].join('\n');
const html=read(path.join(bench,'report.html'))
  .replace(/<title>.*?<\/title>/,()=>head)
  .replace('</style>',()=>read(path.join(__dirname,'site.css'))+'\n</style>')
  .replace('<body>',()=>'<body>\n'+hero)
  .replace('</footer>',()=>'</footer>\n'+notes);
const scripts=Array.from(html.matchAll(/<script>([\s\S]*?)<\/script>/g));
assert.equal(scripts.length,1);
const headers=read(path.join(base,'_headers')).trim().split('\n');
const policy=headers.splice(headers.findIndex(s=>s.includes('Content-Security-Policy:')),1)[0];
assert.equal((policy.match(/sha256-/g)||[]).length,3);
const companion=["default-src 'none'","script-src "+contentHash(scripts[0][1]),"media-src 'self' blob:","connect-src 'self'",
  "img-src 'self'","style-src 'unsafe-inline'","font-src 'self'","base-uri 'none'","form-action 'none'","frame-ancestors 'none'"].join('; ');
headers.push('/',policy,'/index.html',policy,'/404.html',policy,'/benchmarks/*','  Content-Security-Policy: '+companion);
headers.push('/benchmarks/Khartoum-Benchmarks.khartoum','  Content-Type: application/octet-stream',
  '  Content-Disposition: attachment; filename="Khartoum-Benchmarks.khartoum"');
require('./agent-page.cjs').publish(out,write,headers);
require('./changelog-page.cjs').publish(out,write,headers);
const streams=require('./film-stream.cjs');
streams.publish(dist,headers,'benchmarks','film.mp4',short?36:48);
streams.publish(dist,headers,'changelog','horse.mp4',36);
write('_headers',headers.join('\n')+'\n');
write('benchmarks/index.html',html);
console.log(out);

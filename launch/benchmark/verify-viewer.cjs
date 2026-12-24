// Verify a self-contained comparison with the final embedded film and captions.
'use strict';
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {pathToFileURL}=require('node:url');
const {resolve}=require('node:path');
const assert=require('node:assert/strict');
const results=require('../../benchmarks/results/engines.json');
const verified=require('../../benchmarks/results/verified.json');
const retention=require('../../benchmarks/results/retention.json').summary;
const {stats}=require('../../benchmarks/run.cjs');
const ms=x=>x.toFixed(x<1?3:2)+' ms';

const file=pathToFileURL(resolve(process.argv[2]||'../../release/Khartoum-Benchmarks.html')).href;
const engineNames=['khartoum','calc','hyperformula'];
const operations=['load','edit','fanout'];
(async()=>{
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    for(const width of [728,360]){
      const page=await browser.newPage({viewport:{width,height:930},offline:true,reducedMotion:'reduce'});
      const errors=[];
      page.on('pageerror',e=>errors.push(e.message));
      page.on('request',r=>{if(/^https?:/.test(r.url()))errors.push('Network request')});
      await page.goto(file);
      await page.waitForFunction(()=>document.querySelectorAll('.row').length===9);
      const movie=await page.locator('video').count();
      if(movie){
        await page.waitForFunction(()=>document.querySelector('video').readyState>=1);
        assert(await page.evaluate(async()=>{
          const v=document.querySelector('video');
          if(v.textTracks.length!==1||Math.abs(v.duration-48)>.07)return false;
          v.textTracks[0].mode='hidden';
          return true;
        }));
        await page.waitForFunction(()=>document.querySelector('video').textTracks[0].cues?.length>=12);
        for (const [i,sec] of [16,20,24,32,36].entries()){
          await page.locator('.jump button').nth(i).click();
          await page.waitForFunction(t=>{
            const v=document.querySelector('video');
            return !v.seeking&&!v.paused&&v.currentTime>t&&v.currentTime<=t+3.9&&
              document.querySelector('.jump button[aria-current]')&&document.querySelector('section.now');
          },sec);
          await page.evaluate(()=>document.querySelector('video').pause());
          assert.equal(await page.locator('#work').inputValue(),'verified');
          assert.equal(await page.locator('#case').inputValue(),['','','','50916','35742'][i]);
          assert.equal(await page.locator('section.now').getAttribute('id'),'time-'+['agreement','load','edit','edit','load'][i]);
        }
      }
      const real=verified.summary;
      const expected={};
      for(const stat of ['median','p95','fastest']){
        expected[stat]={};
        for(const [key,g] of Object.entries({'':real,...real.groups})){
          expected[stat][key]=[
            ...engineNames.map(e=>String(g.coverage[e].files)),
            ...['load','edit'].flatMap(op=>engineNames.map(e=>stat==='fastest'?
              g.fastest[op][e]+' / '+g[op].files:ms(g.times[op][e][stat])))
          ];
        }
        if(stat==='fastest')continue;
        for(const r of verified.cases.filter(r=>r.times)){
          expected[stat][r.id]=(r.checks.changed?['load','edit']:['load'])
            .flatMap(op=>engineNames.map(e=>ms(stats(r.times[e][op])[stat])));
        }
      }
      const actual=await page.evaluate(()=>{
        const pick=(id,val)=>{
          const s=document.getElementById(id);
          s.value=val;s.dispatchEvent(new Event('change'));
        };
        const all={};
        pick('work','verified');
        for(const stat of ['median','p95','fastest']){
          pick('case','');pick('metric',stat);all[stat]={};
          for(const c of document.getElementById('case').options){
            if(stat==='fastest'&&c.parentNode.label==='Individual workbooks')continue;
            pick('case',c.value);
            if(document.documentElement.scrollWidth>innerWidth)throw Error('Overflow on '+c.value);
            all[stat][c.value]=Array.from(document.querySelectorAll('.row strong'),s=>s.textContent);
          }
        }
        return all;
      });
      assert.deepEqual(actual,expected);
      await page.locator('#work').selectOption('imports');
      assert.deepEqual(await page.locator('.import strong').allTextContents(),[
        real.opened.files+' / 400',real.opened.elapsed.median.toFixed(1)+' ms',real.opened.elapsed.p95.toFixed(1)+' ms',
        real.opened.matchedFiles+' / '+real.screened.files,real.opened.matchedFormulas.toLocaleString('en-US'),String(real.opened.withFormulaErrors),
        retention.formulaLocations+' / '+retention.attempted,retention.unchangedFormulaText.toLocaleString('en-US'),retention.recomputed.toLocaleString('en-US')]);
      assert(!/undefined|NaN/.test(await page.locator('body').innerText()));
      assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
      const ledger=await page.evaluate(()=>{
        const chooser=document.getElementById('file'),rows={};
        for(const {value} of Array.from(chooser.options).slice(1)){
          chooser.value=value;
          chooser.dispatchEvent(new Event('change'));
          if(document.documentElement.scrollWidth>innerWidth)throw Error('File overflow '+value);
          if(/undefined|NaN/.test(document.body.innerText))throw Error('Missing file entry '+value);
          rows[value]=Array.from(document.querySelectorAll('#plots strong'),n=>n.textContent);
        }
        return rows;
      });
      assert.equal(Object.keys(ledger).length,verified.cases.length);
      for(const c of verified.cases){
        const fmt=n=>n.toLocaleString('en-US');
        const api=c.checks?engineNames.map(e=>fmt(c.checks.engines[e].matched)):[];
        const values=c.open.status==='opened'?[c.open.elapsed.toFixed(1)+' ms',fmt(c.open.sourceCount),fmt(c.open.errorCount),...api]:[];
        assert.deepEqual(ledger[c.id],values,c.id);
      }
      await page.locator('#work').selectOption('numeric');
      for (const size of ['1000','10000']){
        await page.locator('#size').selectOption(size);
        for(const work of ['numeric','conditional']){
          await page.locator('#work').selectOption(work);
          for(const stat of ['median','p95']){
            await page.locator('#metric').selectOption(stat);
            const actual=await page.locator('section .row strong').allTextContents();
            const expected=operations.flatMap(event=>engineNames.map(k=>
              results.engines[k].summary[work+'-'+size][event][stat].toFixed(2)+' ms'));
            assert.deepEqual(actual,expected);
            assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
            if(movie)assert.equal(await page.evaluate(()=>document.querySelector('video').paused),true);
          }
        }
      }
      assert.deepEqual(errors,[]);
      console.log('Verified at',width,'px.',real.load.files,'timed files, three size groups, fastest results, all 400 imports and 72 control values.',
        movie?'Playback, chapters and timed text OK.':'Standalone charts.');
      await page.close();
    }
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});

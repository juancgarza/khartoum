// Exercise the release through Wrangler before uploading. No outside requests.
import {withCloudflare} from '../../khartoum/web/react/test-cloudflare.mjs';
import {createRequire} from 'node:module';
import streams from './film-stream.cjs';
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';
import {resolve,join} from 'node:path';
import {readFile,readdir} from 'node:fs/promises';

const require=createRequire(new URL('../../khartoum/web/package.json',import.meta.url));
const {chromium}=require('playwright-core');
const temp=resolve(process.argv[2]);
process.chdir(temp);
const release=join(temp,'dist-cloudflare');
const names=await readdir(join(release,'benchmarks'));
const results=JSON.parse(await readFile(join(release,'benchmarks','verified.json'),'utf8'));
function times(id,operation){
  const row=results.cases.find(c=>c.id===id);
  return ['khartoum','calc','hyperformula'].map(engine=>{
    const values=row.times[engine][operation].slice().sort((a,b)=>a-b);
    const middle=Math.floor(values.length/2);
    const median=values.length%2?values[middle]:(values[middle-1]+values[middle])/2;
    return median.toFixed(median<1?3:2)+' ms';
  });
}
const browser=await chromium.launch({executablePath:process.env.CHROME});
try{
  await withCloudflare('Workers',temp,async url=>{
    const landing=await fetch(url);
    assert.equal((landing.headers.get('content-security-policy')?.match(/sha256-/g)||[]).length,3);
    assert.equal(Buffer.compare(Buffer.from(await landing.arrayBuffer()),await readFile(join(release,'index.html'))),0);
    const agent=url+'agent/';
    const home=await fetch(url+'agent');
    assert.equal(home.url,agent);
    assert.equal(home.status,200);
    const policy=home.headers.get('content-security-policy')||'';
    assert.match(policy,/default-src 'none'/);
    assert.doesNotMatch(policy,/script-src|connect-src|unsafe-eval/);
    const starter='Khartoum-Agent-Starter.zip';
    const agentFile=name=>join(release,'agent',name);
    assert.deepEqual((await readdir(join(release,'agent'))).sort(),[starter,'SHA256SUMS.txt','index.html']);
    assert.equal(await home.text(),await readFile(agentFile('index.html'),'utf8'));
    const zip=await readFile(agentFile(starter));
    const digest=createHash('sha256').update(zip).digest('hex');
    assert.equal(await (await fetch(agent+'SHA256SUMS.txt')).text(),digest+'  '+starter+'\n');
    const download=await fetch(agent+starter,{method:'HEAD'});
    assert.equal(download.status,200);
    assert.match(download.headers.get('content-type'),/^application\/zip/);
    assert.equal(download.headers.get('content-disposition'),'attachment; filename="'+starter+'"');
    const changelog=url+'changelog/';
    const news=await fetch(url+'changelog');
    assert.equal(news.url,changelog);
    assert.equal(news.status,200);
    const newsPolicy=news.headers.get('content-security-policy')||'';
    assert.match(newsPolicy,/default-src 'none'/);
    assert.match(newsPolicy,/media-src 'self'/);
    assert.doesNotMatch(newsPolicy,/script-src|connect-src|unsafe-eval/);
    assert.equal(await news.text(),await readFile(join(release,'changelog/index.html'),'utf8'));
    const updates=['CHANGELOG.md','One-Horsepower.xlsx','One-Horsepower.zip','horse.jpg','horse.mp4','horse.vtt','horse.webm'];
    assert.deepEqual((await readdir(join(release,'changelog'))).sort(),[...updates,'index.html','stream']);
    for(const file of updates){
      const response=await fetch(changelog+file);
      assert.equal(response.status,200,file);
      if(/\.(xlsx|zip|md)$/.test(file))assert.equal(response.headers.get('content-disposition'),'attachment; filename="'+file+'"');
      assert.equal(Buffer.compare(Buffer.from(await response.arrayBuffer()),await readFile(join(release,'changelog',file))),0,file);
    }
    const start=url+'benchmarks/';
    const dest=await fetch(url+'benchmarks');
    assert.equal(dest.url,start);
    assert.equal(dest.status,200);
    assert.match(dest.headers.get('content-security-policy')||'',/media-src 'self'/);
    for(const [route,seconds] of [['benchmarks',names.includes('short.mp4')?48:36],['changelog',36]]){
      const folder=join(release,route,'stream');
      for(const name of streams.inspect(folder,seconds)){
        const response=await fetch(url+route+'/stream/'+name);
        assert.equal(response.status,200,name);
        assert.equal(response.headers.get('content-type')?.split(';')[0].toLowerCase(),streams.type(name),name);
        assert.equal(Buffer.compare(Buffer.from(await response.arrayBuffer()),await readFile(join(folder,name))),0,name);
      }
    }
    for(const file of names.filter(f=>f!=='index.html'&&f!=='stream')){
      const response=await fetch(start+file);
      assert.equal(response.status,200,file);
      if(file.endsWith('.khartoum')){
        assert.match(response.headers.get('content-type')||'',/^application\/octet-stream/);
        assert.match(response.headers.get('content-disposition')||'',/^attachment/);
      }
      assert.equal(Buffer.compare(Buffer.from(await response.arrayBuffer()),await readFile(join(release,'benchmarks',file))),0,file);
    }
    for(const width of [1032,360]){
      const page=await browser.newPage({viewport:{width,height:1000},reducedMotion:'reduce'});
      const errors=[];
      page.on('pageerror',e=>errors.push(e.message));
      page.on('console',m=>{if(m.type()==='error')errors.push(m.text().slice(0,140))});
      page.on('request',r=>{if(/^https?:/.test(r.url())&&!r.url().startsWith(url))errors.push('Outside request')});
      await page.goto(start);
      await page.waitForFunction(()=>document.querySelectorAll('.row').length===9&&document.querySelector('video')?.readyState>=1);
      await page.evaluate(()=>document.fonts.ready);
      assert.equal(await page.locator('video source').first().getAttribute('src'),'stream/movie.m3u8');
      const card=await page.evaluate(async()=>{
        const tag=name=>document.querySelector('meta[name="twitter:'+name+'"]').content;
        const image=new Image();
        image.src='cover.jpg';
        await image.decode();
        return [tag('card'),tag('image'),tag('image:alt'),image.naturalWidth,image.naturalHeight];
      });
      assert.equal(card[0],'summary_large_image');
      assert.equal(card[1],'https://khartoum.jcgarzar.workers.dev/benchmarks/cover.jpg');
      assert.match(card[2],/chess knight/);
      assert.deepEqual(card.slice(3),[1280,720]);
      if(process.env.KH_SITE_PROOF)await page.screenshot({path:process.env.KH_SITE_PROOF+'-'+width+'.png',fullPage:true});
      const offset=await page.evaluate(()=>{
        const v=document.querySelector('video');
        v.textTracks[0].mode='hidden';
        return Number(v.dataset.offset);
      });
      assert([0,4].includes(offset));
      await page.waitForFunction(n=>{
        const v=document.querySelector('video');
        return v.textTracks[0].cues?.length===(n?11:14)&&Math.abs(v.duration-(48-3*n))<.08;
      },offset);
      const playback=()=>page.locator('video').evaluate(v=>({
        duration:v.duration,playhead:v.currentTime,state:v.readyState,paused:v.paused,
        seekable:v.seekable.length?v.seekable.end(0):null,buffer:v.buffered.length?v.buffered.end(0):0,
        chart:document.querySelector('section.now')?.id
      }));
      for(const [i,t] of [16,20,24,32,36].entries()){
        if(process.env.KH_MEDIA_LOG)console.log('Before',i,await playback());
        await page.locator('.jump button').nth(i).click();
        if(process.env.KH_MEDIA_LOG)console.log('Jump',i,await playback());
        const target='time-'+['agreement','load','edit','edit','load'][i];
        await page.waitForFunction(({s,target})=>{
          const v=document.querySelector('video');
          return !v.paused&&!v.seeking&&v.currentTime>s&&v.currentTime<s+4&&document.querySelector('section.now')?.id===target;
        },{s:t-offset,target},{timeout:9000}).catch(async error=>{
          console.error('Unable to play chapter',i,await playback(),errors);
          throw error;
        });
        await page.locator('video').evaluate(v=>v.pause());
        assert.equal(await page.locator('#case').inputValue(),['','','','50916','35742'][i]);
        assert.equal(await page.locator('section.now').getAttribute('id'),target);
      }
      await page.locator('#work').selectOption('imports');
      assert.equal(await page.locator('#file option').count(),401);
      await page.locator('#file').selectOption('35739');
      assert.match(await page.locator('#note').textContent(),/TIME/);
      const horses=page.locator('.lede a[href="#case-35742"]');
      await horses.click();
      await page.waitForFunction(()=>document.querySelector('#case').value==='35742');
      assert.deepEqual(await page.locator('#time-load strong').allTextContents(),times('35742','load'));
      assert.equal((await playback()).paused,true);
      await page.locator('#case').selectOption('50916');
      await horses.click();
      assert.equal(await page.locator('#case').inputValue(),'35742');
      await page.locator('.lede a[href="#case-50916"]').click();
      await page.waitForFunction(()=>document.querySelector('#case').value==='50916');
      assert.deepEqual(await page.locator('#time-edit strong').allTextContents(),times('50916','edit'));
      await page.goto(start+'#case-35739');
      await page.waitForFunction(()=>document.querySelector('#work').value==='imports');
      assert.equal(await page.locator('#file').inputValue(),'35739');
      await page.goto(start+'#case-35742');
      await page.reload();
      assert.equal(await page.locator('#case').inputValue(),'35742');
      assert.equal((await playback()).paused,true);
      assert(await page.locator('#time-load').evaluate(el=>el.getBoundingClientRect().top<innerHeight));
      assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
      await page.getByRole('link',{name:/Try Khartoum Agent/}).click();
      assert.equal(page.url(),agent);
      await page.evaluate(()=>document.fonts.ready);
      assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
      assert.equal(await page.locator('details code').textContent(),digest);
      for(const [rate,sum] of [[17,'$4,637.66'],[18,'$4,380.00'],[19,'$4,149.48']]){
        await page.getByText(String(rate),{exact:true}).click();
        assert.equal(await page.locator('.result strong:visible').textContent(),sum);
      }
      const event=page.waitForEvent('download');
      await page.getByRole('link',{name:/Get the starter/}).click();
      const item=await event;
      assert.equal(item.suggestedFilename(),starter);
      assert.equal(Buffer.compare(zip,await readFile(await item.path())),0);
      await page.getByRole('link',{name:/Try it in Khartoum/}).click();
      await page.waitForFunction(()=>window.khartoumReady);
      assert.equal(page.url(),url+'?try=investigate');
      await page.getByRole('button',{name:'Allow formula access and investigate'}).waitFor();
      await page.goto(agent);
      await page.locator('a[href="/changelog/"]:visible').last().click();
      assert.equal(page.url(),changelog);
      await page.evaluate(()=>document.fonts.ready);
      const releases=await page.locator('article').count();
      assert(releases>=3);
      assert.equal(await page.locator('aside nav a').count(),releases);
      assert.equal(await page.locator('script').count(),0);
      assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
      assert.deepEqual(await page.locator('a[href^="#"]').evaluateAll(links=>
        links.filter(a=>!document.getElementById(a.hash.slice(1))).map(a=>a.hash)),[]);
      const getNotes=page.waitForEvent('download');
      await page.locator('a[download][href="CHANGELOG.md"]').click();
      assert.equal(Buffer.compare(await readFile(await (await getNotes).path()),await readFile(join(release,'changelog/CHANGELOG.md'))),0);
      await page.locator('a.screening').click();
      await page.waitForURL(changelog+'#one-horsepower');
      assert.equal(await page.locator('video source').first().getAttribute('src'),'stream/movie.m3u8');
      await page.locator('video').evaluate(async v=>{v.muted=true;await v.play();v.textTracks[0].mode='showing'});
      await page.waitForFunction(()=>{
        const v=document.querySelector('video');
        return v.currentTime>0&&v.textTracks[0].cues?.length;
      });
      await page.locator('video').evaluate(v=>v.pause());
      assert.equal(Math.round(await page.locator('video').evaluate(v=>v.duration)),36);
      await page.goto(start);
      await page.getByRole('link',{name:/Open worksheet/}).click();
      await page.waitForFunction(()=>window.khartoumReady);
      assert.equal(page.url(),url);
      assert.deepEqual(errors,[]);
      await page.close();
      console.log('Checked production worksheet, player, captions, charts, changelog, agent previews and downloads at',width,'px.');
    }
  });
}finally{
  await browser.close();
}

// Render exactly the published notes, fonts and poster. The public URL makes
// relative links work when the PDF is downloaded. No request can leave Chromium.
'use strict';
const path=require('node:path');
const fs=require('node:fs');
const assert=require('node:assert/strict');
const fromWeb=require('node:module').createRequire(path.resolve(__dirname,'../../khartoum/web/package.json'));
const {chromium}=fromWeb('playwright-core');
const origin='https://khartoum.jcgarzar.workers.dev';
// Give the print view its own path. Otherwise Chromium turns the film link
// into a jump to an internal heading, even in an offline copy.
const view='/changelog/print.html';
const files=new Map([
  [view,['changelog/index.html','text/html; charset=utf-8']],
  ['/changelog/horse.jpg',['changelog/horse.jpg','image/jpeg']],
  ['/benchmarks/mark.svg',['benchmarks/mark.svg','image/svg+xml']],
  ...['anton','openmono-regular-latin'].map(font=>{
    const file='benchmarks/'+font+'.woff2';
    return ['/'+file,[file,'font/woff2']];
  })
]);

async function print(dist){
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const page=await browser.newPage({serviceWorkers:'block'});
    await page.emulateMedia({media:'print'});
    await page.route('**/*',route=>{
      const url=new URL(route.request().url());
      const pair=url.origin===origin&&files.get(url.pathname);
      if(!pair)return route.abort();
      const [name,contentType]=pair;
      return route.fulfill({body:fs.readFileSync(path.join(dist,name)),contentType});
    });
    await page.goto(origin+view);
    await page.evaluate(async()=>{
      await document.fonts.ready;
      await document.querySelector('.still img').decode();
      if([...document.fonts].some(font=>font.status!=='loaded'))throw Error('Missing print fonts');
      if(document.querySelector('#updates').scrollWidth>document.body.clientWidth)throw Error('Notes overflow');
    });
    const pdf=await page.pdf({format:'A4',preferCSSPageSize:true,printBackground:true,tagged:true,outline:true});
    assert(pdf.subarray(0,5).equals(Buffer.from('%PDF-')));
    return pdf;
  }finally{await browser.close()}
}
if(require.main===module)print(process.argv[2]).then(pdf=>process.stdout.write(pdf))
  .catch(error=>{console.error(error);process.exitCode=1});

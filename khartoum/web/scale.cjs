const {chromium}=require('playwright-core');
const assert=require('node:assert/strict'),path=require('node:path'),{pathToFileURL}=require('node:url');
(async()=>{
 const browser=await chromium.launch({executablePath:process.env.CHROME});
 try{
 const p=await browser.newPage({viewport:{width:1280,height:850}});
 const errors=[];p.on('pageerror',e=>{errors.push(e.message);console.log(e.message)});p.setDefaultTimeout(15000);
 const run=fn=>p.evaluate(fn);
 await p.goto(pathToFileURL(path.resolve(__dirname,'../Khartoum.html')).href);
 if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-start.png'});
 await run(()=>loadBook({name:'Sparse',index:0,sheets:[sheet('Sheet1',[['4']])]}));
 await p.fill('#address','XFD1048576');await p.keyboard.press('Enter');
 await p.waitForFunction(()=>document.getElementById('cell-XFD1048576')?.classList.contains('focus'));
 const pos=await p.locator('#cell-XFD1048576').boundingBox();
 console.log('Final cell',pos);
 assert(pos.x>0&&pos.x+pos.width<=1281&&pos.y>0&&pos.y+pos.height<850);
 await p.keyboard.type('=A1*25');await p.keyboard.press('Enter');
 assert.equal(await run(()=>valueAt(16383,1048575)),'100');
 assert.equal(await run(()=>document.querySelectorAll('#grid td').length<1500),true);
 assert.equal(await run(()=>serializeBook().length<1500),true);
 if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-far.png'});
 await p.reload();
 await run(()=>goTo('XFD1048576'));
 assert.equal(await p.textContent('#cell-XFD1048576'),'100');
 await run(()=>{goTo('A1');writeCells(()=>set(0,0,'5'));goTo('XFD1048576')});
 assert.equal(await p.textContent('#cell-XFD1048576'),'125');
 await p.click('#undo');
 assert.equal(await run(()=>raw(0,0)),'4');
 await p.click('#redo');
 assert.equal(await run(()=>valueAt(maxCols-1,maxRows-1)),'125');
 await run(()=>{select(0,0);change(()=>{current().freeze=true;current().freezeCols=1;current().widths={0:110,1:170};current().heights={0:60};});});
 await run(()=>goTo('BK25000'));
 await p.waitForFunction(()=>cell(62,24999)?.classList.contains('focus'));
 const visible=await run(()=>[...gridState.columns,...gridState.lines].length);
 assert(visible<100);
 const origin=await p.locator('#cell-A1').boundingBox();assert.equal(origin.width,110);assert.equal(origin.height,60);
 await run(()=>{scale(150);goTo('XFD1048576')});
 await p.waitForFunction(()=>cell(16383,1048575)?.classList.contains('focus'));
 assert.equal(await run(()=>valueAt(16383,1048575)),'125');
 await run(()=>{scale(100);goTo('A1');writeCells(()=>{set(1,1,'=SEQUENCE(4096,2)')});goTo('C4097')});
 assert.equal(await p.textContent('#cell-C4097'),'8192');
 assert.deepEqual(errors,[]);console.log('Sparse sheet, frozen panes, zoom, spill and history tests passed.');
 }finally{await browser.close()}
})()

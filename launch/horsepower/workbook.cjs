// Build the picture's motion data using the same Wasm engine as Khartoum.
// Run from the repository with node launch/horsepower/workbook.cjs.
'use strict';
const fs = require('node:fs');
const path = require('node:path');
const {pathToFileURL} = require('node:url');
const assert = require('node:assert/strict');
const {loadModel} = require('../../khartoum/web/model-node.cjs');
const {chromium} = require('../../khartoum/web/node_modules/playwright-core');
const ExcelJS = require('../../khartoum/web/node_modules/exceljs');
const out = path.join(__dirname, '../output/Horsepower');
const studio = path.join(__dirname, '../.cache/bloodshot');
for (const dir of [out,studio]) fs.mkdirSync(dir,{recursive:true});
const fps=30, frames=36*fps, stride=4.4, start=2.316;
const phases=[0,0.13,0.395,0.545];
const cues=[[0,2],[486,0],[551,-1],[722,8],[1001,-1]];
const paper={bg:'#fff8f0',color:'#321c20'};
const black={bg:'#261c1e',color:'#fff6ed',bold:true};
const garnet={bg:'#ab182b',color:'#ffffff',bold:true};
const red={bg:'#e4262e',color:'#ffffff',bold:true};
const source={name:'Gallop',rows:[],styles:{},widths:[140,118,142,142,142,142],heights:{},
  freezeRows:6,merges:[],charts:false};
function row(cells,base=paper,span=false){
  const index=source.rows.length;
  source.rows.push(cells.map(String));
  for(let i=0;i<6;i++)source.styles['ABCDEF'[i]+(index+1)]={...base};
  if(span)source.merges.push([2,index,5,index]);
  source.heights[index]=index===0?42:33;
}
row(['KHARTOUM','01','ONE HORSEPOWER','','',''],black,true);
source.styles.A1=garnet;
source.styles.B1={...garnet,align:'center'};
row(['Speed (m/s)',2,'Change B2. Try 0 to stop, −1 for reverse or 8 to race.','','',''],paper,true);
source.styles.B2={...red,align:'center'};
row(['Frames / sec',fps,'Each row below is one frame of the film.','','',''],paper,true);
row(['Stride (m)',stride,'Each hoof cycles from 0 to 1. It lands at 0.','','',''],paper,true);
row(['Offset (m)',start,'Offset shifts the starting pose along the track.','','',''],paper,true);
row(['Frame','Travel (m)','Hind L','Hind R','Fore L','Fore R'],black);
for(const key of 'ABCDEF')source.styles[key+'6']={...(key<'C'?black:garnet),align:'center'};
for(let i=0;i<frames;i++){
  const r=7+i;
  source.rows.push([String(i),'=$B$5+A'+r+'*$B$2/$B$3',...phases.map(p=>'=MOD(B'+r+'/$B$4-'+p+',1)')]);
  source.styles['A'+r]={bg:'#f8ebe6',color:'#902331',align:'center',bold:true};
  for(const c of 'BCDEF') source.styles[c+r]={format:'number',decimals:3,align:'center',
    bg:c==='B'?'#fff6ee':i%2?'#fffbf8':'#f6f3f1',color:'#312229'};
}
const book={name:'One Horsepower',index:0,sheets:[source]};
const write=(name,s)=>fs.writeFileSync(path.join(out,'One-Horsepower.'+name),s);
function near(actual,expected,eps=1e-6){
  assert.ok(Number.isFinite(actual)&&Math.abs(actual-expected)<eps,actual+' != '+expected);
}
function mod(n){return n-Math.floor(n)}
function track(){
  const {BloodWorkbook,sha256}=loadModel();
  const sheet=new BloodWorkbook(['Gallop']);
  source.rows.forEach((r,y)=>r.forEach((v,x)=>{if(v)sheet.setUserInput(0,y+1,x+1,v)}));
  const read=(row,col)=>Number(sheet.getCell(0,row,col).text);
  sheet.evaluate();
  const result=[];
  let position=start, previous=start;
  for(const [idx,[frame,speed]] of cues.entries()){
    // Rebase the intercept at each edit. The new slope goes through the
    // previous take's last position, keeping all four feet continuous.
    const end=cues[idx+1]?.[0]??frames;
    const offset=Number((position-frame*speed/fps).toFixed(10));
    const edits=[[1,1,speed],[1,4,offset]].map(([x,y,value])=>{
      const prior=sheet.getCellContent(0,y+1,x+1);
      sheet.setUserInput(0,y+1,x+1,String(value));
      return [x,y,prior,String(value)];
    });
    sheet.evaluateEdits(0,edits);
    for(let i=frame;i<end;i++){
      const row=Array.from({length:6},(_,j)=>read(i+7,j+1));
      assert.equal(row[0],i);
      near(row[1],position);
      if(i>frame)near(row[1]-previous,speed/fps);
      phases.forEach((delay,j)=>{
        const p=row[2+j];
        assert.ok(p>=0&&p<=1);
        const diff=Math.abs(mod(position/stride-delay)-p);
        near(Math.min(diff,1-diff),0);
      });
      previous=row[1];
      result.push([...row,read(2,2)]);
      position+=speed/fps;
    }
    console.log('B2 =',speed,'  B5 =',offset,'  frames',frame,'to',end-1);
  }
  sheet.dispose?.();
  assert.equal(result.length,frames);
  near(result[486][2],.89);
  for(let i=487;i<551;i++)assert.deepEqual(result[i].slice(1),result[486].slice(1));
  console.log('Khartoum Wasm',sha256,'\nChecked',result.length*4,'hoof phases.');
  fs.writeFileSync(path.join(studio,'gallop.tsv'),result.map(r=>r.join('\t')).join('\n')+'\n');
  return result;
}
async function exportBook(motion){
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try {
    const page=await browser.newPage({viewport:{width:1280,height:840},offline:true,deviceScaleFactor:2});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.goto(pathToFileURL(path.join(__dirname,'../../khartoum/Khartoum.html')).href);
    await page.waitForFunction(()=>window.khartoumReady);
    await page.evaluate(data=>{loadBook(data);select(1,1)},book);
    const test=await page.evaluate(()=>{
      const values=[];
      for(const v of ['0','-1','8','2']){
        writeCells(()=>set(1,1,v));
        values.push([2,3,4,5,6].map(col=>Number(model.getCell(0,37,col).text)));
      }
      select(1,1);
      return values;
    });
    test.forEach(([x,...p],i)=>{
      near(x,start+[0,-1,8,2][i]);
      p.forEach((v,j)=>near(v,mod(x/stride-phases[j])));
    });
    await page.evaluate(()=>document.fonts.ready);
    await page.waitForFunction(()=>document.getElementById('toast').hidden);
    await page.screenshot({path:path.join(studio,'sheet.png')});
    const files=await page.evaluate(async()=>({
      native:serializeBook(),excel:toBase64(excelBytes()),
      html:await portableFile({database:false,macros:false,queries:false}).text()
    }));
    const bytes=Buffer.from(files.excel,'base64');
    const external=new ExcelJS.Workbook();
    await external.xlsx.load(bytes);
    const s=external.getWorksheet('Gallop');
    assert.equal(s.getCell('B2').value,2);
    assert.equal(s.getCell('F1086').formula,source.rows[1085][5].substring(1));
    for(const r of [7,37,486])near(Number(s.getCell('C'+r).result),motion[r-7][2]);
    assert.deepEqual(errors,[]);
    write('khartoum',files.native+'\n');
    write('xlsx',bytes);
    fs.writeFileSync(path.join(studio,'portable.html'),files.html);
    console.log('Checked the browser edits and Excel formulas and caches.');
  } finally { await browser.close() }
}
const data=track();
if(!process.argv.includes('--track-only'))exportBook(data).catch(e=>{console.error(e);process.exitCode=1});

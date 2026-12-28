'use strict';
const fs=require('node:fs'),path=require('node:path');
const {pathToFileURL}=require('node:url');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Gatehouse pricing model, data tables and scenarios',async({p,run,browser,go,menu,click,press,assert,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Clinic',[]);
    Object.assign(s,{hideGrid:true,merges:[],widths:{0:177,1:125,2:18,3:119,...Object.fromEntries(seq(6).map(j=>[j+4,101]))},
      print:{orientation:'landscape',fit:'page',grid:false},freezeRows:2,heights:{0:48,1:30,2:30,7:32,10:34,13:12,14:31,18:12},
      tabColor:'#ba153b',notes:{B11:'Use Goal Seek to hit a target profit by adjusting B4.',
        E5:'Every result uses the price above and the attendance at left. Use Data → What-if analysis to edit the two inputs.',
        E17:'A one-input data table. Attendance varies across row 16. The fee and income are recalculated at each attendance level.'}});
    const red='#bf123a',dark='#281821',wine='#641f34',ink='#381e26',cream='#fffaf3',blush='#fbe2e9',gold='#ffdaa3',white='#ffffff';
    const title={bold:true,color:white,bg:dark,align:'left'},label={bg:cream,color:ink},input={bg:blush,color:wine,bold:true,align:'right'},
      value={bg:'#f5efeb',color:ink,align:'right'},cash={numFmt:'"$"#,##0;("$"#,##0);"-"'},price={numFmt:'"$"#,##0.00'};
    function cell(x,row,v,style,until=x){
      const y=row-1;
      if(x!==until)s.merges.push([x,y,until,y]);
      put(s,x,y,v);
      for(let j=x;j<=until;j++)s.styles[ref(j,y)]={...style};
      s.heights[y]??=29;
    }
    cell(0,1,'Gatehouse',{...title,bg:red,size:23},1);
    cell(2,1,' RIDING CLINIC     /     TICKET PRICING',{...title,size:14},7);
    cell(8,1,'WHAT-IF MODEL',{...title,align:'center',color:gold},9);
    cell(0,2,'Edit the pink cells',{...title,bg:wine},1);
    cell(2,2,' Data → What-if analysis → Scenario Manager to compare three plans.',{...title,color:gold,size:12},9);
    cell(0,3,'Event assumptions',title,1);
    for(const [row,labelText,v,format] of [[4,'Ticket price','48',price],[5,'Riders','120',{}],
      [6,'Cost per rider','12',price],[7,'Fixed costs','3000',cash]]){
      cell(0,row,labelText,label);cell(1,row,v,{...input,...format});
    }
    cell(0,8,'At this price',title,1);
    for(const [row,caption,v,format] of [[9,'Ticket sales','=B4*B5',cash],[10,'Total cost','=B5*B6+B7',cash],
      [11,'Net income','=B9-B10',cash],[12,'Net margin','=IFERROR(B11/B9,0)',{numFmt:'0.0%'}],
      [13,'Break-even riders','=IF(B4>B6,ROUNDUP(B7/(B4-B6),0),"No break-even")',{}]]){
      const hero={...title,bg:red,size:15};
      cell(0,row,caption,row===11?hero:label);
      cell(1,row,v,{...(row===11?hero:value),...format,align:'right'});
    }
    cell(3,3,'Net income    /    Riders ↓     Ticket price →',{...title,bg:wine},9);
    const head={...title,align:'center'};
    cell(3,4,'=(B4-B6)*B5-B7',{...head,...cash,bg:red});
    const grid={range:[3,3,9,10],row:'B4',column:'B5'};
    const demand={range:[3,15,9,17],row:'B5',column:''};
    s.whatIf=[grid,demand];
    for(let x=4;x<=9;x++)cell(x,4,String(x*8),{...head,...cash});
    for(let r=5;r<=11;r++){
      cell(3,r,String((r-2)*20),head);
      for(let x=4;x<=9;x++)cell(x,r,x===4&&r===5?whatIfFormula(grid):'',{...value,...cash,bold:true,align:'center'});
    }
    s.rules=[
      {range:[4,4,9,10],rule:{type:'ColorScale',thresholds:[{cfvo:'Min',color:'#fb8999'},{cfvo:{Num:0},color:'#fff8e7'},{cfvo:'Max',color:'#71cbb0'}]}},
      {range:[4,4,9,10],rule:{type:'Formula',formula:'AND($D5=$B$5,E$4=$B$4)',format:{fill:{color:red},font:{b:true,color:white}}}}
    ];
    cell(3,12,'Loss',{...head,bg:'#fb8999',color:ink});
    cell(4,12,'Break-even',{...head,bg:'#fff8e7',color:ink,size:12},5);
    cell(6,12,'Profit',{...head,bg:'#71cbb0',color:ink},7);
    cell(8,12,'Selected pair',{...head,bg:red},9);
    cell(3,13,'Each cell uses its own price and headcount. Fixed and per-rider costs stay the same.',{...label,size:12},9);
    cell(0,15,'Income target',title,1);
    for(const [r,name,v] of [[16,'Goal','2400'],[17,'Required fee','=IFERROR((B16+B7)/B5+B6,0)'],[18,'Change per ticket','=B17-B4']]){
      cell(0,r,name,r===17?{...title,bg:wine}:label);
      cell(1,r,v,{...(r===16?input:r===17?{...title,bg:wine}:value),...(r===16?cash:price),align:'right'});
    }
    cell(3,15,'How much to charge    /    Riders →',{...title,bg:wine},9);
    cell(3,16,'Riders',head);
    cell(3,17,'=IFERROR(($B$16+$B$7)/$B$5+$B$6,0)',{...head,numFmt:'"Fee needed"'});
    cell(3,18,'=($B$4-$B$6)*$B$5-$B$7',{...head,numFmt:'"Net today"'});
    for(let x=4;x<=9;x++){
      cell(x,16,String((x-2)*30),head);
      cell(x,17,x===4?whatIfFormula(demand):'',{...value,...price,align:'center',bold:true,bg:cream});
      cell(x,18,'',{...value,...cash,align:'center'});
    }
    cell(0,20,'Try Goal Seek',{...title,bg:red},1);
    cell(2,20,' Select B11. In Data → What-if analysis, set it to 2400 by changing B4.',{...title,color:gold,size:12},9);
    for(const row of [3,4,5,6,7,8,9,10,11,12,13,15,16,17,18])cell(2,row,'',{bg:cream});
    for(const r of [14,19])cell(0,r,'',{bg:cream},9);
    s.scenarios=[['Quiet morning','Smaller group, higher supply cost.',56,80,14,3000],
      ['Regular clinic','Standard price and staffing.',48,120,12,3000],
      ['Full weekend','A group rate with additional instructors.',40,180,10,3300]]
      .map(([name,comment,...values])=>({name,comment,inputs:values.map((v,k)=>({address:'B'+(4+k),value:String(v)}))}));
    s.scenarioResults=['B11','B12','B13','B17'];s.scenarioIndex=1;s.scenarioShown=1;
    loadBook({name:'Gatehouse',index:0,sheets:[s]});
  });
  const read=()=>run(()=>{
    const num=address=>numberAt(...position(address)),s=current();
    const errors=[...model.results[book.index].cells.values()].filter(v=>v.type===16).map(v=>v.text);
    return {errors,tables:s.whatIf.length,plans:s.scenarios.length,base:['B11','B13','B17','E5','J11','G8','G17','G18'].map(num),
      projection:s.scenarios.map(item=>+scenarioTrial(item).getCell(book.index,11,2).text)};
  });
  const base={errors:[],tables:2,plans:3,base:[1320,84,57,-1800,7800,1320,57,1320],projection:[360,1320,2100]};
  assert.deepEqual(await read(),base);
  const source=await run(()=>serializeBook());
  const shot=async id=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-gatehouse'+id+'.png'})};
  await run(()=>{select(1,10);$('toast').hidden=true});
  await shot('');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.equal(xml.match(/t="dataTable"/g).length,2);
  assert.equal(xml.match(/<scenario /g).length,3);
  await openFile('Gatehouse reopen.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Gatehouse reopen');
  assert.deepEqual(await read(),base);await shot('-reopened');
  await go('B11');await menu('Data','What-if analysis…');await p.getByRole('button',{name:'Goal Seek',exact:true}).click();
  await p.getByLabel('To value',{exact:true}).fill('2400');
  await p.getByLabel('By changing cell',{exact:true}).fill('B4');
  await click('Solve');await shot('-seek');await click('Apply result');
  assert.deepEqual(await run(()=>[numberAt(1,3),numberAt(1,10)]),[57,2400]);
  await press('Control+z');assert.deepEqual(await read(),base);
  if(process.argv.includes('--write')){
    const dir=path.resolve(__dirname,'../examples'),file=path.resolve(__dirname,'../../release/Khartoum-Gatehouse.html');
    for(const d of [dir,path.dirname(file)])fs.mkdirSync(d,{recursive:true});
    fs.writeFileSync(path.join(dir,'Gatehouse.khartoum'),source+'\n');
    fs.writeFileSync(path.join(dir,'Gatehouse.xlsx'),bytes);
    const encoded=await run(async source=>{
      loadBook(JSON.parse(source));return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    },source);
    fs.writeFileSync(file,Buffer.from(encoded,'base64'));
    const mobile=await browser.newPage({offline:true,viewport:{width:390,height:844}});
    const problems=[];
    mobile.on('pageerror',e=>problems.push(e.message));
    mobile.on('request',req=>{if(/^https?:/i.test(req.url()))problems.push('Unexpected network request')});
    await mobile.goto(pathToFileURL(file).href,{timeout:60000});
    await mobile.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    if(process.env.SHOTS)await mobile.screenshot({path:'/tmp/kh-gatehouse-mobile.png'});
    assert.equal(await mobile.evaluate(()=>numberAt(1,10)),1320);
    await mobile.evaluate(()=>scenarioManager());
    if(process.env.SHOTS)await mobile.screenshot({path:'/tmp/kh-gatehouse-phone.png'});
    assert(await mobile.locator('dialog[open]').evaluate(el=>el.scrollWidth<=el.clientWidth&&el.getBoundingClientRect().right<=innerWidth));
    assert.deepEqual(problems,[]);await mobile.close();
  }
});

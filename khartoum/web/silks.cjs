'use strict';
const fs=require('node:fs'),path=require('node:path');
const {pathToFileURL}=require('node:url');
require('./harness.cjs')('Silks scorecard, thresholds, trends and validation',async({p,browser,run,go,click,press,assert,exportFile,openFile})=>{
  // Synthetic scores. Keep the event blocks and eight scores per horse
  // editable so the whole example travels in an ordinary .xlsx file.
  const events=['Arena','Field','Trail'];
  const horses=['Rook','Pomegranate','Sirocco','Moonrise','Cardinal','Orchid','Lark','Marzipan','Sonora','Tiramisu'];
  const runs=[
    [67,74,76,72,81,78,83,85],[94,90,82,81,77,78,72,68],[72,81,75,81,89,87,96,93],[87,84,80,76,74,68,72,76],[63,62,64,76,74,73,79,82],
    [89,85,91,92,94,91,86,88],[68,66,70,76,81,82,78,79],[78,84,88,80,87,90,92,90],[82,73,77,75,78,79,83,80],[77,78,72,64,66,69,74,71],
    [78,75,72,73,81,77,78,73],[80,83,78,74,80,83,92,97],[90,85,86,84,88,82,76,83],[70,78,84,87,89,83,82,79],[84,80,78,78,83,87,89,85],
    [75,77,75,80,78,77,81,76],[68,71,77,78,82,88,90,91],[80,86,92,91,88,85,78,70],[92,84,83,78,75,72,68,64],[68,75,78,83,87,79,78,72],
    [66,72,75,71,76,82,85,91],[72,75,72,78,83,78,77,73],[79,78,77,74,70,69,72,72],[72,68,64,67,73,79,88,94],[80,78,76,75,74,74,77,75],
    [84,87,90,89,87,84,82,86],[76,71,72,74,68,69,76,74],[81,75,83,87,81,85,85,81],[73,72,79,78,75,73,68,62],[68,69,72,82,86,92,89,87]
  ];
  await run(({runs,events,horses})=>{
    const s=sheet('Form',[]),data=sheet('Sessions',[]);
    const ruby='#be1138',wine='#601c34',ink='#291820',white='#ffffff',linen='#fffaf3',pale='#f7eee9';
    const head={color:white,bg:ink,align:'left',bold:true},center={...head,align:'center'};
    const caption={...head,size:12,color:'#efbdcc',bg:wine},input={bg:'#fee0e4',color:'#8b1237',bold:true,size:17,align:'left'};
    for(const tab of [s,data])Object.assign(tab,{hideGrid:true,merges:[],heights:{0:47,1:27},tabColor:tab===s?ruby:wine,
      print:{orientation:'landscape',fit:'page',grid:false}});
    Object.assign(s,{widths:{0:157,1:170,2:107,3:91,4:190,5:118,6:105,7:150},freezeRows:5,
      hiddenCols:seq(8).map(k=>8+k),notes:{A3:'Pick one event to change all ten histories.',B3:'Enter a whole number from 60 through 100.',
        C5:'Green meets the target. Amber is up to five points below. Red is further behind.',H5:'Week 8 minus week 1.'}});
    Object.assign(s.heights,{2:44,3:9,4:31,15:9,16:31,17:32});
    Object.assign(data,{widths:{0:168,1:126,...Object.fromEntries(seq(8).map(k=>[k+2,91]))},freezeRows:3});
    function stamp(tab,x,row,text,st,until=x){
      const y=row-1;
      if(until>x)tab.merges.push([x,y,until,y]);
      if(text!=='')put(tab,x,y,String(text));
      for(let j=x;j<=until;j++)tab.styles[ref(j,y)]={...st};
      tab.heights[y]??=32;
    }
    const cell=(...args)=>stamp(s,...args),history=(...args)=>stamp(data,...args);
    history(0,1,'Silks',{...head,bg:ruby,size:24});
    history(1,1,' SESSIONS    /    WEEKLY SCORES',{...head,size:16},6);
    history(7,1,'30 RUNS   ·   8 WEEKS',{...center,bg:wine},9);
    history(0,2,'Edit any weekly score. The Form sheet reads the selected event and recalculates every horse.',{...head,bg:wine,color:'#ffdfb3'},9);
    ['Horse','Event',...seq(8).map(k=>'Week '+(k+1))].forEach((label,j)=>history(j,3,label,j<2?head:center));
    for(const [k,row] of runs.entries()){
      const event=Math.floor(k/horses.length),i=k%horses.length;
      const style={bg:i%2?pale:linen,color:ink};
      history(0,k+4,horses[i],{...style,bold:true});
      history(1,k+4,events[event],{bg:[ruby,wine,'#16544d'][event],color:white,bold:true});
      row.forEach((n,j)=>history(j+2,k+4,n,{...style,align:'center'}));
    }
    data.validations=[{kind:'custom',range:[2,3,9,32],allowBlank:false,predicate:'AND(ISNUMBER(C4),C4=INT(C4),C4>=0,C4<=100)',
      errorTitle:'Weekly score',message:'Use a whole number between 0 and 100.'}];
    cell(0,1,'Silks',{...head,bg:ruby,size:24});
    cell(1,1,'  STABLE FORM    /    WEEK 08',{...head,size:16},4);
    cell(5,1,'10 HORSES    ·    3 EVENTS',{...center,bg:wine},7);
    for(const [x,title,end] of [[0,'EVENT',0],[1,'TARGET',1],[2,'TOP SCORE',3],[4,'AT TARGET',5],[6,'MOST IMPROVED',7]])
      cell(x,2,title,{...caption,bg:x<2?ruby:wine},end);
    cell(0,3,'Arena',input);cell(1,3,80,{...input,align:'center'});
    const kpi={...head,size:16,color:'#ffd9a3'};
    cell(2,3,'=INDEX(A6:A15,MATCH(MAX(C6:C15),C6:C15,0))&"  "&MAX(C6:C15)',kpi,3);
    cell(4,3,'=COUNTIF(C6:C15,">="&B3)&" of "&ROWS(A6:A15)&" horses"',{...kpi,color:'#8be6c0'},5);
    cell(6,3,'=INDEX(A6:A15,MATCH(MAX(H6:H15),H6:H15,0))&"  "&TEXT(MAX(H6:H15),"+0;-0;0")',kpi,7);
    for(const gap of [4,16])cell(0,gap,'',{bg:linen},7);
    ['Horse','Last eight','Score','Rank','Vs. target','Average','Best','8-week Δ'].forEach((label,x)=>cell(x,5,label,x===0?head:center));
    const delta={numFmt:'+0;-0;"–"'};
    const series=[];
    for(const [j,name] of horses.entries()){
      const row=j+6;
      const source='MATCH($A$3,Sessions!$B$4:$B$33,0)+ROW()-6';
      const style={bg:j%2?pale:linen,color:ink,align:'center',size:14};
      cell(0,row,'=INDEX(Sessions!A$4:A$33,'+source+')',{...style,bold:true,align:'left'});
      cell(1,row,'',style);
      series.push({address:'B'+row,data:'Form!I'+row+':P'+row});
      cell(2,row,'=P'+row,{...style,bold:true,align:'right',size:16});
      cell(3,row,'=RANK.EQ(C'+row+',$C$6:$C$15)',{...style,numFmt:'00'});
      cell(4,row,'=C'+row+'-$B$3',{...style,...delta,bold:true,align:'right'});
      cell(5,row,'=AVERAGE(I'+row+':P'+row+')',{...style,numFmt:'0.0',bold:true});
      cell(6,row,'=MAX(I'+row+':P'+row+')',style);
      cell(7,row,'=P'+row+'-I'+row,{...style,...delta,align:'right'});
      for(let k=0;k<8;k++){
        const col=String.fromCharCode(67+k);
        put(s,8+k,row-1,'=INDEX(Sessions!'+col+'$4:'+col+'$33,'+source+')');
      }
    }
    cell(0,17,'Change A3 or B3',{...head,bg:ruby},1);
    cell(2,17,' Green meets target. Amber is within five points. Red trails by more.',{...head,bg:wine},7);
    cell(0,18,'Try Sessions',{...head,bg:ink,color:'#ffdaa3'},1);
    cell(2,18,' Set J4 to 99 and watch Rook take first place in Arena.',{...head,bg:ink},7);
    s.validations=[{kind:'list',options:events,allowBlank:false,range:[0,2,0,2]},
      {kind:'whole',op:'between',first:60,second:100,range:[1,2,1,2],allowBlank:false,errorTitle:'Target score',
        message:'Choose a whole number between 60 and 100.',showPrompt:true,prompt:'Enter a target from 60 through 100.'}];
    s.sparklines=[sparkGroup({kind:'line',series,weight:1.55,displayHidden:true,minAxisType:'group',maxAxisType:'group',last:true,
      colors:{series:ruby,last:'#0d755d'}})];
    const level=(cfvo,is_strict=false)=>({cfvo,is_strict});
    s.rules=[
      {range:[2,5,2,14],rule:{type:'IconSet',family:'3Flags',thresholds:[level({Percent:0}),level({Formula:'$B$3-5'}),level({Formula:'$B$3'})]}},
      {range:[4,5,4,14],rule:{type:'DataBar',axis:'middle',min:{Num:-24},max:{Num:24},minLength:0,maxLength:93,
        positive_color:'#1dad82',negative_color:'#f34f6c',axisColor:'#a69495',show_value:true,is_gradient:false}},
      {range:[5,5,5,14],rule:{type:'ColorScale',thresholds:[{cfvo:'Min',color:'#fa9a9b'},{cfvo:{Percentile:50},color:'#ffdfa2'},{cfvo:'Max',color:'#72d7b2'}]}},
      {range:[7,5,7,14],rule:{type:'IconSet',family:'3Arrows',thresholds:[level({Percent:0}),level({Num:0}),level({Num:0},true)]}},
      {range:[0,5,0,14],also:[[3,5,3,14]],rule:{type:'Formula',formula:'$D6=1',format:{fill:{color:ruby},font:{color:white,b:true}}}}
    ];
    loadBook({name:'Silks',index:0,sheets:[s,data]});
  },{events,horses,runs});
  const source=await run(()=>serializeBook());
  const shot=async suffix=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-silks'+suffix+'.png'})};
  const state=()=>run(()=>({
    scores:seq(10).map(j=>numberAt(2,j+5)),highest:valueAt(2,2),count:valueAt(4,2),
    errors:model.results.flatMap(o=>[...o.cells.values()].filter(c=>c.type===16).map(c=>c.text)),
    plots:document.querySelectorAll('#grid .spark-drawing').length,marks:document.querySelectorAll('#grid .rule-icon').length,
    flags:seq(10).map(j=>+cell(2,j+5).querySelector('.rule-icon')?.dataset.index),
    x:current().hiddenCols
  }));
  function expected(k,target){
    const scores=runs.slice(k*10,k*10+10).map(a=>a[7]),max=Math.max(...scores);
    return {scores,highest:horses[scores.indexOf(max)]+'  '+max,count:scores.filter(v=>v>=target).length+' of 10 horses',
      errors:[],plots:10,marks:20,flags:scores.map(n=>n>=target?2:n>=target-5?1:0),x:[8,9,10,11,12,13,14,15]};
  }
  await run(()=>{select(0,2);$('toast').hidden=true});await shot('');
  assert.deepEqual(await state(),expected(0,80));
  const bytes=await exportFile('Excel workbook (.xlsx)');
  await p.click('#cell-A3 .dropdown');await click('Field');await shot('-field');
  assert.deepEqual(await state(),expected(1,80));
  await go('B3');await p.keyboard.type('90');await press('Enter');
  assert.deepEqual(await state(),expected(1,90));
  await assert.rejects(run(()=>writeCells(()=>set(1,2,'101'))),/Target score/);
  await openFile('Silks again.xlsx',bytes);await p.waitForFunction(()=>book.name==='Silks again');
  assert.deepEqual(await state(),expected(0,80));await shot('-again');
  await run(()=>switchTo(1));
  await assert.rejects(run(()=>writeCells(()=>set(9,3,'90.1'))),/Weekly score/);
  await run(()=>{writeCells(()=>set(9,3,'99'));switchTo(0)});
  assert.equal((await state()).highest,'Rook  99');
  await run(()=>writeCells(()=>set(0,2,'Trail')));assert.deepEqual(await state(),expected(2,80));
  if(process.argv.includes('--write')){
    const dir=path.resolve(__dirname,'../examples'),file=path.resolve(__dirname,'../../release/Khartoum-Silks.html');
    for(const d of [dir,path.dirname(file)])fs.mkdirSync(d,{recursive:true});
    fs.writeFileSync(path.join(dir,'Silks.khartoum'),source+'\n');
    fs.writeFileSync(path.join(dir,'Silks.xlsx'),bytes);
    const encoded=await run(async source=>{
      loadBook(JSON.parse(source));return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    },source);
    fs.writeFileSync(file,Buffer.from(encoded,'base64'));
    const mobile=await browser.newPage({offline:true,viewport:{width:390,height:844}}),problems=[];
    mobile.on('pageerror',e=>problems.push(e.message));
    mobile.on('request',req=>{if(/^https?:/i.test(req.url()))problems.push('Unexpected network request')});
    await mobile.goto(pathToFileURL(file).href,{timeout:60000});
    await mobile.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    if(process.env.SHOTS)await mobile.screenshot({path:'/tmp/kh-silks-phone.png'});
    await mobile.click('#cell-A3 .dropdown');await mobile.getByRole('button',{name:'Field',exact:true}).click();
    assert.equal(await mobile.evaluate(()=>numberAt(2,5)),73);
    assert.deepEqual(problems,[]);await mobile.close();
  }
});

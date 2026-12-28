const {readFileSync}=require('node:fs'),path=require('node:path');
const {engines}=require('./pack.cjs');
require('./harness.cjs')('Blood workbook, graph updates and browser isolation',async({p,assert,run})=>{
  const html=readFileSync(path.join(__dirname,'../Khartoum.html'),'utf8');
  assert(html.includes(engines().sheet));
  assert(!html.includes('Iron.initSync('));
  assert.deepEqual(await run(()=>[typeof Iron,typeof engine.calculate_workbook,model.constructor.name,bloodFunctions.has('SUM')]),['undefined','function','BloodWorkbook',true]);
  const nested=await run(()=>{
    const group=levels=>['(','ABS(','SUM(','IF(TRUE,','LET(x,1,'].map(head=>'='+head.repeat(levels)+'2'+')'.repeat(levels));
    loadBook({name:'Nesting',index:0,sheets:[sheet('Formulas',[group(64),group(150),['6','=A3*7']])]});
    const read=y=>seq(5).map(x=>valueAt(x,y));
    const good=read(0),deep=read(1);
    writeCells(()=>set(0,2,'8'));
    return [good,deep,valueAt(1,2),read(0)];
  });
  assert.deepEqual(nested,[Array(5).fill('2'),Array(5).fill('#DEPTH!'),'56',Array(5).fill('2')]);
  const report=await run(()=>{
    const rows=Array.from({length:1000},(_,i)=>[String(i+1),'2','=A'+(i+1)+'*B'+(i+1)]);
    rows[0].push('=SUM(C1:C1000)','=IF(A1>0,B1,A2)','=XLOOKUP(A1,A1:A1000,C1:C1000,"?")');
    loadBook({name:'Graph',index:0,sheets:[sheet('Source',rows),sheet("Jane's plan",[['=Source!D1','=Source!E1']])]});
    const compare=()=>{
      const complete=freshModel();
      for(const [i,tab] of complete.results.entries()){
        if(tab.cells.size!==model.results[i].cells.size)throw Error('Count differs');
        for(const [key,expected] of tab.cells){
          const cell=model.results[i].cells.get(key);
          if(cell.text!==expected.text||cell.type!==expected.type||cell.formatted!==expected.formatted)
            throw Error('Inconsistent result at '+i+'!'+key+' '+cell.text+' vs '+expected.text);
        }
      }
    };
    const initial=model.dependencies,unrelated=model.getCell(0,500,3);
    writeCells(()=>set(1,0,'4'));
    const partial=initial===model.dependencies&&unrelated===model.getCell(0,500,3);
    const updated=[valueAt(2,0),valueAt(3,0),model.getFormattedCellValue(1,1,1),model.getFormattedCellValue(1,1,2)];
    compare();
    writeCells(()=>set(0,0,'-1'));
    const reloaded=model.dependencies!==initial;
    compare();
    for(const [x,y,value] of [[0,1,'0'],[0,99,'17'],[1,13,'25'],[0,0,'4'],[1,0,'4.5'],[0,12,'-2']]){
      writeCells(()=>set(x,y,value));compare();
    }
    historyStep(undo,redo);compare();historyStep(redo,undo);compare();
    return {partial,updated,reloaded};
  });
  assert.deepEqual(report,{partial:true,updated:['4','1001002','1001002','4'],reloaded:true});
  // Single-cell spills can be recomputed or cached. A change in shape
  // requires a new graph before any child or downstream value is visible.
  assert.deepEqual(await run(()=>{
    loadBook({name:'One',index:0,sheets:[
      sheet('One',[['3','=SEQUENCE(A2,1,A1)','=SUM(B1#)+D1','4'],['1']])
    ]});
    const graph=model.dependencies,read=()=>[valueAt(2,0),model.dependencies===graph,model.getCellArrayStructure(0,1,2).DynamicAnchor];
    const states=[read()];
    writeCells(()=>set(3,0,'5'));states.push(read());
    writeCells(()=>set(0,0,'8'));states.push(read());
    writeCells(()=>set(0,1,'2'));states.push(read());
    historyStep(undo,redo);states.push(read());
    return states;
  }),[['7',true,[1,1]],['8',true,[1,1]],['13',true,[1,1]],['22',false,[1,2]],['13',false,[1,1]]]);
  // Whole-column reads must keep depending on blank rows beyond today's data.
  // Change the distant row, then move a computed range endpoint and undo both.
  assert.deepEqual(await run(()=>{
    loadBook({name:'Ledger',index:0,sheets:[
      sheet('Transactions',[['Hay','12'],['Fuel','7']]),
      sheet('Summary',[[
        '=SUMIFS(Transactions!B:B,Transactions!A:A,"Hay")',
        '=COUNTBLANK(Transactions!A:A)',
        '=VLOOKUP("Fuel",Transactions!A:B,2,FALSE)',
        '=SUM(Transactions!B1:INDEX(Transactions!B1:B100,E1))','2'
      ]])
    ]});
    const result=()=>[1,2,3,4].map(n=>model.getCell(1,1,n).text);
    const stages=[result()];
    writeCells(()=>{set(0,59,'Hay');set(1,59,'8')});
    stages.push(result());
    switchTo(1);
    writeCells(()=>set(4,0,'60'));
    stages.push(result());
    historyStep(undo,redo);
    stages.push(result());
    historyStep(undo,redo);
    stages.push(result());
    return stages;
  }),[['12','1048574','7','19'],['20','1048573','7','19'],['20','1048573','7','27'],
    ['20','1048573','7','19'],['12','1048574','7','19']]);
  const numeric=await run(()=>{
    const rows=[['Units','Rate','Revenue','Total','Multiplier','Mean','Bounds']];
    for(let i=2;i<=301;i++)rows.push([String(i-1),'2','=A'+i+'*B'+i+'*$E$2']);
    rows[1].push('=SUM(C2:C301)','1','=AVERAGE(C2:C301)','=MAX(C2:C301)-MIN(C2:C301)');
    loadBook({name:'Numeric',index:0,sheets:[sheet('Data',rows)]});
    const state=model.numeric,initial=valueAt(3,1);
    if(!state)throw Error('Expected a compiled arithmetic graph');
    writeCells(()=>set(4,1,'3'));
    const total=valueAt(3,1),last=valueAt(2,300),mean=valueAt(5,1),spread=valueAt(6,1);
    const retained=state===model.numeric;
    historyStep(undo,redo);
    const undone=valueAt(3,1);
    historyStep(redo,undo);
    const redone=valueAt(3,1);
    writeCells(()=>set(0,1,'horse'));
    const fallback=!model.numeric&&valueAt(3,1)==='#VALUE!';
    writeCells(()=>set(0,1,'1'));
    writeCells(()=>set(2,1,'=A2/0'));
    return {initial,total,last,mean,spread,retained,undone,redone,fallback,error:valueAt(3,1)};
  });
  assert.deepEqual(numeric,{initial:'90300',total:'270900',last:'1800',mean:'903',spread:'1794',
    retained:true,undone:'90300',redone:'270900',fallback:true,error:'#DIV/0!'});
  assert.deepEqual(await run(()=>{
    loadBook({name:'Blood',index:0,sheets:[sheet('One',[
      ["'Text\tcolumn\nline\x01n\0🐎",'=A1','=@BAD'],
      ['2','=SEQUENCE(A2,2)','','=C3'],
      ['=HYPERLINK("https://example.org","Docs")'],
      ['=REGEXREPLACE("KH-12","([0-9]+)","[$1]")','=TEXT(DATE(2026,2,1),"yyyy-mm-dd")'],
    ])]});
    const first=[valueAt(1,0),valueAt(3,1),valueAt(0,2),linkAt(0,2)?.target,valueAt(0,3),valueAt(1,3)];
    writeCells(()=>set(0,1,'1'));
    return [...first,valueAt(3,1),valueAt(2,2)];
  }),['Text\tcolumn\nline\x01n\0🐎','4','Docs','https://example.org','KH-[12]','2026-02-01','0','']);
  assert.deepEqual(await run(()=>{
    loadBook({name:'Original',index:0,sheets:[sheet('One',[['24'],['36']]),sheet('Two',[
      ['=One!A2','=SUM(One!A1:A2)','="One!A2"','=LOG10(100)'],
    ])],names:[{name:'Sales',scope:null,formula:'One!$A$1:$A$2'}]});
    select(0,0);shiftGrid('row',false,1);
    const shifted=[...book.sheets[1].rows[0],book.names[0].formula];
    select(0,2);shiftGrid('row',true,1);
    return [...shifted,book.sheets[1].rows[0][0],model.getFormattedCellValue(1,1,1),model.getFormattedCellValue(1,1,2)];
  }),['=One!A3','=SUM(One!A2:A3)','="One!A2"','=LOG10(100)','One!$A$2:$A$3','=#REF!','#REF!','24']);
  await run(()=>loadBook({name:'Format',index:0,sheets:[{...sheet('Data',[['7','4'],['2','3']]),rules:[
    {range:[0,0,0,1],rule:{type:'Formula',formula:'A1>B1',format:{fill:{color:'#aa5533'}}}}
  ]}]}));
  assert.equal(await p.locator('#cell-A1').evaluate(td=>td.style.backgroundColor),'rgb(170, 85, 51)');
  assert.equal(await p.locator('#cell-A2').evaluate(td=>td.style.backgroundColor),'');
});

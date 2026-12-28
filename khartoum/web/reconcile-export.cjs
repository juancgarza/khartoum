'use strict';
const fs=require('node:fs'),Excel=require('exceljs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Reconciliation reports preserve every source row and keep untrusted key values literal',
async({run,assert,press})=>{
  const setup=await run(()=>{
    const special=" '=1+1",next='<c><f>2+3</f></c> & low';
    const rows=[['Key','Amount'],["'=1+1",'10'],["'"+next,'20'],["'0005",'2.5'],["'"+special,'-8'],["'_x0001_",'5']];
    loadBook({name:'Source',index:0,sheets:[sheet('Sales',rows),sheet('Paid',[rows[0],rows[1],rows[2],rows[4],['Bonus','5']])]});
    const side=i=>({range:i?'Paid!A1:B5':'Sales!A1:B6',keys:['Key'],amount:'Amount'});
    const data=reconcileSources(agentScope(),{left:side(0),right:side(1),decimals:2});
    const prior=[serializeBook(),undo.length];
    const reports=[true,false].map(include=>toBase64(reconciliationReportBytes(data,include)));
    const after=[serializeBook(),undo.length];
    insertReconciliation(data,true);
    return {reports,prior,after,added:[current().name,book.sheets.length,undo.length,current().tables[0].range]};
  });
  assert.deepEqual(setup.after,setup.prior);
  assert.deepEqual(setup.added,['Reconciliation',3,setup.prior[1]+1,[0,4,9,10]]);
  await press('Control+z');assert.equal(await run(()=>serializeBook()),setup.prior[0]);
  for(const [i,row] of setup.reports.entries()){
    const bytes=Buffer.from(row,'base64'),copy=new Excel.Workbook();await copy.xlsx.load(bytes);
    assert.deepEqual(copy.worksheets.map(x=>x.name),['Review','Groups','Sources']);
    for(const s of copy.worksheets)s.eachRow(r=>r.eachCell(c=>assert(!c.formula)));
    const values=copy.getWorksheet('Sources').getColumn(7).values.slice(6);
    if(!i){
      assert.equal(values[0],'=1+1');assert.equal(values[2],'<c><f>2+3</f></c> & low');assert.equal(values[4],'0005');
      assert.equal(values[5]," '=1+1");
    }else assert.equal(values.length,0);
    if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Reconcile'+(i?'Private':'Full')+'.xlsx',bytes);
    assert.deepEqual(await run(source=>{
      const data=fromExcel(fromBase64(source),'Roundtrip',true);
      const s=data.sheets[2];
      return [data.sheets[1].tables[0].range,s.tables[0].range,s.rows[5][6]||'',s.rows[12][6]||''];
    },row),[[0,4,i?5:9,10],[0,4,i?5:7,13],i?'':"'=1+1",i?'':'_x0001_']);
  }
  if(!process.env.KH_LARGE_REPORT)return;
  const count=50000;
  const big=Buffer.from(await run(count=>{
    const source=prefix=>[['Ticket','Value'],...seq(count).map(j=>[prefix+j,String(j+1)])];
    loadBook({name:'Disjoint',index:0,sheets:[sheet('A',source('Left')),sheet('B',source('Right'))]});
    const side=key=>({range:key+'!A1:B'+(count+1),keys:['Ticket'],amount:'Value'});
    const data=reconcileSources(agentScope(),{left:side('A'),right:side('B'),decimals:2});
    if(data.summary.failed!==count*2)throw Error('Unexpected number of unmatched rows.');
    return toBase64(reconciliationReportBytes(data,true));
  },count),'base64');
  const files=unzipSync(big),workbook=strFromU8(files['xl/workbook.xml']);
  for(const name of ['Groups','Sources']){
    const tabs=Array.from(workbook.matchAll(/<sheet name="([^"]+)"/g),m=>m[1]);
    let rows=0,part=0;
    for(const [i,label] of tabs.entries())if(label.startsWith(name)){
      const xml=strFromU8(files['xl/worksheets/sheet'+(i+1)+'.xml']);
      const n=xml.match(/<row r="/g).length-5;
      assert(n>0);assert(xml.includes('<c r="A6"><v>'+(rows+1)+'</v>'));
      rows+=n;
      assert(xml.includes('<c r="A'+(n+5)+'"><v>'+rows+'</v>'));
      const table=strFromU8(files['xl/tables/table'+(i+1)+'.xml']);
      assert(table.includes('ref="A5:'+(name==='Groups'?'J':'H')+(n+5)+'"'));part++;
    }
    assert.equal(rows,count*2);assert.equal(part,name==='Groups'?5:4);
    console.log(name,rows,'data rows across',part,'parts');
  }
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/ReconcileLarge.xlsx',big);
},{offline:true});

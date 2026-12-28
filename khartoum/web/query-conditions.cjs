'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Order and edit a conditional column, extract a text item and refresh its Excel query',
async({p,run,menu,assert,openFile})=>{
  const network=[];p.on('request',req=>{if(/^https?:/i.test(req.url()))network.push(req.url())});
  await run(()=>{
    loadBook({name:'Priors',index:0,sheets:[
      sheet('Booking',[['Ticket','Seats','Tier'],['A-Parterre','6','Press'],['B-Stalls','7','Guest'],['C-Balcony','1','press'],['D','2','Guest']])
    ]});
    createTable([0,0,2,4],'Bookings');select(0,1);
  });
  const editor=p.locator('.transform-editor[open]'),settings=p.locator('.query-settings[open]');
  const label=(el,name)=>el.getByLabel(name,{exact:true}),btn=(el,name)=>el.getByRole('button',{name,exact:true});
  const pick=(el,name,v)=>label(el,name).selectOption(v),button=(el,name)=>btn(el,name).click();
  const branch=n=>settings.getByRole('group',{name:'Condition '+n,exact:true});
  const data=()=>editor.locator('tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].slice(1).map(c=>c.textContent)));
  const ready=async(index=0)=>{
    await p.waitForFunction(n=>{
      const dialog=document.querySelector('.transform-editor[open]');
      return dialog?.querySelector('.problem')?.textContent||
        dialog?.querySelector('.query-result[aria-busy=false]')&&dialog.querySelector('.query-stage.current-step button')?.ariaLabel.startsWith('Preview '+n+' ');
    },index);
    assert.equal(await editor.locator('.problem').innerText(),'');
  };
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'conditions-'+tag+'.png')})};
  await menu('Data','Get & Transform…');await ready();
  await pick(editor,'Add column','extract');await label(settings,'Delimiter').fill('-');
  await pick(settings,'Count from','first');await label(settings,'Item number').fill('2');await label(settings,'New column').fill('Room');
  await shot('extract');await button(settings,'Add step');await ready(1);
  assert.deepEqual((await data()).map(row=>row[3]),['Parterre','Stalls','Balcony','null']);
  await pick(editor,'Add column','if');await label(settings,'New column').fill('Class');
  await pick(branch(1),'Column','Tier');await pick(branch(1),'Compare with type','s');
  await label(branch(1),'Compare with').fill('Press');await label(branch(1),'Then').fill('Media');
  await button(settings,'Add condition');await pick(branch(2),'Column','Seats');
  await pick(branch(2),'Condition','ge');await pick(branch(2),'Compare with type','n');
  await label(branch(2),'Compare with').fill('5');await label(branch(2),'Then').fill('Group');
  await pick(settings,'Otherwise type','c');await pick(settings,'Otherwise','Room');
  await shot('cases');await button(settings,'Add step');await ready(2);
  assert.deepEqual((await data()).map(row=>row.at(-1)),['Media','Group','Balcony','null']);
  await button(editor.locator('.query-stage.current-step'),'Edit');await settings.waitFor();
  await button(settings,'Add condition');assert.equal(await settings.locator('.query-branch').count(),3);
  await button(settings,'Remove condition 3');await button(settings,'Move condition 2 up');
  assert.equal(await label(branch(1),'Column').inputValue(),'Seats');
  await button(settings,'Update step');await ready(2);
  assert.deepEqual((await data()).map(row=>row.at(-1)),['Group','Group','Balcony','null']);
  await button(editor,'Advanced M');
  const advanced=p.locator('.query-advanced[open]'),text=await label(advanced,'Power Query M expression').inputValue();
  assert.match(text,/else if/);assert.match(text,/\{1\}\?/);
  await button(advanced,'Apply steps');await ready(2);
  await pick(editor,'Load to','table');await label(editor,'Query name').fill('Classified');
  await button(editor,'Load');await editor.waitFor({state:'detached'});
  const output=await run(()=>{
    const candidates=powerQueryCandidates(),config=powerQueryExport(candidates,new Set(candidates.filter(q=>q.ready)));
    return {count:config.records.length,bytes:toBase64(excelBytes(false,new Set(),false,config))};
  });
  assert.equal(output.count,1);
  const bytes=Buffer.from(output.bytes,'base64');
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'Classified.xlsx'),bytes);
  await openFile('Classified.xlsx',bytes);await p.waitForFunction(()=>book.importKind==='xlsx');
  const changed=await run(async()=>{
    change(()=>{put(book.sheets[0],1,1,'1');put(book.sheets[0],0,4,'D-Arcade')});
    await refreshQueries(book.sheets);
    return [1,2,3,4].map(i=>model.getCell(1,i+1,5).text);
  });
  assert.deepEqual(changed,['Media','Group','Balcony','Arcade']);
  const stress=await run(async()=>{
    const input='Excel.CurrentWorkbook(){[Name="Bookings"]}[Content]';
    const runQuery=async text=>{
      const plan=compileQueryText(text);
      const first=await transformationSession().run(plan),second=await transformationSession().run(compileQueryText(writeQuery(plan)));
      return [first.cells.at(-1),JSON.stringify(first)===JSON.stringify(second)];
    };
    const chain=Array.from({length:64},(_,i)=>'if [Seats] = '+(i+10)+' then '+i+' else ').join('');
    const col=expr=>'Table.AddColumn('+input+', "Result", each '+expr+')';
    const parts='let bits=List.Reverse(Splitter.SplitTextByDelimiter("-", QuoteStyle.None)([Ticket])) in bits{0}?';
    const invalid=[col(chain+'if [Seats] = 1 then 1 else 0'),col('Text.Split([Ticket], "-"){-1}?'),
      col('EachThing(42){0}?'),col(parts.replace('bits{0}?','unknown{0}?')),col('if [Seats] = 0 then null else Web.Contents("blocked")')];
    return {max:await runQuery(col(chain+'null')),reverse:await runQuery(col(parts)),
      rejected:invalid.map(text=>{try{compileQueryText(text);return false}catch{return true}})};
  });
  assert.deepEqual(stress,{max:['',true],reverse:['sArcade',true],rejected:Array(5).fill(true)});
  assert.deepEqual(network,[]);
},{offline:true});

'use strict';
require('./harness.cjs')('Bounded file requests, distinct inputs, cancellation, stale results and partial approval',async({p,run,assert})=>{
  const network=[];p.on('request',req=>{if(/^https?:/i.test(req.url()))network.push(req.url())});
  const result=await run(async()=>{
    const rejects=async(fn,pattern=/.+/)=>{
      try{await fn()}catch(error){if(pattern.test(error.message))return;throw error}
      throw Error('Expected a rejected request · '+pattern);
    };
    const file=name=>'File.Contents("'+name+'")';
    const csv=(name,options='')=>'Csv.Document('+file(name)+(options?','+options:'')+')';
    const office=name=>'Excel.Workbook('+file('/Fixtures/Stock.xlsx')+', null, true){['+name+']}[Data]';
    const read=(text,target=book)=>{
      const section='section Section1;\n'+text.map(([name,code])=>'shared '+name+' = '+code+';').join('\n');
      const root=queryPartXML(powerQueryMashup({section,records:[]}));
      readQueryMashup(target,root,new Set());
      return pendingQueryFiles.get(target);
    };
    const unsafe=[
      csv('https://invalid.test/results.csv'),csv('file:///tmp/raw.csv'),csv('\\\\host\\data\\raw.csv'),
      csv('hidden\u202e.csv'),csv('x.csv','[Columns=0]'),csv('x.csv','[Encoding=866]'),
      csv('x.csv','[Columns=1,Columns=2]'),csv('x.csv','[ExtraValues=ExtraValues.List]'),
      csv('x.csv','[Delimiter="::"]'),csv('x.csv','[CsvStyle=CsvStyle.QuoteAlways]'),
      'Csv.Document(File.Contents("prefix" & ".csv"))','Csv.Document(Web.Contents("https://example.invalid/data"))',
      'Csv.Document(File.Contents("input.csv",[Headers="unknown"]))',office('Item="Stock",Kind="Object"'),
      office('Item="Stock",Kind="Sheet",Hidden=true'),'Excel.Workbook(File.Contents("x.xlsx"))',
      'Folder.Files("/unavailable")','Table.Combine({X0,X1})'
    ];
    const empty=()=>({name:'Original',index:0,sheets:[sheet('Output',[['A'],['1']])]});
    if(read(unsafe.map((s,i)=>['X'+i,s]),empty()))throw Error('Unsupported source survived');
    if(read(Array.from({length:33},(_,i)=>['Q'+i,csv(i+'.csv')]),empty()))throw Error('Too many files');
    await rejects(()=>compileQueryText(csv('file.csv')),/local Excel/i);
    const settings={mode:'document',format:'csv',sep:',',encoding:65001,width:2,multiline:true,extra:false};
    const parse=async(text,extra={})=>(await readQueryDocument(new File([text],'x.csv'),{...settings,...extra})).frame.cells;
    const decoded=await parse('X,"Y\nZ"\r\nP,\r\nQ\r\nR,1,2');
    const separate=await parse('A,"One\nTwo,3\n',{multiline:false});
    await rejects(()=>parse('A,B,C',{extra:true}),/More columns/);
    await rejects(()=>parse(Uint8Array.of(255)),/encoded|decod/i);
    const utf16=await parse(Uint8Array.of(0xff,0xfe,65,0,44,0,38,32),{encoding:1200});
    await rejects(()=>parse('A',{width:257}),/settings/);
    loadBook(empty());
    const pending=read([['North',csv('C:\\Users\\Secret\\sales.csv')],['South',csv('/home/Other/sales.csv')],
      ['Both','Table.Combine({North,South})']]);
    const all=new Set(['Both']),first=new Set(['North']);
    const inputs=requestedQueryInputs(pending,all).inputs;
    const replacements=new Map([[0,new File(['ID,Qty\nA,3'],'A.csv')],[1,new File(['ID,Qty\nB,2'],'B.csv')]]);
    if(JSON.stringify(pending).includes('Secret')||JSON.stringify(pending).includes('Other'))throw Error('Directory retained');
    if(serializeBook().includes('sales.csv'))throw Error('Pending name saved');
    await rejects(()=>validTransform(pending.waiting[0].plan),/source/);
    await rejects(()=>previewQueryFiles(pending,all,new Map()),/each required/);
    const stop=new AbortController();
    await rejects(()=>previewQueryFiles(pending,all,replacements,stop.signal,()=>stop.abort()),/canceled/);
    const preview=await previewQueryFiles(pending,all,replacements);
    change(()=>put(current(),1,0,'Changed'));
    await rejects(()=>connectQueryFiles(preview),/changed/);
    const step1=await previewQueryFiles(pending,first,replacements);
    const one=connectQueryFiles(step1);
    const next=pendingQueryFiles.get(book);
    const step2=await previewQueryFiles(next,all,new Map([[1,replacements.get(1)]]));
    const combined=step2.results.find(r=>r.record.name==='Both').frame.cells;
    connectQueryFiles(step2);
    if(pendingQueryFiles.has(book))throw Error('Stale requests');
    const stored=JSON.parse(serializeBook());loadBook(stored);
    const replay=await transformationSession().source({kind:'connection',name:'Both'});
    // A previously attached dependency could be renamed, replaced by SQL,
    // or removed after the initial file review. Refuse before any DB call.
    loadBook(empty());
    book.transforms=[{name:'Prior',plan:{source:{kind:'local',sql:'SELECT 1'},steps:[]}}];
    const altered={waiting:[{name:'Later',plan:{source:{kind:'connection',name:'Prior'},steps:[]}}],links:[]};
    pendingQueryFiles.set(book,altered);
    await rejects(()=>previewQueryFiles(altered,new Set(['Later']),new Map()),/required local connection/);
    // One workbook selection supplies a visible table and a named block.
    loadBook({name:'Stock',index:0,names:[{name:'Pair',formula:'Sales!$A$2:$B$2'}],
      sheets:[sheet('Sales',[['Seat','Price'],['Main','6']]),sheet('Other',[['Seat'],['Box']])]});
    createTable([0,0,1,1],'Rates');
    book.sheets[1].hidden=true;
    const original=new File([excelBytes()],'Copy.xlsx');
    loadBook(empty());
    const multi=read([['T',office('Item="Rates",Kind="Table"')],['N',office('Kind="DefinedName",Item="Pair"')],
      ['H',office('Item="Other",Kind="Sheet"')]]);
    const selected=new Map([[0,original]]);
    await rejects(()=>previewQueryFiles(multi,new Set(['H']),selected),/Missing sheet/);
    const x=await previewQueryFiles(multi,new Set(['T','N']),selected);
    return {inputs:inputs.size,one,combined,replay:replay.cells,decoded,separate,utf16,excel:x.results.map(r=>r.frame)};
  });
  assert.equal(result.inputs,2);
  assert.deepEqual(result.one,{connections:1,tables:0});
  assert.deepEqual(result.decoded,['sX','sY\nZ','sP','s','sQ','','sR','s1']);
  assert.deepEqual(result.separate,['sA','sOne','sTwo','s3']);
  assert.deepEqual(result.utf16,['sA','s…']);
  assert.deepEqual(result.combined,['sID','sQty','sA','s3','sID','sQty','sB','s2']);
  assert.deepEqual(result.replay,result.combined);
  assert.deepEqual(result.excel,[{columns:['Seat','Price'],cells:['sMain','n6']},{columns:['Column1','Column2'],cells:['sMain','n6']}]);
  const blankCheck=await run(async()=>{
    loadBook({name:'Blank',index:0,sheets:[sheet('Empty',[['Seat','Qty'],["'",'2'],['','1']])]});
    createTable([0,0,1,2],'Counts');
    const plan={source:{kind:'range',ref:'Counts[#All]'},steps:[]};
    addQueryTable(transformResult(await transformationSession().run(plan)),plan,'Report');
    const bytes=excelBytes(),wb=fromExcel(bytes,'Checked');
    const linked=queryTableLinks(wb);
    const parts=unpackWorkbook(bytes),key='xl/worksheets/sheet2.xml';
    const xml=xmlPart(parts,key);
    const cell=descendants(xml,'c').find(n=>attr(n,'r')==='A2');
    if(!cell)throw Error('Missing explicit empty text');
    cell.remove();
    savePart(parts,key,xml);
    const changed=fromExcel(Codec.zipSync(parts),'Edited');
    return [linked.length,wb.sheets[1].rows[1][0],queryTableLinks(changed).length];
  });
  assert.deepEqual(blankCheck,[1,"'",0]);
  assert.deepEqual(network,[]);
},{offline:true});

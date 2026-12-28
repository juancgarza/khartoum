'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {resolve}=require('node:path'),fs=require('node:fs');
const cli=resolve(__dirname,'../dist/khartoum.cjs'),file=resolve(__dirname,'../../examples/Matinee.xlsx');
const clients=[
  ['current',require('@modelcontextprotocol/client'),require('@modelcontextprotocol/client/stdio')],
  ['legacy',require('@modelcontextprotocol/sdk/client/index.js'),require('@modelcontextprotocol/sdk/client/stdio.js')]
];
for(const [era,{Client},{StdioClientTransport}] of clients){
  test('MCP stdio, '+era+' client, investigate then test known candidates on copies',{timeout:45000},async()=>{
    const source=resolve(__dirname,'../../examples/Intermission.xlsx'),before=fs.readFileSync(source);
    const grant='investigate,trace_issues,check_excel,check_links,preview_recovery,preview_inputs,check_cells';
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--tools',grant,'--formulas',source,'mcp']});
    const client=new Client({name:'khartoum-test',version:'1.0.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.equal(tools.length,7);assert(tools.every(t=>t.annotations.readOnlyHint&&!t.annotations.openWorldHint));
      const call=(name,args)=>client.callTool({name,arguments:args});
      const address='Statement!E5',read=async()=>(await call('investigate',{address})).structuredContent;
      const r=await read();
      assert.equal(r.lead,'input');assert.equal(r.trail[0].result.issues,13);
      assert.doesNotMatch(JSON.stringify(r),/4380|USD|=ROUND|\.xlsx/);
      const request={input:'Shows!D4',values:[17,18,19],checks:[{address,expected:4380}]};
      assert((await call('preview_recovery',{...request,apply:true})).isError);
      assert((await call('investigate',{edit:request})).isError);
      const checked=(await call('preview_recovery',request)).structuredContent;
      assert.equal(checked.proposal.edits[0].to,18);assert.equal(checked.checks.steps.length,2);
      assert.deepEqual(await read(),r);assert.deepEqual(fs.readFileSync(source),before);
    }finally{await client.close()}
  });
  test('MCP stdio, '+era+' client, inspect a spill without a move or delete capability',{timeout:45000},async()=>{
    const source=resolve(__dirname,'../../examples/Standby.xlsx'),before=fs.readFileSync(source);
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--tools','inspect_spill','--formulas','--sheet','Standby',source,'mcp']});
    const client=new Client({name:'khartoum-test',version:'1.0.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.deepEqual(tools.map(t=>t.name),['inspect_spill']);
      assert(tools[0].annotations.readOnlyHint);assert.match(client.getInstructions(),/inspect_spill/);
      const inspect=args=>client.callTool({name:'inspect_spill',arguments:args});
      const address='Standby!A7';
      const r=(await inspect({address,suggestSpace:true})).structuredContent;
      assert.equal(r.space,'Standby!F7:I12');
      assert.deepEqual(r.items.map(v=>v.kind),['value','formula','merge']);
      assert.doesNotMatch(JSON.stringify(r),/already printed|=SORT|432|Orders|proposal/i);
      for(const args of [{address,erase:true},{address,apply:true},{address,destination:'F7'},{address:'Orders!H9'}])
        assert((await inspect(args)).isError,JSON.stringify(args));
      assert.deepEqual(fs.readFileSync(source),before);
    }finally{await client.close()}
  });
  test('MCP stdio, '+era+' client, trace observed paths with an explicit formula grant',{timeout:45000},async()=>{
    const source=resolve(__dirname,'../../examples/Intermission.xlsx'),before=fs.readFileSync(source);
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--tools','trace_issues','--formulas',source,'mcp']});
    const client=new Client({name:'khartoum-test',version:'1.0.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.deepEqual(tools.map(t=>t.name),['trace_issues']);
      assert(tools[0].annotations.readOnlyHint);assert.match(client.getInstructions(),/never proof/);
      const trace=args=>client.callTool({name:'trace_issues',arguments:args});
      const summary=(await trace({})).structuredContent;
      assert.deepEqual([summary.issues,summary.starts,summary.groups,summary.shared],[13,4,2,5]);
      assert(!Object.hasOwn(summary,'inputs'));
      const hints=(await trace({includeInputs:true})).structuredContent;
      assert.deepEqual(hints.inputs,[{address:'Shows!D4',starts:4}]);
      assert.equal(hints.untrustedData,true);
      const dest=(await trace({address:'Statement!E5'})).structuredContent;
      assert.equal(dest.total,4);
      assert(dest.items.every(item=>item.path.at(-1)==='Statement!E5'&&item.path[0]===item.address));
      assert.doesNotMatch(JSON.stringify([hints,dest]),/Intermission|4380|=ROUND|formula\b|"value"/);
      for(const args of [{includeValues:true},{address:'Statement!E5',includeInputs:true},{start:'Shows!D6',requireClean:true},{formulas:true}]){
        assert((await trace(args)).isError);
      }
      assert.deepEqual((await trace({})).structuredContent,summary);
      assert.deepEqual(fs.readFileSync(source),before);
    }finally{await client.close()}
  });
  test('MCP stdio, '+era+' client, explain a change with a selected baseline',{timeout:45000},async()=>{
    const root=resolve(__dirname,'../../examples'),older=resolve(root,'Encore-Earlier.xlsx'),newer=resolve(root,'Encore.xlsx');
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--as-of','2021-03-01','--tools','compare_range,explain_change,preview_restore','--formulas','--against',older,newer,'mcp']});
    const client=new Client({name:'khartoum-test',version:'1.0.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.match(client.getInstructions(),/2021-03-01T00:00:00Z/);
      assert.deepEqual(tools.map(t=>t.name),['compare_range','explain_change','preview_restore']);
      assert(tools.every(t=>t.annotations.readOnlyHint));
      const range='Settlement!A5:E8';
      const review=await client.callTool({name:'compare_range',arguments:{range,show:'numeric'}});
      assert.equal(review.structuredContent.checked,20);
      assert.equal(review.structuredContent.changed,6);
      assert(review.structuredContent.items.some(item=>item.address==='Settlement!E5'));
      assert.doesNotMatch(JSON.stringify(review),/1080|1200|1350|Inputs|Ticket|Encore|ROUND/);
      assert((await client.callTool({name:'compare_range',arguments:{range,baseline:'before.xlsx'}})).isError);
      const address='Settlement!E5',call=params=>client.callTool({name:'explain_change',arguments:{address,...params}});
      const redacted=await call({});
      assert.equal(redacted.structuredContent.calculations,16);
      assert.deepEqual(redacted.structuredContent.savedResults,{earlier:'matched',current:'matched'});
      assert.equal(redacted.structuredContent.basis,'recalculated');
      assert.doesNotMatch(JSON.stringify(redacted),/1080|1200|1350|effect|Ticket|Encore|ROUND/);
      const full=(await call({includeValues:true,requireSaved:true})).structuredContent;
      assert.deepEqual(full.items.map(item=>item.effect),[209.5,-255.5,-74]);
      assert.equal(full.trials.length,8);assert(full.trials.every(t=>t.earlierResult===t.result));
      const restore=args=>client.callTool({name:'preview_restore',arguments:{address,...args}});
      const target=(await restore({relation:'at_least',goal:1200,requireSaved:true})).structuredContent;
      assert.equal(target.search.result,1350);assert.equal(target.inputs.length,1);
      assert.equal(target.proposal.edits[0].to,15);
      assert.equal(target.checks.steps[0].args.checks.length,4);
      assert.equal((await restore({allow:['Inputs!C7']})).structuredContent.search.status,'unreachable');
      assert((await restore({expression:'=1'})).isError);
      assert.deepEqual((await call({includeValues:true,requireSaved:true})).structuredContent,full);
      const invalid=await call({address:'Settlement!D5'});
      assert(invalid.isError);assert.doesNotMatch(JSON.stringify(invalid),/Inputs|ROUND|Encore|1200/);
    }finally{await client.close()}
  });
  test('MCP stdio, '+era+' client, separate saved-input grant and read-only comparison',{timeout:45000},async()=>{
    const input=resolve(__dirname,'../../examples/Marquee.xlsx'),before=fs.readFileSync(input);
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--sheet','Settlement','--tools','check_links,preview_links','--saved-links',input,'mcp']});
    const client=new Client({name:'khartoum-test',version:'1.0.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.deepEqual(tools.map(t=>t.name).sort(),['check_links','preview_links']);
      assert(tools.every(t=>t.annotations.readOnlyHint===true));
      const call=(name,args={})=>client.callTool({name,arguments:args});
      const a=await call('check_links');
      assert.equal(a.structuredContent.total,9);
      const report=await call('preview_links',{sheet:'Settlement'});
      assert(!report.isError,report.content[0].text);
      assert.equal(report.structuredContent.comparison.after,29);
      assert.doesNotMatch(JSON.stringify(report),/Counts|Rates|2924|Marquee|Settlement!/);
      const denied=await call('preview_links',{path:'Rates.xlsx'}).then(r=>r.isError,e=>/invalid|input|arguments/i.test(e.message));
      assert(denied);
      assert.deepEqual((await call('check_links')).structuredContent,a.structuredContent);
    }finally{await client.close()}
    assert.deepEqual(fs.readFileSync(input),before);
  });
  test('MCP stdio, '+era+' client, scoped reads and verified proposals',{timeout:45000},async t=>{
    const before=fs.readFileSync(file);
    const names=['overview','read_range','trace','goal_seek','preview_inputs','read_record','check_record','preview_record','compare_records','column_profile','summarize','check_cells','check_table','suggest_checks','audit_formulas','worksheet_links'];
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--sheet','Orders','--tools',names.join(','),'--against',resolve(__dirname,'../../examples/Matinee.khartoum'),file,'mcp']});
    const client=new Client({name:'khartoum-test',version:'1.0.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    let logs='';
    transport.stderr?.on('data',chunk=>{logs+=chunk});
    try{
      await client.connect(transport);
      t.diagnostic('Server '+client.getServerVersion().name+' · protocol '+(client.getNegotiatedProtocolVersion?.()||'legacy'));
      if(era==='current')assert.equal(client.getNegotiatedProtocolVersion(),'2026-07-28');
      assert.equal(client.getServerVersion().name,'khartoum');
      assert.match(client.getInstructions(),/untrusted data/);
      const {tools}=await client.listTools();
      assert.deepEqual(tools.map(t=>t.name).sort(),[...names].sort());
      for(const item of tools){
        assert.equal(item.annotations?.readOnlyHint,true);
        assert.equal(item.inputSchema.type,'object');
        assert.equal(item.inputSchema.additionalProperties,false);
      }
      const call=(name,args={})=>client.callTool({name,arguments:args});
      const ok=async(name,args)=>{
        const response=await call(name,args);
        assert(!response.isError,response.content?.[0]?.text);
        assert.deepEqual(response.structuredContent,JSON.parse(response.content[0].text));
        assert.equal(response.structuredContent.untrustedData,true);
        return response.structuredContent;
      };
      const refused=async(name,args)=>{
        let result;
        try{result=await call(name,args)}
        catch(error){assert.match(error.message,/not found|invalid|unknown|unavailable|disabled|input|arguments/i);return}
        assert.equal(result.isError,true);
      };
      assert.deepEqual((await ok('overview')).items.map(s=>s.sheet),['Orders']);
      assert.equal((await ok('column_profile',{table:'BoxOffice'})).columns[4].total,2358);
      const totals=await ok('summarize',{table:'BoxOffice',field:'Gross',by:'Section'});
      assert.equal(totals.total,2358);
      assert.deepEqual(totals.items.map(g=>[g.label,g.value,g.rows]),[['Stalls',1050,7],['Circle',912,9],['Gallery',396,6]]);
      const q=await ok('summarize',{table:'BoxOffice',question:'Gross by Section'});
      assert.deepEqual(q.items,totals.items);assert.equal(q.calculation.by,'Section');
      const links=await ok('worksheet_links');
      assert.equal(links.sheets,1);assert.equal(links.total,0);assert(!JSON.stringify(links).includes('Matinee'));
      await refused('worksheet_links',{sheet:'Matinee'});
      const hypotheses=await ok('suggest_checks',{table:'BoxOffice'});
      assert.deepEqual(hypotheses.items.map(i=>[i.condition.rule,i.matched]),[['formula',22],['product',22]]);
      const confirmation=await ok('check_table',{table:'BoxOffice',rules:hypotheses.items.map(i=>i.condition)});
      assert.equal(confirmation.passed,2);
      await refused('suggest_checks',{table:'OpeningWeek'});
      const rowCheck=await ok('check_table',{table:'BoxOffice',rules:[
        {field:'Gross',rule:'product',left:'Seats',right:'Price'},{field:'Receipt',rule:'unique'}
      ]});
      assert.deepEqual([rowCheck.rows,rowCheck.passed,rowCheck.failed],[22,2,0]);
      await refused('check_table',{table:'BoxOffice',rules:[{field:'Gross',rule:'sum'}]});
      await refused('check_table',{table:'OpeningWeek',rules:[{field:'Gross',rule:'formula'}]});
      const version={table:'BoxOffice',keys:['Receipt'],fields:['Gross','Seats']};
      const pair={before:version,after:version,attached:true};
      const delta=await ok('compare_records',pair);
      assert.equal(delta.passed,22);assert(delta.attached);assert.equal(delta.failed,0);
      assert.doesNotMatch(JSON.stringify(delta),/VS-1002|Matinee\.khartoum/);
      await refused('compare_records',{...pair,formulas:true});
      await refused('compare_records',{...pair,filename:'Matinee.khartoum'});
      const scan=await ok('audit_formulas',{range:'Orders!E2:E23'});
      assert.equal(scan.formulas,22);assert.equal(scan.matchingPairs,21);
      assert.equal(scan.total,0);assert(scan.ok);
      const check=await ok('check_cells',{checks:[{address:'Orders!C3',expected:2},{address:'Orders!E3',expected:49},
        {address:'Orders!D3',rule:'minimum',expected:24},{address:'Orders!Z1',expected:null}]});
      assert.equal(check.ok,false);assert.equal(check.failed,1);assert.equal(check.passed,3);
      assert.equal(check.items[1].actual.value,48);
      const order=async()=> (await ok('read_range',{range:'Orders!C3:E3'})).cells;
      assert.deepEqual((await order()).map(x=>x.value),[2,24,48]);
      const input='Orders!C3',output='Orders!E3';
      assert.equal((await ok('trace',{address:output})).items.length,2);
      const answer=await ok('goal_seek',{input,output,goal:120});
      assert.deepEqual(answer.proposal.edits,[{address:input,from:2,to:5}]);
      const proposed=await ok('preview_inputs',{edits:[{address:input,value:5}],watch:[output]});
      assert.deepEqual(answer.proposal,proposed.proposal);
      const record={table:'BoxOffice',keys:[{field:'Receipt',equals:'VS-1002'}]};
      const sale=await ok('read_record',{...record,fields:['Gross']});
      assert.equal(sale.cells[0].value,48);assert.equal(sale.cells[0].source,undefined);
      const checks=await ok('check_record',{...record,checks:[{field:'Seats',expected:2}]});
      assert(checks.ok);assert.equal(checks.items[0].address,'Orders!C3');
      const receipt=await ok('preview_record',{...record,input:'Seats',goal:120,output:'Gross'});
      assert.equal(receipt.proposal.format,'khartoum.record/v1');assert.deepEqual(receipt.proposal.edits,answer.proposal.edits);
      await refused('read_record',{...record,fields:['Gross'],visibleOnly:true});
      await refused('preview_record',{...record,input:'Seats',value:'=WEBSERVICE("file")',watch:['Gross']});
      for(const [name,args] of [
        ['summarize',{table:'BoxOffice',field:'Gross',question:'Seats by Section'}],
        ['summarize',{table:'GroupSize',aggregate:'rows'}],
        ['summarize',{range:'Matinee!C3:D4',aggregate:'rows'}],
        ['summarize',{table:'BoxOffice',field:'Gross',where:{field:'Price',equals:30,write:true}}],
        ['read_range',{range:'Matinee!B5'}],['column_profile',{table:'GroupSize'}],
        ['read_range',{range:'Orders!A1',formulas:true}],['find_cells',{text:'Circle'}],
        ['preview_inputs',{edits:[{address:input,value:13}],watch:[output]}],
        ['preview_inputs',{edits:[{address:input,value:'=1+2'}],watch:[output]}],
        ['preview_inputs',{edits:[{address:input,value:4}],watch:['Matinee!E5']}],
        ['check_cells',{checks:[{address:'Matinee!C5',expected:95}]}],
        ['audit_formulas',{range:'Matinee!A1:G12'}],
        ['audit_formulas',{range:'Orders!C1:C50001'}],
        ['check_cells',{checks:[{address:'Orders!E3',expected:48,tolerance:-1}]}],
        ['check_cells',{checks:[{address:'Orders!E3',expected:'48',tolerance:1}]}],
        ['capture_checks',{range:'Orders!E3'}],
        ['overview',{file:'Another.xlsx'}],['apply',{}],['save',{}],['refresh',{}]
      ])await refused(name,args);
      assert.deepEqual((await order()).map(x=>x.value),[2,24,48]);
    }finally{await client.close()}
    assert.equal(logs,'');
    assert.deepEqual(fs.readFileSync(file),before);
  });
}

for(const [era,{Client},{StdioClientTransport}] of clients){
  test('MCP stdio, '+era+' client, workbook-derived formula proposals',{timeout:45000},async()=>{
    const source=resolve(__dirname,'../../examples/Continuity.xlsx');
    const original=fs.readFileSync(source),plan=require('../../examples/Continuity.khplan.json');
    const names=['audit_formulas','preview_repairs','reconcile_tables'];
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--sheet','Shows','--formulas','--tools',names.join(','),source,'mcp']});
    const client=new Client({name:'khartoum-repair-test',version:'1.0.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    const call=(name,args)=>client.callTool({name,arguments:args});
    const data=async(name,args)=>{
      const result=await call(name,args);
      assert(!result.isError,result.content?.[0]?.text);
      assert.deepEqual(result.structuredContent,JSON.parse(result.content[0].text));
      assert(result.structuredContent.untrustedData);
      return result.structuredContent;
    };
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.deepEqual(tools.map(t=>t.name).sort(),names);
      assert(tools.every(t=>t.annotations?.readOnlyHint));
      const ledger={range:'Shows!B8:H20',keys:['Date','Screening']};
      const match=await data('reconcile_tables',{left:{...ledger,amount:'Gross'},right:{...ledger,amount:'Register'},decimals:2});
      assert.equal(match.failed,1);assert.equal(match.items[0].address,'Shows!F11');
      assert.equal(match.items[0].right.address,'Shows!H11');
      assert(!JSON.stringify(match).includes('360'));
      const range=plan.range;
      const scan=await data('audit_formulas',{range});
      assert.equal(scan.ok,false);
      assert.deepEqual(scan.items.map(r=>r.suggested),plan.edits.map(e=>e.to));
      const args={range,addresses:scan.items.map(e=>e.address),watch:plan.watch.map(e=>e.address)};
      const preview=await data('preview_repairs',args);
      assert.deepEqual(preview.proposal,plan);assert.equal(preview.newErrors,0);
      for(const extra of [{addresses:['Shows!A1']},{formulas:['=1+2']},{watch:['Vault!A1']}]){
        const failed=await call('preview_repairs',{...args,...extra}).then(r=>r.isError,
          e=>/invalid|input|arguments/i.test(e.message));
        assert.equal(failed,true);
      }
      assert.deepEqual(await data('audit_formulas',{range}),scan);
    }finally{await client.close()}
    assert.deepEqual(fs.readFileSync(source),original);
  });
}

for(const [era,{Client},{StdioClientTransport}] of clients){
  test('MCP stdio, '+era+' client, query checks never grant refresh or workbook writes',{timeout:45000},async()=>{
    const source=resolve(__dirname,'../../examples/House-Close.xlsx'),original=fs.readFileSync(source);
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--sheet','TicketInput','--sheet','Receipts','--tools','check_refresh',source,'mcp']});
    const client=new Client({name:'khartoum-query-test',version:'1.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.deepEqual(tools.map(t=>t.name),['check_refresh']);
      assert(tools[0].annotations.readOnlyHint);
      const call=table=>client.callTool({name:'check_refresh',arguments:{table}});
      const a=await call('Receipts');
      assert.equal(a.structuredContent.passed,66);assert.equal(a.structuredContent.ok,true);
      assert.equal((await call('TicketInput')).isError,true);
      assert.deepEqual((await call('Receipts')).structuredContent,a.structuredContent);
    }finally{await client.close()}
    assert.deepEqual(fs.readFileSync(source),original);
  });
}

for(const [era,{Client},{StdioClientTransport}] of clients){
  test('MCP stdio, '+era+' client, explanations and calculated columns share a read-only grant',{timeout:45000},async()=>{
    const original=fs.readFileSync(file),names=['explain_formula','preview_column','read_range'];
    const transport=new StdioClientTransport({command:process.execPath,stderr:'pipe',
      args:[cli,'--sheet','Orders','--formulas','--tools',names.join(','),file,'mcp']});
    const client=new Client({name:'khartoum-column-test',version:'1.0'},{capabilities:{}});
    if(era==='current')client.setVersionNegotiation({mode:{pin:'2026-07-28'}});
    const call=(name,args)=>client.callTool({name,arguments:args});
    try{
      await client.connect(transport);
      const {tools}=await client.listTools();
      assert.deepEqual(tools.map(t=>t.name).sort(),names);
      assert(tools.every(t=>t.annotations?.readOnlyHint));
      const why=await call('explain_formula',{address:'Orders!E3'});
      assert(!why.isError);assert.equal(why.structuredContent.items.at(-1).operator,'*');
      assert.equal(why.structuredContent.result.value,48);
      assert((await call('explain_formula',{address:'Matinee!E5'})).isError);
      const plan=require('../../examples/Matinee-Net.khplan.json');
      const r=await call('preview_column',plan.request);
      assert(!r.isError,r.content[0].text);assert.deepEqual(r.structuredContent,JSON.parse(r.content[0].text));
      assert.deepEqual(r.structuredContent.proposal,{...plan,watch:[]});
      assert((await call('preview_column',{...plan.request,watch:['Matinee!E5']})).isError);
      const injected=await call('preview_column',{...plan.request,formula:'=42'}).then(r=>r.isError,
        e=>/invalid|input|arguments/i.test(e.message));
      assert(injected);
      const saved=await call('read_range',{range:'Orders!G2:G4'});
      assert(saved.structuredContent.cells.every(c=>c.type==='blank'));
    }finally{await client.close()}
    assert.deepEqual(fs.readFileSync(file),original);
  });
}

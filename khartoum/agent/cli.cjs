'use strict';
const {parseArgs}=require('node:util');
const {isMainThread,workerData,parentPort}=require('node:worker_threads');
const {open,check,UserError,json,readFile,saveNew,replay}=require('./api.cjs');
const {version}=require('./package.json');
function help(){
  return [
    'Khartoum '+version+' · local workbook tools',
    'node khartoum.cjs [options] FILE [COMMAND [JSON]]',
    'node khartoum.cjs [options] FILE review PROPOSAL.json RECIPE.json',
    'node khartoum.cjs [options] batch RECIPE.json FILE [FILE ...]',
    '',
    'Choose one .xlsx or .khartoum file, up to 64 MiB.',
    'Use overview (the default), tools for the schemas, mcp for stdio,',
    'run RECIPE.json to repeat observations, or ask "QUESTION" with a local model.',
    '',
    '  --as-of UTC        Recalculate at YYYY-MM-DD or YYYY-MM-DDTHH:MM:SSZ. A date alone means midnight UTC.',
    '  --against FILE     Compare records, ranges or results with an earlier file.',
    '  --sheet NAME       Limit access to a visible worksheet. May repeat.',
    '  --tools LIST       Comma-separated list of allowed commands.',
    '  --formulas         Include formula source for accessible cells.',
    '  --saved-links      Allow preview_links to test saved inputs inside the selected XLSX on a copy.',
    '  --plan-out FILE    Save an input, restore, goal seek, column or repair proposal.',
    '  --local-port N     Optional ask command only. Chat server on 127.0.0.1.',
    '  --model NAME       Model ID on the selected local server.',
    '  --steps N          Limit model tool calls to 1–12. Defaults to 6.',
    '  --recipe-out FILE  Save observations or checks for preview_restore or preview_recovery.',
    '  --require-pass     Exit 2 on a failed check. For review, score the proposal.',
    '  --verify          Repeat a recipe on a fresh copy of the same snapshot.',
    '                    Use with run, review, investigate, preview_recovery, preview_restore, batch or --recipe-out.',
    '  --details         Add issue addresses in review or batch and file names in batch.',
    '  --compact          Print single-line JSON.',
    '  --audit            Print only tool names, status and timing on stderr.',
    '',
    'node khartoum.cjs --formulas --tools inspect_spill Standby.xlsx inspect_spill Standby!A7',
    'node khartoum.cjs Matinee.xlsx question BoxOffice "What is Gross for Receipt VS-1002?"',
    'node khartoum.cjs Matinee.xlsx read_range Orders!C3:E3',
    'node khartoum.cjs Matinee.xlsx column_profile BoxOffice',
    'node khartoum.cjs --formulas Matinee.xlsx explain_formula Orders!E3',
    'node khartoum.cjs --formulas --against Encore-Earlier.xlsx Encore.xlsx question Settlement!E5 "Why did this change?"',
    'node khartoum.cjs --formulas --verify Intermission.xlsx investigate Statement!E5',
    'node khartoum.cjs --formulas --against Encore-Earlier.xlsx --verify Encore.xlsx preview_restore Settlement!E5',
    'node khartoum.cjs --require-pass Matinee.xlsx check_refresh OpeningWeek',
    'node khartoum.cjs Matinee.xlsx suggest_checks BoxOffice',
    'node khartoum.cjs Matinee.xlsx worksheet_links Matinee',
    'node khartoum.cjs --formulas Matinee.xlsx trace_issues \'{"basis":"saved"}\'',
    'node khartoum.cjs Matinee.xlsx check_excel \'{"suggestDates":true}\'',
    'node khartoum.cjs --require-pass Matinee.xlsx audit_formulas Orders!E2:E23',
    'node khartoum.cjs Matinee.xlsx summarize BoxOffice "Which Section had the highest Gross?"',
    'node khartoum.cjs Projector.xlsx sweep '+String.raw`'{"input":"Plan!G5","values":[100,150,250],"watch":["Plan!D8","Plan!F8"]}'`,
    'node khartoum.cjs --recipe-out sale.json Matinee.xlsx capture_checks Orders!C3:E3',
    'node khartoum.cjs --require-pass Matinee.xlsx run sale.json',
    'node khartoum.cjs --verify --require-pass batch sale.json Matinee.xlsx Matinee.khartoum',
    'node khartoum.cjs --require-pass Turnstile.xlsx review Turnstile.khplan.json Turnstile.khrecipe.json',
    'node khartoum.cjs --sheet Orders Matinee.xlsx mcp',
    '',
    'No workbook is saved or refreshed. Review proposal JSON in the worksheet.'
  ].join('\n');
}
function argumentsFor(command,source){
  if(source==null)return {};
  if(!source.trimStart().startsWith('{')){
    if(command==='read_range'||command==='audit_formulas')return {range:source};
    if(command==='compare_range'||command==='check_rounding')return {range:source};
    if(command==='check_refresh')return {table:source};
    if(['worksheet_links','check_links','preview_links'].includes(command))return {sheet:source};
    if(command==='trace'||command==='investigate'||command==='trace_issues'||command==='inspect_spill'||command==='explain_formula'||command==='explain_change'||command==='preview_restore')return {address:source};
    if(command==='column_profile'||command==='suggest_checks')return source.includes('!')?{range:source}:{table:source};
    if(command==='find_cells')return {text:source};
  }
  return json(source);
}
async function main(args){
  let flags,positionals;
  try{
    ({values:flags,positionals}=parseArgs({args,allowPositionals:true,options:{
      help:{type:'boolean',short:'h'},version:{type:'boolean',short:'v'},
      'as-of':{type:'string'},against:{type:'string'},sheet:{type:'string',multiple:true},tools:{type:'string'},formulas:{type:'boolean'},'saved-links':{type:'boolean'},
      verify:{type:'boolean'},details:{type:'boolean'},compact:{type:'boolean'},'require-pass':{type:'boolean'},audit:{type:'boolean'},'plan-out':{type:'string'},
      'local-port':{type:'string'},model:{type:'string'},steps:{type:'string'},'recipe-out':{type:'string'}
    }}));
  }catch{throw new UserError('Invalid command-line option. Use --help.')}
  if(flags.version){console.log(version);return}
  if(flags.help||!args.length){console.log(help());return}
  const grant={sheets:flags.sheet,tools:flags.tools?.split(',').map(t=>t.trim()),formulas:flags.formulas,savedLinks:flags['saved-links']};
  const clock=flags['as-of']===undefined?null:require('../web/agent-batch.js').clock(flags['as-of']);
  check(flags['as-of']===undefined||clock,'Use --as-of with a real UTC date from 1900 through 9999, such as 2021-03-01 or 2021-03-01T16:30:00Z.');
  const audit=flags.audit?row=>process.stderr.write(JSON.stringify(row)+'\n'):undefined;
  const print=data=>console.log(JSON.stringify(clock?{...data,asOf:clock.asOf}:data,null,flags.compact?0:2));
  const [file,command='overview',source,question]=positionals;
  if(flags.against!==undefined)check(flags.against&&(file==='batch'||['compare_records','compare_range','explain_change','preview_restore','question','tools','mcp','run','review','ask'].includes(command)),
    'Use --against FILE with compare_records, compare_range, explain_change, preview_restore, question, tools, run, review, batch, mcp or ask.');
  if(file==='batch'){
    const data=await require('./batch.cjs').runBatch(__filename,positionals.slice(1),flags,grant,audit,clock);
    if(data.totals.errors)process.exitCode=1;
    else if(flags['require-pass']&&data.totals.failed)process.exitCode=2;
    print(data);return;
  }
  check(!flags.details||command==='review','Use --details with batch or review.');
  check(file&&positionals.length<=(['summarize','review','question'].includes(command)?4:3),'Select a workbook, a command and one JSON argument. Use --help.');
  const output=flags['plan-out'],recipe=flags['recipe-out'];
  const verifiedProposal=command==='preview_restore'||command==='preview_recovery';
  if(['local-port','model','steps'].some(k=>flags[k]!==undefined))check(command==='ask',
    'Only ask can use a local model.');
  if(recipe!==undefined)check(recipe&&(verifiedProposal||!output)&&['ask','question','summarize','read_record','check_record','explain_record','check_table','check_rounding','check_refresh','check_links','reconcile_tables','compare_records','compare_range','audit_formulas','worksheet_links','check_excel','trace_issues','investigate','inspect_spill','explain_formula','explain_change','preview_restore','preview_recovery','capture_checks'].includes(command),
    'Use --recipe-out with ask, question, summarize, read_record, check_record, explain_record, check_table, check_rounding, check_refresh, check_links, reconcile_tables, compare_records, compare_range, audit_formulas, worksheet_links, check_excel, trace_issues, investigate, inspect_spill, explain_formula, explain_change or capture_checks. Only preview_restore or preview_recovery can save both outputs.');
  if(flags['require-pass'])check(['run','review','question','check_cells','check_record','check_table','check_rounding','check_refresh','check_links','reconcile_tables','compare_records','compare_range','check_excel','trace_issues','audit_formulas'].includes(command),
    'Use --require-pass with run, review, batch, question, check_cells, check_record, check_table, check_rounding, check_refresh, check_links, reconcile_tables, compare_records, compare_range, check_excel, trace_issues or audit_formulas.');
  if(output!==undefined)check(output&&['preview_inputs','preview_record','preview_restore','preview_recovery','goal_seek','preview_repairs','preview_column','ask','question'].includes(command),
    'Use --plan-out with preview_inputs, preview_record, preview_restore, preview_recovery, preview_repairs, preview_column, goal_seek, question or ask.');
  check(!flags.verify||verifiedProposal||['run','review','investigate'].includes(command)||recipe,'Use --verify with run, review, investigate, preview_recovery, preview_restore, batch or --recipe-out.');
  if(command==='preview_recovery')check(flags.formulas,'Use --formulas to test recovery candidates.');
  if(command==='investigate')check(flags.formulas,'Use --formulas to investigate.');
  if(command==='inspect_spill')check(flags.formulas,'Use --formulas to inspect a spill.');
  if(command==='trace_issues')check(flags.formulas,'Use --formulas to trace issues.');
  if(command==='preview_restore')check(flags.formulas&&flags.against,'Use --formulas and --against FILE to preview restoring inputs.');
  if(command==='compare_range')check(flags.formulas&&flags.against,'Use --formulas and --against FILE to compare a range.');
  if(command==='explain_change')check(flags.formulas&&flags.against,'Use --formulas and --against FILE to explain a change.');
  const session=open(file,grant,{audit,against:flags.against,now:clock?.now});
  function checkReference(recipe){
    if(flags.against)check(session.recipes.validate(recipe).some(s=>['compare_range','explain_change'].includes(s.tool)||s.tool==='compare_records'&&s.args.attached),
      'Use an attached comparison in this recipe or omit --against.');
  }
  let data,job,receipt;
  if(command==='mcp'){
    check(source==null,'MCP accepts one workbook and startup options only.');
    require('./mcp.cjs').serve(session,clock?.asOf);return;
  }
  if(command==='tools'){
    check(source==null,'The tools command has no arguments.');
    data={tools:session.tools()};
  }else if(command==='investigate'){
    const args=argumentsFor(command,source);
    data=session.call(command,args);
    if(flags.verify)data={...data,verification:session.verifyCall(command,args,data)};
    if(recipe)job={format:session.recipes.format,steps:[{tool:command,args}]};
  }else if(verifiedProposal){
    const args=argumentsFor(command,source);
    data=session.call(command,args);
    if(flags.verify)data={...data,verification:session.verifyCall(command,args,data)};
    if(recipe){
      check(data.checks&&data.proposal,'No changed proposal to check. No file was written.');
      job=data.checks;
    }
  }else if(command==='review'){
    check(source&&question,'Choose a proposal followed by a recipe of checks.');
    const plan=json(readFile(source,65536).toString('utf8'));
    const checks=json(readFile(question,65536).toString('utf8'));
    checkReference(checks);
    data=session.review(plan,checks,{verify:flags.verify,details:flags.details});
  }else if(command==='run'){
    check(source,'Select a JSON recipe to run.');
    job=json(readFile(source,65536).toString('utf8'));
    checkReference(job);
    data=receipt=replay(session,job);
  }else if(command==='capture_checks'){
    check(source&&recipe,'Give a sheet-qualified range and a new --recipe-out path to save expected values.');
    const step=session.recipes.capture(source);
    job={format:session.recipes.format,steps:[step]};
    data={captured:step.args.checks.length};
  }else if(command==='question'){
    check(source&&question,'Use question TABLE "QUESTION" or question SHEET!RANGE "QUESTION".');
    const step=session.planQuestion(source,question);
    if(flags.against)check(['compare_range','explain_change','preview_restore'].includes(step.tool),'Ask about a change or restoring a result, or omit --against.');
    if(flags['require-pass'])check(require('../web/agent-batch.js').isCheck(step.tool,step.args),'Ask for a check with --require-pass.');
    if(recipe){
      job={format:session.recipes.format,steps:[step]};
      session.recipes.validate(job);
    }
    const result=session.call(step.tool,step.args);
    data={...result,command:step};
    if(recipe)receipt=session.recipes.receipt([{tool:step.tool,result}]);
  }else if(command==='ask'){
    const run=await require('./ask.cjs').ask(session,source,{model:flags.model,port:flags['local-port'],steps:flags.steps});
    data=run.output;
    if(recipe){
      check(run.recipe.steps.length,'The run contained no replayable observations.');
      job=run.recipe;receipt=run.receipt;
    }
  }else if(command==='summarize'||command==='read_record'||command==='check_record'||command==='explain_record'||command==='check_table'||command==='check_rounding'||command==='check_refresh'||command==='check_links'||command==='reconcile_tables'||command==='compare_records'||command==='compare_range'||command==='audit_formulas'||command==='worksheet_links'||command==='trace_issues'||command==='inspect_spill'||command==='check_excel'||command==='explain_formula'||command==='explain_change'){
    const args=question==null?argumentsFor(command,source):
      {...(source.includes('!')?{range:source}:{table:source}),question};
    if(command==='compare_records'&&flags.against){
      check(args&&typeof args==='object'&&!Array.isArray(args)&&args.attached!==false,
        'Choose the attached comparison or omit --against.');
      args.attached=true;
    }
    if(command==='trace_issues'&&flags['require-pass']){
      check(args&&typeof args==='object'&&!Array.isArray(args)&&args.requireClean!==false,'Use --require-pass with an issue overview.');
      args.requireClean=true;
    }
    if(command==='check_excel'&&flags['require-pass']){
      check(args&&typeof args==='object'&&!Array.isArray(args)&&args.requireMatch!==false,'Use --require-pass with current Excel results.');
      args.requireMatch=true;
    }
    data=session.call(command,args);
    if(recipe){
      // Store structured fields. Replay retains the actual operation and
      // filter, even if later data would suggest a different default.
      const saved=data.calculation?{...(args.table?{table:args.table}:{range:args.range}),...data.calculation}:args;
      job={format:session.recipes.format,steps:[{tool:command,args:saved}]};
      const {calculation,...result}=data;
      receipt=session.recipes.receipt([{tool:command,result}]);
    }
  }else data=session.call(command,argumentsFor(command,source));
  if(recipe&&!verifiedProposal)session.recipes.validate(job);
  if(flags.verify&&!verifiedProposal&&!['review','investigate'].includes(command))data={...data,verification:session.verify(job,receipt)};
  if(recipe&&output){
    require('./api.cjs').savePair(output,data.proposal,recipe,job);
  }else if(recipe)saveNew(recipe,job);
  else if(output){
    check(data.proposal,'No single changed proposal was produced. No file was written.');
    saveNew(output,data.proposal);
  }
  if(flags['require-pass']){
    const results=command==='run'?data.checks:command==='review'?data.after:data;
    check(results?.checked,'No checks in this recipe. Add checks or omit --require-pass.');
    if(!results.ok)process.exitCode=2;
  }
  print(data);
}
if(!isMainThread&&workerData?.kind==='workbook')require('./batch.cjs').runWorker(workerData,parentPort);
else main(process.argv.slice(2)).catch(e=>{
  const error=e instanceof UserError?e.message:'Unable to start Khartoum.';
  process.stderr.write(JSON.stringify({error})+'\n');process.exitCode=1;
});

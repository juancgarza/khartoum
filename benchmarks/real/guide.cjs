// Render the current compatibility numbers from the release receipts. Keep the
// historical multi-engine timings in benchmarks/docs.cjs independent of these.
'use strict';
const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const file=path.resolve(__dirname,'../../khartoum/docs/compatibility.md');
const n=x=>x.toLocaleString('en-US');
const line=(...parts)=>'| '+parts.join(' | ')+' |';
const pair=(a,b)=>n(a)+' / '+n(b);
function lookupSection(report){
  const {items,rest}=require('./compatibility-data.cjs').functionIndex(report.byFunction);
  const listed=items.filter(r=>r.status!=='Unlisted');
  const scored=listed.filter(r=>r.counted>0);
  const missing=listed.filter(r=>!r.cases).length;
  const onlySkipped=listed.length-scored.length-missing;
  const other=r=>r.counted-r.pass;
  const match=scored.filter(r=>!other(r)).length;
  const byName=new Map(items.map(r=>[r.name,r]));
  const weight=byName.get('ROMAN').counted+byName.get('ARABIC').counted;
  const chosen=['XLOOKUP','VLOOKUP','SUM','FILTER','SORT','RAND','JOIN'];
  const largest=items.filter(other).sort((a,b)=>other(b)-other(a)).slice(0,6);
  const examples=[...new Set([...chosen.map(k=>byName.get(k)),...largest])];
  const base='https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/';
  const rows=[line('First function','Cases','Skipped','Matched / scored','Other','Several names'),
    '|---|---:|---:|---:|---:|---:|'];
  for(const r of [...examples,...rest]){
    const name=r.status?'['+r.name+']('+base+r.name+')':r.name;
    rows.push(line(name,n(r.cases),n(r.skip),r.counted?pair(r.pass,r.counted):'—',n(other(r)),n(r.multiple)));
  }
  return [
    '### Which functions have evidence?',
    'Each case appears once under the first name GRID lists. An agreement or difference can depend on a nested function. '+
      'The two conversions `ROMAN` and `ARABIC` account for '+n(weight)+' of the '+n(report.total.counted)+
      ' scored cases ('+(100*weight/report.total.counted).toFixed(2)+'%). That gives them substantial weight in the overall percentage.',
    'Of the '+n(listed.length)+' names in the worksheet picker, '+n(scored.length)+' have at least one scored case. '+
      n(match)+' matched every scored case and '+n(scored.length-match)+' had at least one other result. '+
      n(onlySkipped)+' names had only skipped cases and '+n(missing)+' had no cases listed first. Names include helpers and aliases.',
    'The table includes common lookups, arrays, two unscored examples and the six names with the most differences. '+
      '**Several names** counts cases where GRID listed more than one name. The last two rows count cases without a first name or without a public function name in the GRID catalogue.',
    rows.join('\n'),
    'Open a name to see its individual counts. Use **Differences** to browse gaps or **No scores** to find names without a comparison. '+
      'You can also type a name in `Lookup!B2` in the downloadable workbook.'
  ].join('\n\n');
}
function gridSection(report){
  const {total:t,oracle,createdAt,build}=report;
  const percent=x=>(100*x).toFixed(3)+'%';
  const rows=[
    line('Measure','Result'),'|---|---:|',
    line('Cases matching Excel',pair(t.pass,t.counted)+' ('+percent(t.pooled)+')'),
    line('Mean of the eight suite percentages',percent(t.meanOfSuites)),
    line('Other results',n(t.fail)+' differences, '+n(t.unsupported)+' unsupported, '+n(t.error)+' load or evaluation errors'),
    line('Skipped by the benchmark',n(t.skip)+' of '+n(t.cases)),
    line('Workbooks',n(t.files))
  ];
  return ['We tested build `'+build.appSha256.slice(0,12)+'` on '+createdAt.slice(0,10)+
    ' against saved results from '+oracle+' for Windows, using US English and UTC.',
    rows.join('\n'),lookupSection(report)].join('\n\n');
}
function corpusSection(report){
  const {inventory:i,baseline:b,links:l,dates:d,issues:q}=report;
  const traced=(label,v)=>line(label,n(v.tested),n(v.affected),pair(v.issues,v.target),n(v.starts),n(v.groups),n(v.shared),n(v.partial));
  const t=b.roundtrip,c=l.matches,iv=q.investigation,calendar=d.investigation;
  const row=(label,r)=>line(label,n(r.files),pair(r.exact,r.checked),pair(r.matched,r.checked),pair(r.allMatched,r.withAnswers));
  const table=[line('Workbook group','Files','Exact results','Within tolerance','Files matching every available answer'),
    '|---|---:|---:|---:|---:|',
    row('Neither external parts nor direct volatile calls',b.strata.independent),
    row('External parts only',b.strata.external),
    row('Direct volatile calls only',b.strata.volatile),
    row('Both',b.strata.both),row('All files',b)].join('\n');
  const settings=Object.entries(d.choices).sort().map(([key,value])=>key+' ('+n(value)+')').join(', ');
  return [
    'Khartoum opened '+pair(b.load,i.files)+' files and recalculated '+n(b.calculated)+'. '+n(b.withWarnings)+
      ' files raised import warnings. The originals contain '+n(i.tabs)+' sheets. We skipped '+n(i.missing)+
      ' formula cells without a usable saved value and '+n(i.volatile)+' with direct volatile calls.',
    table,
    'Of '+n(b.savedErrors)+' compared answers that were already errors, '+n(b.sameErrors)+
      ' returned the same error and '+n(b.errorsToValues)+' returned a value. Another '+n(b.newErrors)+
      ' saved values became errors. '+n(b.unavailable)+' expected formulas were missing and '+n(b.untested)+' results could not be compared.',
    '**Excel spill metadata.** '+n(b.spillEvidence.files)+' workbooks store a legacy `#VALUE!` result alongside a '+
      '[modern spill record](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7a27b5fb-48a8-4a1c-b67a-2ca5edc07514). '+
      'Khartoum returned `#SPILL!` for '+pair(b.spillEvidence.matched,b.spillEvidence.checked)+' of those formulas and identified '+
      n(b.spillEvidence.edge)+' results that would extend past the grid. The totals above still use the legacy result.',
    '**Export and reopen.** Khartoum reopened '+pair(t.files,i.files)+' exports. '+n(t.stable)+
      ' workbooks retained their sheet order, formula text and locations, array dimensions and results within tolerance. '+
      n(t.strict)+' also matched exactly. Of '+n(t.formulas)+' formulas, '+n(t.retained)+' retained their locations and '+n(t.changed)+
      ' changed text. Of '+n(t.results)+' results including literals and spills, '+n(t.exact)+' matched exactly and '+n(t.same)+' matched within tolerance.',
    '**Missing workbooks.** Of '+n(l.files)+' files containing external workbook parts, '+n(l.withInputs)+
      ' had stored inputs and '+n(l.withVisibleLinks)+' had visible linked formulas. Khartoum produced '+n(l.withPreview)+
      ' previews. '+n(l.blockedBy.calculation||0)+' files needed automatic recalculation. Across '+n(c.files)+
      ' previews with saved results, the match count rose from '+n(c.before)+' to '+n(c.after)+' of '+n(c.checked)+
      '. '+n(c.improved)+' answers gained a match and '+n(c.regressed)+' lost one. '+n(c.changedMismatches)+
      ' changed answers still differed, including '+n(c.savedErrorsToValues)+' saved errors that became values. '+
      n(l.gained)+' files gained matches overall, '+n(l.equal)+' had the same count and '+n(l.fewer)+' lost matches overall. '+
      'Of the '+n(l.gained)+' net gains, '+n(l.mixedGains)+' also lost at least one match.',
    '**Date settings.** We tried ten calendar languages in both date orders on '+n(d.files)+
      ' workbooks in the first group with differences. Khartoum suggested a change in '+n(d.suggested)+
      ' files and gained '+n(d.improved)+' matches without losing a visible match in those previews. '+n(d.fullyMatched)+
      ' of those files then matched all visible answers.'+(settings?' Suggested settings were '+settings+'.':''),
    '**[Trace issues](agent.md#trace-issues).** We counted current errors and differences from saved results separately. '+
      'A cell can appear in both views. Each view assigns it to one group. Shared cells have more than one observed starting point. '+
      'The trace covers visible results. A missing read or an inaccessible cell can shorten a path.',
    [line('Visible results','Files checked','Files with issues traced','Traced / found','Starts','Groups','Shared cells','Partial files'),
      '|---|---:|---:|---:|---:|---:|---:|---:|',traced('Current errors',q.errors),traced('Saved differences',q.saved)].join('\n'),
    'Across '+n(q.files)+' files, '+n(q.saved.empty)+' had no accessible set of saved formula answers. '+
      n(q.unchanged-q.errors.tested)+' error traces and '+n(q.unchanged-q.saved.empty-q.saved.tested)+' comparisons were declined. '+
      'We replayed each nonempty trace and its first group and destination on a fresh calculation. '+
      'We checked '+n(q.errors.hops+q.saved.hops)+' displayed steps against actual reads or array ownership, including repeated steps. '+
      'The trace identified shared numeric inputs in '+n(q.errors.withLeads)+' files. These are leads for review.',
    '**[Investigate](agent.md#investigate-a-workbook).** In a fresh session the agent chose up to eight read-only steps per file. '+
      'We checked its counts against the direct traces above and required evidence for each lead. '+
      'The agent took '+n(iv.steps)+' steps. '+n(iv.status.complete)+' runs completed, '+n(iv.status.limited)+
      ' reported limited coverage and '+n(iv.status.blocked)+' could not start. '+
      n(iv.noLeadComplete)+' complete runs found no lead in the visible results. A completed run can miss problems.',
    [line('First lead','Workbooks'), '|---|---:|',
      line('Formula input shared by errors',n(iv.leads.input)),line('Input shared by saved differences',n(iv.leads.saved_input)),
      line('Spill obstruction or size',n(iv.leads.spill)),line('Circular reference',n(iv.leads.loop)),
      line('External workbook link',n(iv.leads.links)),line('Other formula errors',n(iv.leads.errors)),
      line('Other saved differences',n(iv.leads.saved)),line('No lead, including partial checks',n(iv.leads.none))].join('\\n'),
    'We allowed calendar trials in a separate run of the '+n(d.files)+' date cases above. '+
      'The agent chose to compare settings in '+n(calendar.actions.dates)+' cases and obtained '+n(calendar.suggested)+
      ' of the '+n(d.suggested)+' suggestions found by testing every eligible file. '+
      'Each completed trial reproduced the direct comparison. A user can still run that check when the agent misses a clue.',
    '**Safety check.** '+pair(l.unchanged,l.files)+' source reviews, '+pair(d.unchanged,d.files)+
      ' date reviews and '+pair(q.unchanged,q.files)+' trace reviews left the original worksheet and calculation unchanged. '+n(l.failures+d.failures+q.failures)+
      ' reviews failed. These trials did not update the baseline.'
  ].join('\n\n');
}
function changesSection({all,byKind}){
  const m=all.map,t=all.target;
  const row=(label,r)=>line(label,n(r.pairs),n(r.verified),n(r.changed),n(r.bothChanged),n(r.revised));
  const table=[line('Files compared','Pairs','Verified','Fresh change','Fresh change and both caches match','One formula revised or replaced'),
    '|---|---:|---:|---:|---:|---:|',row('Inputs',byKind.input),row('Answers',byKind.answer),
    row('Input to answer',byKind.edit),row('All pairs',all)].join('\n');
  const stops=Object.entries(all.statuses).filter(([k])=>k!=='verified').sort((a,b)=>b[1]-a[1]);
  const labels={numeric:'no comparable numeric result',type:'incompatible input',trace:'untraceable path',formula:'unsupported formula change',
    size:'calculation budget',visibility:'visibility',layout:'layout',inputs:'too many inputs',consistency:'inconsistent trials',
    unauthorized:'access or address',open:'unable to open',other:'other checks'};
  return [table,
    'Across '+n(all.explainedFamilies)+' task families, Blood verified '+n(all.combinations)+' combinations in both files. '+
      'An independent check walked '+n(all.orders)+' possible orders of the changes. '+
      'Both recalculated totals matched the original files exactly in '+n(all.bothExact)+' pairs and within tolerance in '+
      n(all.both)+', including exact matches. '+n(all.verified-all.changed)+' verified pairs had no fresh change.',
    'The explanations included '+n(all.dates)+' dates and '+n(all.times)+' times. Both saved results agreed within tolerance in '+
      n(all.calendarBoth)+' of those cases. In '+n(all.added)+' pairs an upstream formula replaced a value or blank. In '+
      n(all.removed)+' pairs the formula was removed. Both endpoints matched within tolerance in '+n(all.replacementBoth)+
      ' of these replacements. A pair can include both a calendar result and a replacement.',
    'The range comparison checked a five-by-five block around the same cell. It returned '+n(m.windows)+' complete maps ('+
      n(m.windows*25)+' positions) and declined '+n(all.pairs-m.windows)+' blocks, including any files that could not be opened. '+
      'The maps found '+n(m.inputs)+' edited inputs, '+n(m.formulas)+' formula edits and '+n(m.results)+
      ' changed results from unchanged formulas. '+n(m.focusNumeric)+' target cells had a fresh numeric change and '+
      n(m.focusMatched)+' of those agreed with both saved results within tolerance. Another '+n(m.focusCalendar)+
      ' targets changed date or time.',
    n(m.explained)+' pairs supported both a map and an explanation. The two tools agreed on '+
      n(m.explainedChanged)+' changed targets, including '+n(m.explainedCalendar)+' dates or times, and '+
      n(m.explained-m.explainedChanged)+' targets without a fresh change. '+
      'A map requires access to the entire block. Explaining one formula requires access to its calculation path.',
    'Of '+n(all.changed)+' recalculated changes, '+n(t.attempted)+' had restorable numeric or logical inputs. '+
      'We asked for the fewest earlier inputs that would reach or cross the earlier total, keeping the current formula or replacement entry. '+
      n(t.proposed)+' proposals passed all '+n(t.checks)+' cell checks on copies. '+n(t.single)+' needed one edit and '+
      n(t.exact)+' recovered the earlier total exactly. Both saved endpoints agreed within tolerance in '+n(t.both)+' of the proposed cases.',
    'Across '+n(t.considered)+' permitted combinations, '+n(t.qualifying)+' met the numerical target. '+
      'Keeping the current entry put the target out of reach in '+n(t.unreachable)+' pairs. In '+n(t.blocked)+
      ' more, worksheet checks rejected every candidate. The benchmark leaves all source files unchanged.',
    'Khartoum stopped the explanation on '+n(all.pairs-all.verified)+' pairs. The table shows the first reason for each stop.',
    [line('Reason','Pairs'),'|---|---:|',...stops.map(([k,v])=>{const text=labels[k]||k;return line(text[0].toUpperCase()+text.slice(1),n(v))})].join('\n')
  ].join('\n\n');
}
function recoverySection({all:a,clean,existing}){
  const table=[line('Result','All copies','Matching originals','Other originals'),'|---|---:|---:|---:|'];
  const row=(label,fn)=>table.push(line(label,...[a,clean,existing].map(fn)));
  row('Workbooks',b=>n(b.books));
  row('Silent changes',b=>n(b.silent));
  row('A shared input was reported',b=>n(b.offered));
  row('The first lead was the changed cell',b=>pair(b.first,b.books));
  row('Proposed the original value in the correct cell',b=>pair(b.exact,b.books));
  row('Recovered silent changes',b=>pair(b.silentExact,b.silent));
  row('Different proposals',b=>n(b.wrong));
  row('No proposal',b=>n(b.books-b.exact-b.wrong));
  row('Proposals on completed trials without the correct candidate',b=>pair(b.controlProposal,b.control));
  return table.join('\n')+'\n\n'+
    'Before intervention, '+n(a.originalErrors)+' originals showed errors and '+n(a.originalDifferences)+
    ' had differences from stored results. These groups overlap. The matching group required comparable results, full error coverage and no pending or unavailable comparisons. '+
    'Of '+n(a.offered)+' first leads, '+n(a.refused)+' could not be tested. '+n(a.controlRefused)+
    ' controls were also refused. Each successful proposal was checked again on a separate calculation. '+
    n(a.calendarExact)+' recoveries involved a date or time input and '+n(a.chainExact)+
    ' involved a single starting point with further direct reads.';
}
function sections(report,functions,structure,grid,numbers,corpus,changes,recovery){
  const {roundTrip:r,recalculation:c,screened:e,savedLinks:l,strata,opened,sheets,withWarnings,troubleshooting:t}=report.summary;
  const normal=strata.external.matched+strata.volatileOrLinked.matched+strata.missingCache.matched;
  assert.equal(l.matched-normal,t.snapshots);
  assert.equal(r.stable,r.unchangedText);assert.equal(r.locations,r.stable);
  assert.equal(r.iterationChanges,r.changedCaches-r.sameAfterReplacement);
  assert.equal(r.markerResults,0);
  const agree=Object.values(structure.counts).filter(v=>v.source===v.matched&&v.matched===v.output).length;
  const types=Object.keys(structure.counts).length;
  const sourceCases=report.rechecks.filter(x=>x.action==='Saved source').length;
  const coverage=[
    line('Check','Observed result'),'|---|---|',
    line('Open original files in an offline browser',
      n(opened)+' of '+n(report.cases.length)+' opened, with '+n(sheets)+' sheets. '+n(withWarnings)+' files reported import warnings.'),
    line('Export XLSX and reopen in Khartoum',
      n(r.complete)+' files retained sheet names and order. '+n(r.stable)+' formula cells retained their positions, internal formula text and calculated results.'),
    line('Compare selected features in the original and exported XLSX files',
      n(agree)+' of '+n(types)+' feature categories matched on all checked properties. These include merged ranges, validation rules, tables and filters. This check cannot establish visual identity.'),
    ...(structure.counts.namedStyles ? [
      line('Check named styles and sheet defaults in both XLSX files',
        ['namedStyles','cellStyleLinks','rowStyleLinks','columnStyleLinks','gridDefaults'].map((key,i)=>{
          const v=structure.counts[key];
          return pair(v.matched,v.source)+' '+['named styles beyond Normal','cell links','row links','column links','sheet defaults'][i];
        }).join(', ')+'. This checks names, flags and associations. It does not compare all formatting.')
    ] : []),
    line('Replace cached formula values with a unique test string',
      n(r.sameAfterReplacement)+' of '+n(r.changedCaches)+' calculated results were unchanged. No test string appeared as a result.'+
      (r.iterationChanges===1?' A self-referencing date formula used its previous value as the starting state.':r.iterationChanges?' All changes occurred in iterative calculations.':'')),
    line('Remove cached formula results before opening',
      n(c.live)+' of '+n(c.formulas)+' formulas remained live. '+n(c.matched)+' of '+n(c.cached)+' available answers matched ('+(100*c.matched/c.cached).toFixed(2)+'%). Another '+n(c.formulas-c.cached)+' cells lacked a saved answer. '+n(c.complete)+' of '+n(c.files)+' workbooks met every check, including the presence of reference answers.'),
    line('Recalculate the '+n(e.files)+'-file comparison set from normalized inputs',
      n(e.apiMatched)+' of '+n(e.formulas)+' reference results matched. '+n(e.apiComplete)+' of '+n(e.files)+' files matched throughout. '+n(e.editResets)+' candidate input edits were reset successfully.'),
    line('Reopen the same '+n(e.files)+' Excel files with cached answers removed',
      n(e.importedMatched)+' of '+n(e.formulas)+' reference results matched. '+n(e.importedComplete)+' of '+n(e.files)+' files matched throughout. This import retains Excel formula metadata.')
  ].join('\n');
  const links='A separate test on '+n(l.files)+' workbooks with external sources, volatile expressions or missing values matched '+
    n(normal)+' of '+n(l.cached)+' available answers by default. Explicitly using the available saved link snapshots raised that to '+
    n(l.matched)+'. The default result above excludes the '+n(t.snapshots)+' additional matches. A link that lacks a usable snapshot still needs its source.';
  const actions=[
    line('Action','Result'),'|---|---|',
    line('Choose day-first dates in two workbooks and Spanish calendar names in one',
      'All '+n(t.previewed)+' previews agreed with the applied settings and the agent’s independent suggestions. They predicted '+n(t.dates)+' additional matches.'),
    line('Reconnect '+n(sourceCases)+' workbooks to saved link data',
      n(t.snapshots)+' more answers matched. These are the same '+n(t.snapshots)+' matches counted in the separate link test above.'),
    line('Select an existing local table in a fourth workbook',n(t.local)+' answers matched after reconnecting.'),
    line('Inspect the '+n(t.trailing)+' differences in a text column','Each differs only in trailing spaces. All remain differences.'),
    '','Undo restored the starting results in all '+n(t.restored)+' edited files.'
  ].join('\n');
  const labels={'cellrune/online':'Excel Online','cellrune/desktop-2021':'Excel for Mac 2021',
    'apache-poi/formula-eval-test-data':'Excel 2013, Apache POI formulas',
    'apache-poi/matrix-formula-eval-test-data':'Excel 2016, Apache POI matrices'};
  assert.deepEqual(functions.results.map(x=>x.name).sort(),Object.keys(labels).sort());
  const cases=[line('Saved Excel environment','Cases matching','Output cells matching'),'|---|---:|---:|',
    ...functions.results.map(x=>line(labels[x.name],pair(x.matched,x.cases),pair(x.matchedCells,x.cells)))].join('\n');
  const formats=[line('Apache POI workbook','TEXT strings matching','Numeric displays matching'),'|---|---:|---:|',
    ...numbers.results.map(x=>line(x.name,pair(x.matched,x.cases),pair(x.displayed,x.numbers))),
    line('Total',pair(report.fixtures.numbers.matched,report.fixtures.numbers.checked),
      pair(report.fixtures.numbers.displays,report.fixtures.numbers.numbers))].join('\n');
  return {coverage,links,actions,cases,formats,grid:gridSection(grid),corpus:corpusSection(corpus),changes:changesSection(changes),recovery:recoverySection(recovery)};
}
function update(data,write){
  const original=fs.readFileSync(file,'utf8');
  let result=original;
  for(const [key,value] of Object.entries(data)){
    const start='<!-- '+key+' -->',end='<!-- /'+key+' -->';
    const left=result.indexOf(start),right=result.indexOf(end);
    assert(left>0&&right>left,key);
    result=result.slice(0,left+start.length)+'\n\n'+value+'\n\n'+result.slice(right);
  }
  if(write)fs.writeFileSync(file,result);
  else assert.equal(result===original,true,'Run npm run docs in benchmarks to update the Excel guide.');
  console.log('Compatibility guide checked against the offline run, structure, full archive, GRID and Excel function results.');
}
if(require.main===module)update(sections(require('../results/parity.json'),require('../results/functions.json'),
  require('../results/structure.json'),require('../results/grid.json'),require('../results/numbers.json'),
  require('../results/corpus.json'),require('../results/changes.json'),require('../results/recovery.json')),process.argv.includes('--write'));
module.exports={sections,gridSection,lookupSection,corpusSection,changesSection,recoverySection,update};

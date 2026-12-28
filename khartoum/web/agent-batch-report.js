'use strict';
const agentFileStatus={passed:'Passed',review:'Review',observed:'Observed',error:'Error'};
const agentFileProblems={
  file:'Choose a readable .xlsx or .khartoum file up to 64 MiB.',
  workbook:'Could not read this workbook. Check the file and visible sheets.',
  recipe:'The recipe or its permissions are invalid.',
  step:'Check the sheet, range, column names and permissions for this step.',
  reopen:'Could not reopen the same workbook for verification.',
  changed:'The fresh replay returned a different result.',
  worker:'The workbook reader stopped. Try a smaller file or open it separately.',
  timeout:'The reader reached the two-minute limit.'
};
function agentFileProblem({reason,step}){
  return reason?(step?'Step '+step+' · ':'')+(agentFileProblems[reason]||'Could not finish this check.'):'';
}
function agentBatchExport({files,asOf},details){
  // Match the CLI's summary unless the operator chooses to share names and
  // locations. Neither mode includes cell contents or formula source text.
  if(details)return agentBatch.report(files,asOf);
  return agentBatch.report(files.map(({name,steps,...file})=>!steps?file:{...file,
    steps:steps.map(({issues,exceptions,noPattern,...step})=>step)}),asOf);
}
function agentBatchWorkbook(report,details){
  const {files,totals:t}=agentBatchExport(report,details);
  const scope=(report.asOf?'As of '+report.asOf+'    /    ':'')+t.files+' files    /    '+t.passed+' passed    /    '+t.review+' to review    /    '+
    t.errors+' errors    /    '+t.observed+' observed    /    '+t.verified+' verified';
  const note=details?'File names and issue locations included. Source values and formulas omitted.':
    'Files are numbered in selection order. File names, cell addresses, values and formulas omitted.';
  const tab=(...args)=>snapshotReportSheet({prefix:'Run',scope,note,empty:'No completed steps.'},...args);
  const summary=[],steps=[],issues=[],excel=[],pairs=[],records=[],versions=[],rounding=[],changes=[],ranges=[],traces=[],spills=[];
  let extra=0;
  for(const file of files){
    const {index,name,status,checks,verification}=file;
    summary.push([index,name||'',agentFileStatus[status],checks?.passed??'',checks?.failed??'',checks?.checked??'',
      verification?'Yes':'',agentFileProblem(file)]);
    for(const [j,row] of (file.steps||[]).entries()){
      steps.push([index,j+1,row.tool,agentFileStatus[row.status],row.checked??'',row.failed??'',
        row.rows??'',row.affected??'',row.omittedRows??'',row.examined??'',row.skipped??'']);
      if(row.trace){
        const v=row.trace;
        traces.push([index,j+1,v.basis==='saved'?'Saved differences':'Errors',v.checked,v.issues,v.groups,
          v.starts,v.shared,v.cycles,v.partial?'Yes':'No']);
      }
      if(row.spill){
        const {state,rows,columns,total}=row.spill;
        spills.push([index,j+1,state,rows??'',columns??'',total]);
      }
      if(row.rangeChanges){
        const {inputs,formulas,results,changed,changedValues,newErrors,clearedErrors,numeric,rule}=row.rangeChanges;
        ranges.push([index,j+1,rangeReviewRules[rule],row.checked,row.failed,changed,inputs,formulas,results,
          changedValues,newErrors,clearedErrors,numeric]);
      }
      if(row.tool==='explain_change')changes.push([index,j+1,row.inputs,row.combinations,row.orders,row.verified?'Matched':'Review',
        row.savedResults.earlier,row.savedResults.current]);
      if(row.tool==='check_rounding')rounding.push([index,j+1,row.rows,row.numbers,row.rounded,row.suppressed,row.invalid,
        row.drift?'Summation precision':roundingVerdicts[row.matches],agentFileStatus[row.status]]);
      if(row.record)records.push([index,j+1,row.record,row.matches,row.checked,row.failed]);
      if(row.versions){
        const g=row.versions;
        versions.push([index,j+1,row.checked,g.same,g.changed,g.added,g.removed,g.duplicate,g.invalid_key,row.moved,
          row.cells,row.valueChanges,row.formulas?row.formulaChanges:'']);
      }
      if(row.groups){
        const g=row.groups;
        pairs.push([index,j+1,row.rows,row.omittedRows,row.checked,g.matched,g.left_only,g.right_only,g.difference,g.duplicate,
          g.invalid_key,g.invalid_amount,row.repeated]);
      }
      if(row.excel){
        const e=row.excel,v=e.suggestion;
        excel.push([index,j+1,e.dateOrder,e.calendar.toUpperCase(),e.matched,e.checked,e.held,e.unavailable,
          e.reason?.replaceAll('_',' ')||'',v?.dateOrder||'',v?.calendar.toUpperCase()||'',v?.matched??'',v?.improved??'']);
      }
      for(const issue of row.issues||[]){
        if(issues.length<20000)issues.push([index,name,j+1,row.tool,issue.address,issue.rule??'',(issue.side?issue.side+' · ':'')+(issue.kind||'')]);
        else extra++;
      }
    }
  }
  const sheets=[tab('Files','Workbook checks',
    ['File ID','File name','Status','Passed','Failed','Checks','Verified','Problem'],[80,241,120,86,86,86,91,365],summary,
    'Verified means the same input returned identical results twice. Observed means the recipe had no assertions.'),
    tab('Steps','Results by step',
      ['File ID','Step','Tool','Status','Checks','Failed','Rows','Affected','Omitted','Cells','Skipped'],
      [80,75,197,118,88,84,84,88,88,88,88],steps,
      'Counts reflect completed files. Table checks count rules. Each formula scan counts as one check.')];
  if(traces.length){
    sheets.push(tab('Issue paths','Where to start checking',
      ['File ID','Step','Look for','Checked','Issues','Groups','Starts','Shared','Loops','Partial'],
      [76,70,198,96,90,90,90,90,90,90],traces,
      'Each visible issue counts once. Shared results have paths from more than one starting point.'));
  }
  if(rounding.length){
    sheets.push(tab('Rounding','Where the totals differ',
      ['File ID','Step','Rows','Amounts','Rounded','Suppressed','Invalid','Comparison','Status'],[76,70,90,98,102,116,90,248,105],rounding,
      'A suppressed or invalid amount requires review even if the totals agree. Monetary values are excluded.'));
  }
  if(records.length){
    sheets.push(tab('Records','Record checks',
      ['File ID','Step','Record','Matches','Checks','Failed'],[80,90,189,110,100,100],records,
      'A missing or ambiguous key fails every check in its step. Keys and values are excluded.'));
  }
  if(spills.length){
    sheets.push(tab('Spills','Spill inspection',
      ['File ID','Step','Status','Rows','Columns','Obstructions'],[80,80,146,116,112,158],spills,
      'Each overlapping table, merge or array counts once. Ordinary cell values and formula text are excluded.'));
  }
  if(ranges.length){
    sheets.push(tab('Ranges','Worksheet comparisons',
      ['File ID','Step','Check','Cells','Failed','Changed','Inputs','Formulas','Results','Values','New errors','Cleared errors','Numeric pairs'],
      [78,63,183,75,76,94,83,94,91,88,112,132,138],ranges,
      'Each change counts as an input edit, a formula edit or a new result from an unchanged formula. Values count all typed changes.'));
  }
  if(changes.length){
    sheets.push(tab('Changes','Recalculated formula changes',
      ['File ID','Step','Changed inputs','Combinations','Orders','Both versions','Earlier cache','Current cache'],
      [87,74,150,149,110,145,142,140],changes,'Both versions must agree for every combination. The final two columns compare each result with its original saved value.'));
  }
  if(versions.length){
    sheets.push(tab('Versions','Record changes',
      ['File ID','Step','Groups','Same','Changed','Added','Removed','Duplicates','Invalid keys','Moved','Cells','Values','Formulas'],
      [76,70,85,84,96,90,96,110,110,94,85,92,104],versions,
      'A moved record may also have edits. Each cell counts once. An empty Formulas column means only values were checked.'));
  }
  if(pairs.length){
    sheets.push(tab('Reconciliation','Two-table checks',
      ['File ID','Step','Rows','Omitted','Groups','Matches','Left only','Right only','Difference','Duplicates','Invalid keys','Invalid amounts','Repeated'],
      [76,70,85,90,92,100,100,100,108,108,110,145,105],pairs,
      'Counts cover all groups. Repeated counts groups with multiple rows on either side, including accepted split payments.'));
  }
  if(excel.length){
    sheets.push(tab('Excel','Saved Excel results',
      ['File ID','Step','Order','Language','Matches','Compared','Pending','Unavailable','Review','Try order','Try language','Would match','Gain'],
      [72,64,86,104,88,100,88,112,136,102,122,130,80],excel,
      'Compares visible formulas with saved results. Suggested date settings are previews. They never affect the verdict.'));
  }
  if(issues.length){
    sheets.push(tab('Issues','Reported exceptions',
      ['File ID','File name','Step','Tool','Address','Rule','Exception'],[75,235,70,181,235,72,162],issues,
      'Only examples on the requested result page are listed. Check the totals on Steps.'+
      (extra?' '+extra+' additional examples are in the JSON report.':'')));
  }
  return {name:'Workbook checks',index:0,sheets};
}

'use strict';
function revisionDataType(raw){
  return ({n:'number',s:'text',b:'logical',e:'error',d:'date',t:'time'})[raw[0]]||'blank';
}
// Include every group and member, independent of the dialog page. Formula
// expressions stay in the source workbook even when values are requested.
function versionReport({before,after,summary:s,groups},include=false){
  const scope=s.passed+' of '+s.checked+' ID groups match    /    '+s.moved+' moved    /    '+
    s.cells+' changed cells    /    '+s.failed+' to review';
  const note=include?'IDs and field values included. No source formula text.':
    'Headings and source addresses included. IDs, values and formula text omitted.';
  const meta={prefix:'Change',scope,note,empty:'No differences.'};
  const tab=(...args)=>snapshotReportSheet(meta,...args);
  const setup=[['Earlier',s.before.source,s.before.rows,'Rows in '+s.before.sheet],
    ['Current',s.after.source,s.after.rows,'Rows in '+s.after.sheet],
    ...s.before.keys.map((k,j)=>['Key '+(j+1),k,s.after.keys[j],'Exact typed identity']),
    ...s.before.fields.map((k,j)=>['Field '+(j+1),k,s.after.fields[j],'Compared by ID']),
    ['Tolerance',s.tolerance,'','Absolute difference for numeric values only'],
    ['Values',s.valueChanges,'','Cells with changed results'],
    ['Formulas',s.formulas?s.formulaChanges:'Not compared','','Changed relative formula patterns'],
    ['Moved',s.moved,'','Includes moved records with edits'],
    ...Object.entries(s.counts).map(([k,n])=>['Status',revisionLabels[k],n,'ID groups'])];
  const records=[],diff=[],members=[];
  const cols=include?10:8;
  agentRequire(s.checked<=20000&&s.cells*cols<=200000&&s.before.rows+s.after.rows<=30000,
    'The report is too large. Compare a smaller range or fewer fields.');
  const id=(side,row)=>{
    const label=versionKeyLabel(side,row,true);
    agentRequire(label.length<=32767,'A combined ID is too long to include. Export without IDs and values.');
    return label;
  };
  function literal(raw){
    if(raw.startsWith('n'))return Number(raw.slice(1));
    if(raw.startsWith('b'))return raw==='b1';
    if(raw==='s')return '""';
    return transformText(raw);
  }
  for(const [i,g] of groups.entries()){
    const earlier=g.before[0],current=g.after[0];
    const status=revisionLabels[g.status];
    const first=(side,row)=>row?revisionAddress(side,row):'';
    records.push([i+1,status,g.before.length,g.after.length,first(before,earlier),first(after,current),
      revisionMoved(g)?'Yes':'',g.values.length,g.formulas.length,...(include?[current?id(after,current):id(before,earlier)]:[])]);
    for(const field of new Set([...g.values,...g.formulas])){
      const j=s.before.keys.length+field-1;
      const a=revisionCell(before,earlier,j),b=revisionCell(after,current,j);
      const kind=g.formulas.includes(field)?g.values.includes(field)?'Value and formula':'Formula':'Value';
      diff.push([i+1,kind,s.before.fields[field-1],s.after.fields[field-1],revisionAddress(before,earlier,j),
        revisionAddress(after,current,j),revisionDataType(a),revisionDataType(b),...(include?[literal(a),literal(b)]:[])]);
    }
    for(const [source,rows,side] of [[before,g.before,'Earlier'],[after,g.after,'Current']]){
      for(const row of rows){
        members.push([i+1,status,side,source.info.sheet,source.rows[row-1]+1,revisionAddress(source,row,Math.max(0,g.bad_key-1)),
          g.bad_key?source.info.keys[g.bad_key-1]:'']);
      }
    }
  }
  const sheets=[
    tab('Review','Record comparison',['Setting','Earlier or value','Current or count','Notes'],[165,245,245,325],setup,
      'A moved record can still match. Missing IDs and duplicates need review. No rows are paired for those groups.'),
    tab('Records','All ID groups',['Group','Status','Earlier rows','Current rows','Earlier cell','Current cell','Moved','Values','Formulas',
      ...(include?['Record ID']:[])],[80,128,125,125,187,187,91,98,98,...(include?[262]:[])],records,
      'Use the group number to join changed cells and source rows. Cell addresses show the first key location.'),
    tab('Cells','Changed fields',['Group','Change','Earlier field','Current field','Earlier cell','Current cell','Earlier type','Current type',
      ...(include?['Earlier value','Current value']:[])],[80,171,150,150,190,190,124,124,...(include?[160,160]:[])],diff,
      'Each changed cell appears once. A formula edit can leave the calculated value unchanged.'),
    tab('Rows','All source rows',['Group','Status','Version','Sheet','Row','Key cell','Invalid field'],
      [80,139,110,153,88,221,170],members,'Every source row appears here, including all members of duplicate groups.')
  ];
  return {name:'Record changes',index:0,sheets};
}

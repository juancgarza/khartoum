'use strict';
// Generate an independent, filterable Excel snapshot. Worksheet names and
// every address are literal strings, even if a tab starts with "=".
function relationshipReport(layout,view){
  const {nodes,focus,partial}=layout;
  if(view.links.length>10000)throw Error('Focus on one worksheet to export up to 10,000 links.');
  const scope=focus==null?'All visible worksheets':nodes[focus].name+'   /   '+
    ({both:'Both directions',precedents:'Inputs',dependents:'Dependents'})[view.direction]+
    '   /   '+(view.depth===maxSheets?'All levels':view.depth+' levels');
  const note=partial?'Partial result. Some references exceeded the analysis limits.':
    'Only accessible formula references. Sheet names and addresses are included. Cell values and formula text are omitted.';
  const tab=(...args)=>snapshotReportSheet({prefix:'Map',scope:'Scope   /   '+scope,note,
    empty:'No cross-sheet formula links in this view.'},...args);
  const summary=view.links.map(e=>{
    const example=worksheetExample(e.refs[0]);
    return [nodes[e.from].name,nodes[e.to].name,e.formulas,e.refs.length,example.reads,example.formula,
      nodes[e.from].group===nodes[e.to].group?'Yes':'No'];
  });
  const tabs=[tab('Links','Worksheet relationships',
    ['Input sheet','Used by','Formulas','References','First source range','First formula cell','Mutual group'],
    [163,163,103,122,246,202,134],summary,
    'Arrows run from the input to the sheet using it. A mutual group can contain independent cells with no circular formula.')];
  const inventory=view.nodes.map(n=>[n.name,n.inputs,n.outputs,n.formulas,n.members>1?nodes[n.group].name:'',n.members]);
  tabs.push(tab('Worksheets','Worksheet inventory',
    ['Worksheet','Input sheets','Used by sheets','Linked formulas','Group starts at','Group size'],
    [212,131,143,168,216,144],inventory,
    'Counts on this tab include every visible connection for each listed sheet. A formula can read more than one sheet.'));
  const total=view.links.reduce((sum,l)=>sum+l.refs.length,0);
  if(total&&total<=20000){
    const rows=[];
    for(const e of view.links)for(const sample of e.refs){
      const {reads,formula}=worksheetExample(sample);
      rows.push([nodes[e.from].name,reads,nodes[e.to].name,formula]);
    }
    tabs.push(tab('References','Source ranges and formula cells',
      ['Input sheet','Read range','Used by','Formula cell'],[205,328,205,290],rows,
      'Use the filter buttons to find the visible ranges read by any formula cell. Overlapping references can occur.'));
  }else if(total)tabs[0].rows[3][0]+=' Detailed reference list exceeds 20,000 rows.';
  return {name:'Worksheet relationships',index:0,sheets:tabs};
}
function relationshipBytes(layout,view){
  const report=relationshipReport(layout,view);
  return snapshotReportBytes(report);
}

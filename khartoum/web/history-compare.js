'use strict';
// Snapshots are adjacent only inside the operator's chosen sequence.
// A missing sheet, rejected range or unreadable file creates a gap. Never
// compare across that gap, even when the two surrounding ranges are valid.
function historyLocation(start,slot){
  const [x,y,right]=start,width=right-x+1;
  return ref(x+slot%width,y+Math.floor(slot/width));
}
function historyContent(source,offset,reveal){
  const raw=source.cells[offset],kind=rangeChangeKind(raw);
  const value=rangeChangeNumber(raw);
  const content={kind,value};
  if(reveal){
    // Only keep a bounded excerpt of text and edited expressions in the
    // local view. Numeric and logical exports use value above, never text.
    if(kind==='text'||kind==='error')content.text=agentText(raw.slice(1),512);
    if(source.formulas[offset])content.formula=agentText(source.formulas[offset],1024);
  }
  return content;
}
// Keep serials out of the history report, JSON and Excel. The private
// check also covers small fractions that disappear during epoch conversion.
const historySerials=new WeakMap();
function historyInterval(earlier,later,reveal){
  const before=earlier.source,after=later.source;
  const result=rangeDifferences(before,after);
  return {inputs:result.inputs,formulas:result.formulas,results:result.results,
    newErrors:result.new_errors,clearedErrors:result.cleared_errors,
    items:result.changes.map(({offset,kind,value,numeric,new_error,cleared_error})=>{
      const item={address:historyLocation(later.area,offset),kind,numeric,newError:new_error,clearedError:cleared_error,
        valueChanged:value,formulaChanged:kind.startsWith('formula'),
        earlier:historyContent(before,offset,reveal),later:historyContent(after,offset,reveal)};
      if(changeCalendarAddress(item))historySerials.set(item,{
        earlier:earlier.serials.get(offset),current:later.serials.get(offset),dateSystem:later.dateSystem
      });
      return item;
    })};
}
function historyName(version){
  return version?version.label:'Open workbook';
}
function historyTime(version){
  return version?savedVersionTime(version):'Current calculation';
}
function versionCaption(interval){
  return historyName(interval.earlier)+' → '+historyName(interval.later);
}
async function historyRead(version,task){
  const {ticket,signal,guard}=task;
  requireAgentRevision(ticket,signal,guard);
  if(!version)return {workbook:ticket.owner,calc:ticket.baseline};
  const file=await savedVersionFile(version);
  requireAgentRevision(ticket,signal,guard);
  return agentBaselineRead(file,task);
}
async function inspectHistory(versions,range,reveal,task,progress){
  agentRequire(versions.length>=2&&versions.length<=11,'Choose 1 to 10 saved intervals.');
  const {ticket,signal,guard}=task;
  requireAgentRevision(ticket,signal,guard);
  const grant={formulas:true},current=rangeVersion(grant,range);
  const tab=quoteSheet(book.sheets[current.i].name);
  const address=tab+'!'+selectionAddress(current.area);
  const intervals=[],series=[];
  let later;
  for(const [index,version] of versions.entries()){
    progress(index+1,versions.length,version);
    let earlier=null;
    if(!version)earlier=current;
    else try{
      const reference=await historyRead(version,task);
      earlier=withRevision(reference,()=>rangeVersion(grant,address));
    }catch(error){
      requireAgentRevision(ticket,signal,guard);
      // Raw reader errors may contain a sheet name, formula or value.
      if(!(error instanceof WorkbookToolError||error instanceof DOMException))throw error;
    }
    requireAgentRevision(ticket,signal,guard);
    if(current.source.cells.length===1){
      const raw=earlier?.source.cells[0];
      series.push({version,value:raw?.[0]==='n'?rangeChangeNumber(raw):null});
    }
    if(index){
      const row={earlier:version,later:versions[index-1],id:index,report:null};
      if(earlier&&later)try{row.report=historyInterval(earlier,later,reveal)}
      catch(error){if(!(error instanceof WorkbookToolError))throw error}
      intervals.push(row);
    }
    later=earlier;
  }
  return {range:address,tab,intervals,reveal,series,example:versions.some(item=>item?.example)};
}
function historyDisplay(part){
  if(part.value!==null)return typeof part.value==='boolean'?(part.value?'TRUE':'FALSE'):String(part.value);
  if(part.text!==undefined)return part.kind==='text'?JSON.stringify(part.text):part.text;
  return {blank:'Blank',time:'Time',date:'Date',text:'Text',error:'Error'}[part.kind]||part.kind;
}
function historyReport({range,intervals,example},amounts){
  const stamp=v=>v?new Date(v.at).toISOString():'Open workbook';
  const header={prefix:'Version',scope:(example?'Example history':'Local history')+'    /    '+range+'    /    Recalculated at one time',
    note:'Version labels, file names, source expressions, text and calendar values omitted.'+
      (amounts?' Numbers and logical values included.':' All cell values omitted.'),
    empty:'No changes in the compared intervals.'};
  const summary=snapshotReportSheet(header,'Intervals','01    /    Saved worksheet versions',
    ['Interval','Earlier (UTC)','Later (UTC)','Status','Inputs','Formulas','Results','New errors','Cleared'],
    [95,217,217,140,88,110,92,119,106],intervals.map(({id,earlier,later,report:r})=>[
      id,stamp(earlier),stamp(later),r?'Compared':'Unavailable',
      ...(r?[r.inputs,r.formulas,r.results,r.newErrors,r.clearedErrors]:['','','','',''])]),
    'Newest first. Times mark saved copies. A gap means the interval could not be compared. Individual edits may be missing.');
  const rows=[];
  for(const {id,report} of intervals)for(const item of report?.items||[]){
    const {address,kind,earlier,later}=item;
    rows.push([id,address,rangeChangeLabels[kind],item.valueChanged,item.newError,item.clearedError,
      earlier.kind,later.kind,...(amounts?[earlier.value??'',later.value??'']:[])]);
  }
  const changes=snapshotReportSheet(header,'Changes','02    /    Changes by interval',
    ['Interval','Address','Change','Value changed','New error','Error cleared','Earlier type','Later type',
      ...(amounts?['Earlier','Later']:[])],
    [95,115,176,140,110,125,126,123,...(amounts?[134,134]:[])],rows,
    'Every changed position in the compared intervals, including entries hidden by the display filters.');
  return {name:'Local history',index:0,sheets:[summary,changes]};
}
// Reopen the same two snapshots on demand. The later calculation can be an
// archived one. Bind it only during synchronous steps, never across a yield.
async function explainInterval(interval,tab,item,includeFormula,task,update,includeReplacement=false){
  const before=await historyRead(interval.earlier,task);
  const after=await historyRead(interval.later,task);
  const args={address:tab+'!'+item.address,includeValues:true,includeFormula,includeReplacement,includeCalendar:changeCalendarAddress(item)};
  const data=await changeWorkerRead(args,before,task,update,undefined,{copy:after.workbook,test:after.calc});
  requireAgentRevision(task.ticket,task.signal,task.guard);
  const serials=historySerials.get(item);
  agentRequire(data.earlier===(serials?.earlier??item.earlier.value)&&data.current===(serials?.current??item.later.value)&&
    data.dateSystem===serials?.dateSystem&&(!serials||data.resultType===item.earlier.kind),
    'The interval results changed. Check the versions again.');
  const source=version=>withRevision(version,()=>changeSourceLabel(data,version===after));
  // Historical comparisons never prepare actions for the live worksheet.
  return {after,state:{data:{...data,canRestore:false},sources:data.revisedFormula?[source(before),source(after)]:null,tab:'inputs'}};
}

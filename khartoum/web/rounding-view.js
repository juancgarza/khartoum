'use strict';
const roundingVerdicts={
  equal:'Both methods agree',different:'The totals differ',once:'Only rounding once matches',lines:'Only rounding each line matches',
  both:'Both methods match',neither:'Neither method matches',incomplete:'Incomplete check'
};
const roundingReasons={
  invalid_target:'Missing or nonnumeric total',hidden_target:'Recorded total is suppressed',
  invalid:'Expected a number',error:'Cell error',hidden:'Suppressed by formatting',
  hidden_rounded:'Suppressed and rounded',rounded:'Changes when rounded'
};
function roundingLabel(value,places){
  return value.toLocaleString('en-US',{minimumFractionDigits:places,maximumFractionDigits:places});
}
function roundingHeadline(data){
  const {matches,amounts,places}=data;
  if(data.missing)return 'The proposed field is missing';
  if(data.drift)return 'Worksheet precision changes the total';
  if(!amounts||amounts.delta===0)return roundingVerdicts[matches];
  return 'Rounding each line gives '+roundingLabel(Math.abs(amounts.delta),places)+(amounts.delta>0?' more':' less');
}
function roundingPrecision({amounts,places}){
  const message='Adding in sheet order loses precision. The check uses decimal units for lines and keeps a correction for the full sum.';
  if(!amounts)return message;
  return message+' Worksheet results · '+roundingLabel(amounts.sheetLines,places)+' by line and '+
    roundingLabel(amounts.sheetOnce,places)+' at the end.';
}
function roundingExplanation(data){
  const {matches,amounts,places,hidden,errors,invalid,badTarget,hiddenTarget,targetChanged,missing,numbers}=data;
  if(missing)return 'This check needs the new calculated column.';
  const lines=[];
  if(amounts)lines.push(roundingLabel(amounts.lines,places)+' by line · '+roundingLabel(amounts.once,places)+' at the end.');
  if(badTarget)lines.push('The recorded total must be a number.');
  if(invalid||errors)lines.push('Check '+(invalid+errors)+' nonnumeric or error '+(invalid+errors===1?'cell':'cells')+'. No partial totals.');
  else if(!numbers)lines.push('No amounts in the selection.');
  if(matches!=='incomplete'&&(!amounts||data.target)){
    lines.push(roundingVerdicts[matches]+(amounts?.target!=null?' the recorded '+roundingLabel(amounts.target,places):'')+'.');
  }
  if(targetChanged)lines.push('The recorded total was rounded for comparison.');
  if(data.drift)lines.push(roundingPrecision(data));
  const count=hidden+Number(!!hiddenTarget);
  if(count)lines.push(count+' '+(count===1?'value is':'values are')+' suppressed by formatting. Review before relying on the total.');
  return lines.join(' ');
}
function showRoundingStep(data,describe,table,jump){
  describe((data.ok?'Pass':'Review')+' · '+roundingExplanation(data));
  if(data.missing)return;
  describe(data.range+' · '+data.numbers+' amounts · '+data.changed+' rounded · '+data.blanks+' blanks skipped');
  if(data.target) table(['Recorded total','Method to check'],[[jump(data.target),
    {once:'Round once',lines:'Round each line',both:'Both'}[data.basis]]]);
  if(data.items.length)table(['Cell','Finding'],data.items.map(row=>[jump(row.address),roundingReasons[row.kind]]));
  if(data.next!=null)describe('More cells start at offset '+data.next+'.');
}

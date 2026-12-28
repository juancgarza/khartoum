"use strict";
// Group labels are virtual fields. Their numeric keys belong to the source,
// never to the displayed (possibly localized) text in the report.
const groupingUnits=[['','Each item'],['years','Years'],['quarters','Quarters'],['months','Months'],['days','Days'],
  ['hours','Hours'],['minutes','Minutes'],['seconds','Seconds'],['range','Numbers']];
const pivotMonthNames='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
function groupDate(n){
  const d=worksheetCalendar(n);
  if(!d)throw Error('Use valid dates for a calendar group.');
  return String(d.y).padStart(4,'0')+'-'+String(d.m).padStart(2,'0')+'-'+String(d.d).padStart(2,'0');
}
function checkPivotGroups(groups){
  if(groups==null)return;
  const valid=g=>g&&validColumnName(g.field)&&validColumnName(g.name)&&g.unit&&groupingUnits.some(u=>u[0]===g.unit)&&
    Number.isFinite(g.step)&&g.step>0&&(g.unit!=='days'||Number.isInteger(g.step))&&
    [g.start,g.end].every(n=>n==null||Number.isFinite(n))&&
    (g.labels==null||Array.isArray(g.labels)&&g.labels.length<=10002&&g.labels.every(s=>typeof s==='string'&&s.length<=1024));
  if(!Array.isArray(groups)||groups.length>32||!groups.every(valid)||new Set(groups.map(g=>g.name.toUpperCase())).size!==groups.length)
    throw Error('Invalid PivotTable group.');
}
function groupBounds(g,min,max){
  const start=g.start??(g.unit==='range'?Math.floor(min/g.step)*g.step:Math.floor(min));
  const end=g.end??(g.unit==='range'?max:Math.floor(max));
  if(!Number.isFinite(start)||!Number.isFinite(end)||end<start)throw Error('Check the group interval and source numbers.');
  if(g.unit!=='range'&&(start<0||end>=2958466-excelOffset()))throw Error('Choose a column with dates or times.');
  const base=g.unit==='years'?filterDateParts(start)[0]:g.unit==='months'||g.unit==='quarters'?1:0;
  const fixed={months:12,quarters:4,hours:24,minutes:60,seconds:60};
  const n=g.unit==='years'?filterDateParts(end)[0]-base+1:fixed[g.unit]??Math.floor((end-start)/g.step+1e-10)+1;
  if(!Number.isInteger(n)||n<1||n>10000)throw Error('Choose a larger interval to keep the report under 10,000 groups.');
  return {start,end,base,n};
}
function pivotGroupLabel(g,b,k){
  if(g.labels?.length===b.n+2)return g.labels[k+1];
  const format=n=>g.unit==='range'?String(+n.toPrecision(13)):groupDate(n);
  if(k<0)return '<'+format(b.start);
  if(k>=b.n)return '>'+format(b.end);
  if(g.unit==='years')return String(b.base+k);
  if(g.unit==='months')return pivotMonthNames[k];
  if(g.unit==='quarters')return 'Qtr'+(k+1);
  if(g.unit==='hours')return (k%12||12)+(k<12?' AM':' PM');
  if(g.unit==='minutes'||g.unit==='seconds')return ':'+String(k).padStart(2,'0');
  const from=b.start+k*g.step;
  if(g.unit==='days'&&g.step===1)return format(from);
  const inclusive=g.unit==='days'||Number.isInteger(g.step)&&Number.isInteger(b.start);
  const last=from+g.step-Number(inclusive);
  return format(from)+(inclusive?'-':' – <')+format(last);
}
function pivotGroupIndex(g,b,value){
  if(value<b.start)return -1;
  if(g.unit==='range'?value>b.end:Math.floor(value)>b.end)return b.n;
  if(g.unit==='range'||g.unit==='days')return Math.floor((value-b.start)/g.step+1e-10);
  const d=filterDateParts(value);
  return g.unit==='years'?d[0]-b.base:g.unit==='quarters'?Math.floor((d[1]-1)/3):
    g.unit==='months'?d[1]-1:g.unit==='hours'?d[3]:g.unit==='minutes'?d[4]:d[5];
}
function groupSource(source,groups){
  checkPivotGroups(groups);
  if(!groups?.length)return source;
  const map=new Map(),[,,r,d]=source.range;
  const {field,cell}=source;
  for(const g of groups){
    const x=field(g.field);
    let min=Infinity,max=-Infinity;
    for(let y=source.range[1]+1;y<=d;y++){
      const c=cell(x,y);
      if(!c||c.type!==1)continue;
      min=Math.min(min,+c.text);max=Math.max(max,+c.text);
    }
    const bounds=groupBounds(g,min,max);
    map.set(g.name.toUpperCase(),{x,g,bounds});
  }
  const list=Array.from(map.values());
  source.baseField=field;
  source.group=name=>map.get(name.toUpperCase());
  source.field=name=>{
    const found=source.group(name);
    return found?r+1+list.indexOf(found):field(name);
  };
  source.cell=(x,y)=>{
    if(x<=r)return cell(x,y);
    const {x:base,g,bounds}=list[x-r-1],c=cell(base,y);
    if(c?.type!==1)return {type:2,text:'',groupId:bounds.n+1};
    const groupId=pivotGroupIndex(g,bounds,+c.text);
    return {type:2,text:pivotGroupLabel(g,bounds,groupId),groupId};
  };
  return source;
}
function pivotGroupMask(range,group,k){
  const {g,bounds:b}=group;
  if(k===b.n+1)return '(1-ISNUMBER('+range+'))';
  const upper=g.unit==='range'?'<='+b.end:'<'+(b.end+1);
  const date='('+range+upper+')';
  const mask=test=>'IFERROR(ISNUMBER('+range+')*('+test+'),0)';
  if(k<0)return mask(range+'<'+b.start);
  if(k>=b.n)return mask('1-'+date);
  if(g.unit==='days'||g.unit==='range'){
    const from=+(b.start+k*g.step).toPrecision(14),to=+(b.start+(k+1)*g.step).toPrecision(14);
    return mask('('+range+'>='+from+')*('+range+'<'+to+')*'+date);
  }
  let key=({years:'YEAR',quarters:'MONTH',months:'MONTH',hours:'HOUR',minutes:'MINUTE',seconds:'SECOND'})[g.unit]+'('+range+')';
  if(g.unit==='quarters')key='INT(('+key+'-1)/3)+1';
  return mask('('+key+'='+(k+b.base)+')*('+range+'>='+b.start+')*'+date);
}
function pivotMaskFormula(fn,target,tests){
  const mask=tests.join('*');
  // Multiplication coerces a single Boolean filter to 0 or 1. SUMPRODUCT
  // treats an uncoerced Boolean array passed as a separate argument as zero.
  if(fn==='COUNT')return 'SUMPRODUCT(('+target+'<>"")*'+mask+')';
  if(fn==='COUNTNUMS')return 'SUMPRODUCT(ISNUMBER('+target+')*'+mask+')';
  return 'IFERROR('+fn+'(FILTER('+target+',('+mask+')*ISNUMBER('+target+'))),0)';
}

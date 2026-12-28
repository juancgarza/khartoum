'use strict';
// Calendar operations and series use a compact source description. The
// generator and all date arithmetic run in the same worker as other steps.
const queryDateOperations=new Map([
  ['Year','Year'],['QuarterOfYear','Quarter'],['Month','Month number'],['MonthName','Month name'],['ShortMonthName','Short month name'],
  ['WeekOfYear','Week of year'],['WeekOfMonth','Week of month'],['Day','Day of month'],['DayOfYear','Day of year'],
  ['DayOfWeek','Day of week'],['DayOfWeekName','Day name'],['ShortDayName','Short day name'],['DaysInMonth','Days in month'],
  ...['Year','Quarter','Month','Week'].flatMap(unit=>[['StartOf'+unit,'Start of '+unit.toLowerCase()],['EndOf'+unit,'End of '+unit.toLowerCase()]]),
  ...['Days','Weeks','Months','Quarters','Years'].map(unit=>['Add'+unit,'Add '+unit.toLowerCase()])
]);
const queryWeekStarts=['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
const queryWeekModes=new Set(['WeekOfYear','WeekOfMonth','DayOfWeek','StartOfWeek','EndOfWeek']);
const queryNameFormats=new Map([['MMMM','MonthName'],['MMM','ShortMonthName'],['dddd','DayOfWeekName'],['ddd','ShortDayName']]);
function validQuerySeries(source){
  const {series,start,count,delta,name}=source;
  queryRequire(['dates','numbers'].includes(series)&&Number.isFinite(start)&&Number.isFinite(delta),'Choose a starting value and a step size');
  queryRequire(Number.isInteger(count)&&count>=0&&count<=50000,'Use up to 50,000 rows');
  queryRequire(typeof name==='string'&&name.trim()&&name.length<=255&&!name.includes('\0'),'Use a column name up to 255 characters');
  if(series==='dates'){
    queryRequire(Number.isInteger(start)&&start>0&&start<=2958465&&start!==60,'Choose a real date between 1900 and 9999');
    queryRequire(Number.isInteger(delta)&&Math.abs(delta)<=2958465,'Use whole days for the step size');
    const last=start-(start>60?1:0)+Math.max(0,count-1)*delta;
    queryRequire(last>=1&&last<=2958464,'Keep all dates between 1900 and 9999');
  }else queryRequire(Number.isFinite(start+Math.max(0,count-1)*delta),'Use a finite number series');
  return {kind:'series',series,start,count,delta,name};
}
function querySeries(node,env){
  function resolve(expr){
    for(let i=0;i<64&&expr?.tag==='name'&&env.has(expr.name);i++)expr=env.get(expr.name);
    return expr;
  }
  const [list,split,names,defaults,extra]=queryArity(node,2,5);
  queryRequire(queryFnName(split)==='Splitter.SplitByNothing'&&!split.args.length,'Use Splitter.SplitByNothing() for a series');
  const blank=value=>!value||value.tag==='literal'&&value.value===null;
  queryRequire(blank(defaults)&&(blank(extra)||querySymbol(extra)==='ExtraValues.Error'),'Use the default list options');
  const headings=blank(names)||names.value===1?['Column1']:queryStrings(names);
  queryRequire(headings.length===1,'Choose one heading for the list');
  const items=resolve(list),fn=queryFnName(items);
  queryRequire(fn==='List.Dates'||fn==='List.Numbers','Start with List.Dates or List.Numbers');
  const dates=fn==='List.Dates',[initial,rows,increment]=queryArity(items,dates?3:2,3).map(resolve);
  const count=queryCount(rows),name=headings[0];
  if(!dates){
    queryRequire(initial.tag==='literal'&&(!increment||increment.tag==='literal'),'Use a numeric start and step');
    return validQuerySeries({series:'numbers',name,count,start:initial.value,delta:increment?increment.value:1});
  }
  queryRequire(queryFnName(initial)==='#date'&&queryFnName(increment)==='#duration','Use a start date and a fixed number of days');
  const start=Number(queryValue(initial).slice(1)),[delta,h,m,s]=queryArity(increment,4).map(queryCount);
  queryRequire(!h&&!m&&!s,'Use a whole number of days for this series');
  return validQuerySeries({series:'dates',name,count,start,delta});
}
function mQuerySeries(input){
  const {series,name,start,count,delta}=validQuerySeries(input);
  const list=series==='numbers'?'List.Numbers('+[start,count,delta].join(', ')+')':
    'List.Dates('+mLiteral('d'+start)+', '+count+', #duration('+delta+', 0, 0, 0))';
  return 'Table.FromList('+list+', Splitter.SplitByNothing(), '+mColumns([name])+', null, ExtraValues.Error)';
}
function queryDateOperation(expr,output,current){
  let node=expr;
  if(current&&node.tag==='name'&&node.name.startsWith('Date.'))node={tag:'call',fn:node,args:[{tag:'name',name:'_'}]};
  const fn=queryFnName(node);
  if(!fn.startsWith('Date.'))return;
  let mode=fn.slice(5),count=0;
  const name=['DayOfWeekName','MonthName'].includes(mode),shift=mode.startsWith('Add');
  const week=queryWeekModes.has(mode),format=mode==='ToText';
  const [field,arg,culture]=queryArity(node,shift||format?2:1,format?3:shift||week||name?2:1);
  if(current)queryRequire(querySymbol(field)==='_','Transform the current field only');
  function english(value){
    if(value&&!(value.tag==='literal'&&value.value===null))
      queryRequire(['en','en-US','en-GB'].includes(queryWord(value)),'Use English month and weekday names');
  }
  if(format){
    let text=arg;
    if(arg.tag==='record'){
      queryRequire(arg.fields.every(([k])=>k==='Format'||k==='Culture'),'Use Format and Culture for date labels');
      const options=new Map(arg.fields);
      text=options.get('Format');english(options.get('Culture'));
    }
    english(culture);mode=queryMapped(queryNameFormats,queryWord(text));
  }else if(name)english(arg);
  else if(week&&arg&&!(arg.tag==='literal'&&arg.value===null)){
    count=arg.tag==='literal'?queryCount(arg):queryWeekStarts.findIndex(day=>'Day.'+day===querySymbol(arg));
    queryRequire(count>=0&&count<=6,'Use Day.Sunday through Day.Saturday');
  }else if(shift)count=queryCount(arg);
  queryRequire(queryDateOperations.has(mode)&&Math.abs(count)<=2958465,'Unsupported date operation or interval');
  return {op:'date',mode,count,fields:[current||queryField(field)],labels:current?[]:[output]};
}
function writeDateStep(step){
  const {fields,labels=[],mode,count=0}=step;
  queryRequire(queryDateOperations.has(mode)&&fields.length===1&&labels.length<=1,'Choose a date field');
  const arg=labels.length?mField(fields[0]):'_';
  let fn='Date.'+mode,option='';
  if([...queryNameFormats.values()].includes(mode)){
    fn='Date.ToText';option=', '+mQuoted(mInverse(queryNameFormats,mode))+', "en-US"';
  }else if(queryWeekModes.has(mode)){
    queryRequire(queryWeekStarts[count],'Choose the first weekday');option=', Day.'+queryWeekStarts[count];
  }else if(mode.startsWith('Add'))option=', '+count;
  const type=/^(StartOf|EndOf|Add)/.test(mode)?'date':mode.endsWith('Name')?'text':'number';
  return ['each '+fn+'('+arg+option+')','type '+type];
}

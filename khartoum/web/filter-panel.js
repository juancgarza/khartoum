"use strict";
function filterPanel(x=a.x,table=tableAt(x,a.y)){
  const prior=sheetFilters(table||current()).find(rule=>rule.x===x);
  const [,top,,bottom]=table?tableBody(table):current().autoFilter?
    [0,current().autoFilter[1]+1,0,current().autoFilter[3]]:[0,1,0,maxRows-1];
  const modes=[['values','Choose values'],...filterOperators,['empty','Is empty'],['filled','Is not empty'],
    ['top','Top items'],['bottom','Bottom items'],['topPercent','Top percent'],['bottomPercent','Bottom percent'],
    ['aboveAverage','Above average'],['belowAverage','Below average'],['dynamic','Relative date'],['dates','Date groups'],
    ['cellColor','Fill color'],['fontColor','Font color'],['icon','Conditional icon']];
  const mode=selectInput('Filter by',modes,prior?.dates?'dates':prior?.include?'values':prior?.op||(prior?'contains':'values'));
  const query=textInput('Search values'),criteria=textInput('Criteria',prior?.text||'');
  const options=new Map();
  const addValue=y=>{const value=valueAt(x,y);options.set(value,(options.get(value)||0)+1)};
  if(table){for(let y=top;y<=bottom;y++)addValue(y)}
  else for(const y of dataRows())if(y>=top&&y<=bottom)addValue(y);
  if(!options.size)throw Error('Enter some values below the header first.');
  const sorted=Array.from(options.keys()).sort((u,v)=>u.localeCompare(v,undefined,{numeric:true}));
  const selected=new Set(prior?.include||sorted);
  const list=element('div','filter-list'),count=element('small');
  function matching(){
    const q=query.value.trim().toLowerCase();
    return sorted.filter(v=>v.toLowerCase().includes(q));
  }
  function tally(){count.textContent=selected.size+' of '+sorted.length+' selected'}
  function renderList(){
    const rows=matching();
    list.replaceChildren();
    for(const v of rows.slice(0,500)){
      const {el,row}=checkBox(v||'(Blanks)',selected.has(v));
      el.onchange=()=>{if(el.checked)selected.add(v);else selected.delete(v);tally()};
      row.append(flexSpace(),element('small','',options.get(v)));list.append(row);
    }
    if(rows.length>500)list.append(element('small','','Showing 500 values. Search to narrow the list.'));
    if(!rows.length)list.append(element('small','','No matches'));
    tally();
  }
  function selectAll(value){
    for(const v of matching())if(value)selected.add(v);else selected.delete(v);
    renderList();
  }
  const choices=element('div','filter-choices');
  choices.append(query,group(action('Select all',()=>selectAll(true)),action('Clear',()=>selectAll(false)),flexSpace(),count),list);
  const combine=selectInput('Combine criteria',[['one','One condition'],['and','And'],['or','Or']],prior?.other?prior.or?'or':'and':'one');
  const operator=selectInput('Second condition',filterOperators,prior?.other?.op||'lte'),second=textInput('Second value',prior?.other?.text||'');
  const dateText=textInput('Date groups',prior?.dates?.map(p=>p.join('-')).join(', ')||'');
  const period=selectInput('Relative date',Object.entries(dynamicDateLabels),prior?.period||'thisMonth');
  const color=textInput('Filter color',prior?.color||'#e52c45','color');
  const icons=sortIcons(),icon=selectInput('Filter icon',icons,prior?.icon?prior.icon.family+':'+prior.icon.index:icons[0][0]);
  const sub=group(operator,second),hint=element('small');
  const conditional=()=>filterOperators.some(([key])=>key===mode.value);
  const refresh=()=>{
    const op=mode.value,rank=filterRanks.includes(op);
    criteria.hidden=!conditional()&&!rank;
    criteria.placeholder=rank?'10':'Criteria';
    choices.hidden=op!=='values';combine.hidden=!conditional();
    sub.hidden=!conditional()||combine.value==='one';
    color.hidden=op!=='cellColor'&&op!=='fontColor';icon.hidden=op!=='icon';
    period.hidden=op!=='dynamic';dateText.hidden=op!=='dates';
    hint.textContent=op==='dates'?'Enter years, months or days, for example 2025, 2026-02, 2026-03-14.':
      rank?'Ties at the cutoff are included.':
      ['matches','rejects'].includes(op)?'Use ? for one character, * for any number and ~ to escape.':'';
    hint.hidden=!hint.textContent;
  };
  query.oninput=renderList;mode.onchange=combine.onchange=refresh;
  const field=table?table.columns[x-table.range[0]].name:valueAt(x,top-1);
  const p=panel('Filter '+(field||'column '+col(x)),'Apply',()=>{
    const op=mode.value,text=criteria.value;
    let rule={op,text};
    if(op==='values'){
      if(!selected.size)throw Error('Select one or more values.');
      rule=sorted.every(v=>selected.has(v))?null:{include:[...selected]};
    }else if(filterRanks.includes(op)){
      const n=text?+text:10,max=op.endsWith('Percent')?100:500;
      if(!Number.isInteger(n)||n<1||n>max)throw Error('Choose a whole number from 1 to '+max+'.');
      rule.text=String(n);
    }else if(op==='dynamic')rule={op,period:period.value};
    else if(op==='dates'){
      const dates=dateText.value.split(',').map(raw=>{
        const parts=raw.trim().split('-').map(Number);
        const [y,m=1,d=1,h=0,min=0,sec=0]=parts;
        if(parts.length>6||!parts.every(Number.isInteger)||y<1900||y>9999||!Number.isFinite(excelDate(y+'-'+m+'-'+d))||
          h<0||h>23||min<0||min>59||sec<0||sec>59)throw Error('Use a valid year, month or day.');
        return parts;
      });
      rule={dates,include:prior?.dates?prior.include||[]:[]};
    }else if(op==='icon'){
      const [family,id]=icon.value.split(':');rule={op,icon:{family,index:+id}};
    }else if(op.endsWith('Color'))rule={op,color:color.value};
    else if(conditional()){
      if(!text)throw Error('Enter a value or choose Is empty.');
      if(combine.value!=='one'){
        if(!second.value)throw Error('Enter a second value.');
        rule.other={op:operator.value,text:second.value};rule.or=combine.value==='or';
      }
    }
    updateFilter(x,rule,table);
  });
  p.dialog.classList.add('filter-panel');
  if(table){
    const sort=dir=>{sortTable(table,x,dir);p.dialog.close()};
    p.content.append(group(action('Sort A → Z',()=>sort(1),'outline','ArrowDown'),action('Sort Z → A',()=>sort(-1),'outline','ArrowUp')));
  }
  const note=table?table.name+' · filters apply to rows '+(top+1)+'–'+(bottom+1)+'.':('Row '+top+' stays visible. Other column filters remain active.');
  p.content.append(mode,criteria,combine,sub,period,dateText,color,icon,hint,choices,element('small','',note));
  if(prior)p.footer.prepend(action('Remove filter',()=>{updateFilter(x,null,table);p.dialog.close()}));
  renderList();refresh();p.open(mode);
}

"use strict";
const formatLabels={general:'General',number:'Number',currency:'Currency',accounting:'Accounting',percent:'Percent',fraction:'Fraction',scientific:'Scientific',date:'Date',time:'Time',datetime:'Date and time',duration:'Duration'};
const errorsByValue={
  '#DIV/0!':'A formula divided by zero or a blank cell.',
  '#VALUE!':'One of the inputs has the wrong type.',
  '#N/A':'No matching value was found.',
  '#REF!':'A reference is invalid or its cell was deleted.',
  '#NAME?':'Check function and range names.',
  '#NUM!':'Check the numerical inputs to this calculation.',
  '#CIRC!':'The formula depends on its own result.',
  '#SPILL!':'Clear the cells that block the array result.',
  '#CALC!':'The calculation failed or produced an empty array.',
  '#N/IMPL!':'This function is not implemented by the calculation engine.',
};
function decimalFormat(st){
  if(st.numFmt)return st.numFmt;
  const fmt=st.format;
  const decimals=Number.isInteger(st.decimals)?st.decimals:2;
  const places=decimals?'.'+'0'.repeat(Math.min(14,Math.max(0,decimals))):'';
  return {
    number:'#,##0'+places,currency:'"$"#,##0'+places,
    accounting:'"$"#,##0'+places+';[Red]("$"#,##0'+places+');"-"',
    percent:'0'+places+'%',scientific:'0'+places+'E+00',fraction:'# ??/??',
    date:'yyyy-mm-dd',time:'hh:mm:ss',datetime:'yyyy-mm-dd hh:mm',
    duration:'[h]:mm:ss'
  }[fmt]||'';
}
function renderedValue(v,n,st){
  if(n==null)return v;
  if(!st.numFmt&&st.decimals==null){
    if(st.format==='currency')return money(n);
    if(st.format==='percent')return (n*100).toLocaleString('en-US',{maximumFractionDigits:3})+'%';
  }
  const pattern=decimalFormat(st);
  if(!pattern)return st.format==='general'?String(n):v;
  try{return Iron.SSF.format(pattern,n)}catch{return v}
}
function applyNumberFormat(name,pattern=''){
  format({format:name,numFmt:pattern,decimals:null});
}
function changeDecimals(direction){
  change(()=>visibleArea((x,y)=>{
    const st=current().styles[ref(x,y)]??={};
    const text=renderedValue(valueAt(x,y),numberAt(x,y),st);
    const places=st.decimals??text.match(/\.(\d+)/)?.[1].length??0;
    st.decimals=Math.min(14,Math.max(0,places+direction));st.numFmt='';
    if(!['currency','percent','scientific','accounting'].includes(st.format))st.format='number';
  }),true);
}
function customFormat(){
  const st=styleAt(a.x,a.y);
  const input=textInput('Format code',decimalFormat(st)||'#,##0.00;[Red](#,##0.00);"-"');
  input.maxLength=240;
  const preview=element('div','format-preview');
  const p=panel('Custom number format','Apply',()=>{
    if(!input.value.trim())throw Error('Enter a number format');
    Iron.SSF.format(input.value,123.456);
    applyNumberFormat('custom',input.value);
  });
  const examples=selectInput('Format examples',[['','Choose an example'],['#,##0.00;[Red](#,##0.00);"-"','Accounting'],['0.0%','Percentage'],['0.00E+00','Scientific'],['0.00" kg"','Weight in kg'],['"ID-"00000','ID with leading zeros'],['dddd, mmmm d, yyyy','Long date'],['[h]:mm:ss','Elapsed hours']]);
  const refresh=()=>{
    try{
      preview.textContent=Iron.SSF.format(input.value,numberAt(a.x,a.y)??1234.5);
      p.message.textContent='';p.ok.disabled=false;
    }catch{preview.textContent='';p.message.textContent='Check the format code.';p.ok.disabled=true}
  };
  examples.onchange=()=>{if(examples.value){input.value=examples.value;refresh()}};
  input.oninput=refresh;
  p.content.append(labelled('Format code',[input]),examples,labelled('Preview',[preview]));
  refresh();p.open(input);
}
function numberMenu(el){
  popup(el,[...Object.entries(formatLabels).map(([id,title])=>[title,()=>applyNumberFormat(id)]),['Custom format…',customFormat],['More decimal places',()=>changeDecimals(1)],['Fewer decimal places',()=>changeDecimals(-1)]]);
}
function formatMenu(el){
  popup(el,[
    ['Number format…',()=>numberMenu(el),'Hash'],['Conditional formatting…',()=>conditionalPanel(),'Palette'],
    ['Wrap text',toggle('wrap'),'WrapText'],['Strikethrough',toggle('strike'),'Strikethrough'],
    ['Vertical alignment…',()=>popup(el,['Top','Center','Bottom'].map(k=>[k,()=>format({vertical:k.toLowerCase()})])),'AlignVerticalJustifyCenter'],
    ['Borders…',()=>borderMenu(el),'Grid2X2'],
    [mergeAt(a.x,a.y)?'Unmerge cells':'Merge cells',mergeSelection,'Combine'],
    ['Clear formatting',clearFormatting,'Trash2']
  ]);
}
function borderMenu(el){
  const options={all:'All borders',outer:'Outer border',inner:'Inner borders',top:'Top border',bottom:'Bottom border',left:'Left border',right:'Right border',none:'No borders'};
  popup(el,Object.entries(options).map(([type,label])=>[label,()=>setBorders(type)]));
}
function setBorders(type){
  const [l,t,r,d]=rect();
  change(()=>visibleArea((x,y)=>{
    const st=current().styles[ref(x,y)]??={};
    delete st.border;
    const map=st.edges={};
    for(const [side,onEdge] of Object.entries({left:x===l,right:x===r,top:y===t,bottom:y===d})){
      if(type==='all'||type==='outer'&&onEdge||type==='inner'&&!onEdge||type===side&&onEdge)
        map[side]={style:'thin',color:'#697d75'};
    }
  }),true);
}
function edgeShadow(st){
  if(!st.edges)return st.border?'inset 0 0 0 1px #697d75':'';
  const shadows=[];
  for(const [side,edge] of Object.entries(st.edges)){
    const w=edge.style==='thick'?3:edge.style==='medium'||edge.style==='double'?2:1;
    const x=side==='left'?w:side==='right'?-w:0,y=side==='top'?w:side==='bottom'?-w:0;
    shadows.push('inset '+x+'px '+y+'px 0 '+(edge.color||'#697d75'));
  }
  return shadows.join(',');
}
function mergeSelection(){
  const s=current(),range=rect(),[l,t,r,d]=range;
  const touching=(s.merges||[]).filter(m=>overlap(range,m));
  if(touching.length){
    change(()=>s.merges=s.merges.filter(m=>!touching.includes(m)),true);return;
  }
  if(l===r&&t===d)throw Error('Select at least two cells to merge.');
  safeArea(...range);
  if(gridState.filters)throw Error('Clear filters before merging cells.');
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    if((x!==l||y!==t)&&(raw(x,y)||valueAt(x,y)))throw Error('Keep only the upper-left value or move the other data first.');
    if(model.getCellArrayStructure(book.index,y+1,x+1)!=='SingleCell')throw Error('Array results cannot be merged.');
  }
  change(()=>{
    (s.merges??=[]).push(range);
    a={x:l,y:t};b={...a};
  },true);
}
function mergeWindow(xs,ys){
  const merges=current().merges;
  if(!merges?.length)return [xs,ys,[]];
  const mounted=[];
  let xx,yy;
  for(const m of merges){
    const [l,t,r,d]=m;
    if(!xs.some(x=>x>=l&&x<=r)||!ys.some(y=>y>=t&&y<=d))continue;
    if(gridState.x.hidden(l)||gridState.y.hidden(t))continue;
    mounted.push(m);
    if(!gridState.byColumn.has(l)||!xs.includes(l))(xx??=new Set(xs)).add(l);
    if(!gridState.byRow.has(t)||!ys.includes(t))(yy??=new Set(ys)).add(t);
  }
  return [xx?[...xx].sort((a,b)=>a-b):xs,yy?[...yy].sort((a,b)=>a-b):ys,mounted];
}
function drawMerges(merges){
  for(const [l,t,r,d] of merges){
    const el=cell(l,t);if(!el)continue;
    const {x,y}=gridState;
    el.classList.add('merged');
    el.setAttribute('aria-colspan',r-l+1);el.setAttribute('aria-rowspan',d-t+1);
    el.style.width=x.start(r+1)-x.start(l)+'px';el.style.height=y.start(d+1)-y.start(t)+'px';
    for(const j of gridState.lines)if(j>=t&&j<=d){
      for(const i of gridState.columns)if(i>=l&&i<=r&&(i!==l||j!==t)){
        const other=cell(i,j);other.style.visibility='hidden';other.setAttribute('aria-hidden','true');
      }
    }
  }
}
function autoRowHeights(s,rh,axis=gridState.x){
  const heights={};
  const measure=(x,y,st)=>{
    if(s.heights?.[y])return;
    const text=valueAt(x,y);if(!text)return;
    const merge=mergeAt(x,y);
    const width=merge?axis.start(merge[2]+1)-axis.start(merge[0]):axis.size(x);
    let lines=0;
    for(const line of text.split('\n')){
      lines+=st.wrap?Math.max(1,Math.ceil((cellMeasure(line,st)-24)/(Math.max(5,width-22)))):1;
    }
    const h=Math.min(600,Math.ceil(lines*(+st.size||13)*1.4)+10);
    if(h>rh)heights[y]=Math.max(heights[y]||0,h);
  };
  for(const [addr,st] of Object.entries(s.styles)){
    if(st.wrap||+st.size>=16)measure(...position(addr),st);
  }
  for(const [x,y] of usedBounds().multiline)measure(x,y,styleAt(x,y));
  return {...heights,...s.heights};
}
function installFormatting(){
  const strike=tool('strike','Strikethrough','Strikethrough',toggle('strike'));
  $('underline').after(strike);
  const wrap=tool('wrap','Wrap text','WrapText',toggle('wrap'));
  const merge=tool('merge','Merge or unmerge cells','Combine',mergeSelection);
  $('border').after(wrap,merge);
  const decimals=tool('fewer','Decrease decimal places','DecimalsArrowLeft',()=>changeDecimals(-1));
  const more=tool('more','Increase decimal places','DecimalsArrowRight',()=>changeDecimals(1));
  const fmt=tool('formatSelect','Number format','',numberMenu);
  fmt.append('General');fmt.insertAdjacentHTML('beforeend',icon('ChevronDown'));
  $('percent').after(decimals,more,fmt);
  tool('quickfilter','Filter this column','ListFilter',()=>filterPanel());
  tool('quickfind','Find and replace','Search',()=>findCells());
}
function placeConditional(td,x,y,st){
  if(!current().rules?.some(item=>inRect(x,y,item.range)))return st;
  const {style,data_bar,icon:mark,rating}=model.getCellStyle(book.index,y+1,x+1);
  const result={...st};
  if(style.fill.color)result.bg=model.resolveColor(style.fill.color);
  const f=style.font;
  if(f.color)result.color=model.resolveColor(f.color);
  if(f.b)result.bold=true;if(f.i)result.italic=true;if(f.u)result.underline=true;if(f.strike)result.strike=true;
  if(data_bar){
    const start=data_bar.axis_position*100;
    const end=Math.max(0,Math.min(100,start+data_bar.value*100));
    const shade=model.resolveColor(data_bar.value>=0?data_bar.positive_color:data_bar.negative_color);
    const low=Math.min(start,end)+'%',high=Math.max(start,end)+'%';
    const tint='color-mix(in srgb,'+shade+' 48%,transparent)';
    result.bar='linear-gradient(to right,transparent '+low+', '+tint+' '+low+', '+tint+' '+high+', transparent '+high+')';
    if(data_bar.show_value===false)result.hideValue=true;
  }
  if(mark||rating){
    const item=mark||rating;
    const glyph={ArrowUp:'↑',ArrowRight:'→',ArrowDown:'↓',ArrowAngleUp:'↗',ArrowAngleDown:'↘',TriangleUp:'▲',TriangleDown:'▼',Star:'★',Heart:'♥',Cross:'✕',Check:'✓',Exclamation:'!',Flag:'⚑'};
    result.glyph=(glyph[item.icon]||'●').repeat(rating?Math.min(rating.count,10):1);
    result.glyphColor=model.resolveColor(item.color);
    if(item.show_value===false)result.hideValue=true;
  }
  return result;
}
const conditions=[
 ['GreaterThan','Greater than'],['LessThan','Less than'],['Equal','Equal to'],['NotEqual','Not equal to'],['Between','Between'],['NotBetween','Outside range'],
 ['Contains','Text contains'],['BeginsWith','Text starts with'],['EndsWith','Text ends with'],
 ['Blanks','Empty cells'],['NotBlanks','Nonempty cells'],['Errors','Errors'],['DuplicateValues','Duplicate values'],['UniqueValues','Unique values'],['AboveAverage','Above average'],['BelowAverage','Below average'],
 ['Top10','Top N values'],['Bottom10','Bottom N values'],['Formula','Custom formula'],['ColorScale','Color scale'],['DataBar','Data bars'],['IconSet','Traffic lights']
];
function conditionTitle(rule){
  const tag=rule.operator||rule.type;
  return (conditions.find(([k])=>k===tag)?.[1]||tag)+' '+(rule.formula||rule.value||rule.rank||'');
}
function conditionalPanel(editIndex=-1){
  const s=current(),prior=s.rules?.[editIndex],rule=prior?.rule;
  const range=textInput('Apply to range',selectionAddress(prior?.range??rect()));
  const kind=selectInput('Condition',conditions,rule?.operator||rule?.type||'GreaterThan');
  const first=textInput('Value',rule?.formula||rule?.value||rule?.rank||''),second=textInput('Second value',rule?.formula2||'');
  const fill=textInput('Fill color',rule?.format?.fill?.color||rule?.thresholds?.[0]?.color||rule?.positive_color||'#ceefe2','color');
  const ink=textInput('Text color',rule?.format?.font?.color||rule?.thresholds?.at(-1)?.color||rule?.negative_color||'#076149','color');
  const top=labelled('Fill',[fill]),bottom=labelled('Text',[ink]);
  const values=group(first,second),colors=group(top,bottom),styleBold=checkBox('Bold',!!rule?.format?.font?.b),stop=checkBox('Stop if true',!!rule?.stop_if_true);
  const flags=group(styleBold.row,stop.row);
  function refresh(){
    const k=kind.value;
    values.hidden=!['GreaterThan','LessThan','Equal','NotEqual','Between','NotBetween','Contains','BeginsWith','EndsWith','Top10','Bottom10','Formula'].includes(k);
    second.hidden=!['Between','NotBetween'].includes(k);
    first.placeholder=k==='Formula'?'=B2>AVERAGE($B$2:$B$20)':k.endsWith('10')?'Number of cells':'Value';
    top.firstChild.textContent=k==='ColorScale'?'Low':k==='DataBar'?'Positive':'Fill';
    bottom.firstChild.textContent=k==='ColorScale'?'High':k==='DataBar'?'Negative':'Text';
    flags.hidden=['DataBar','ColorScale','IconSet'].includes(k);
    colors.hidden=k==='IconSet';
  }
  kind.onchange=()=>{
    if(kind.value==='DataBar'){fill.value='#138967';ink.value='#db635e'}
    if(kind.value==='ColorScale'){fill.value='#fbe0b4';ink.value='#7fd4af'}
    refresh();
  };
  const p=panel('Conditional formatting',prior?'Update rule':'Add rule',()=>{
    const bounds=rangeOf(range.value);
    safeArea(...bounds);
    const k=kind.value,f=first.value.trim(),f2=second.value.trim();
    if(!values.hidden&&(!f||!second.hidden&&!f2))throw Error('Enter the values for this condition.');
    const item={type:k,format:{fill:{color:fill.value},font:{color:ink.value,b:styleBold.el.checked}},stop_if_true:stop.el.checked};
    if(['GreaterThan','LessThan','Equal','NotEqual','Between','NotBetween'].includes(k)){
      Object.assign(item,{type:'CellIs',operator:k,formula:f.replace(/^=/,''),formula2:second.hidden?null:f2.replace(/^=/,'')});
    }else if(['Contains','BeginsWith','EndsWith'].includes(k)){
      Object.assign(item,{type:'Text',operator:k,value:f});
    }else if(k==='Formula')item.formula=f.replace(/^=/,'');
    else if(['Top10','Bottom10'].includes(k)){
      if(!Number.isInteger(+f)||+f<1||+f>1000)throw Error('Use a number from 1 to 1,000.');
      item.rank=+f;item.percent=false;
    }else if(k==='ColorScale')item.thresholds=[{cfvo:'Min',color:fill.value},{cfvo:'Max',color:ink.value}];
    else if(k==='DataBar')Object.assign(item,{min:null,max:null,positive_color:fill.value,negative_color:ink.value,is_gradient:false,show_value:true});
    else if(k==='IconSet'){
      item.thresholds=['#cf4336','#e7a43c','#118d67'].map((color,i)=>({cfvo:{Percent:i*33},color,icon:'Circle',is_strict:false}));item.show_value=true;
    }
    if(flags.hidden){delete item.format;delete item.stop_if_true}
    change(()=>{
      const entry={range:bounds,rule:item};
      if(prior)s.rules[editIndex]=entry;else(s.rules??=[]).push(entry);
    });
  });
  p.content.append(labelled('Apply to range',[range]),labelled('Format cells when',[kind]),values,colors,flags);
  if(s.rules?.length){
    const list=element('div','rule-list');
    s.rules.forEach(({range,rule},i)=>{
      const item=action(conditionTitle(rule)+' · '+selectionAddress(range),()=>{p.dialog.close();conditionalPanel(i)},'rule-name');
      const remove=button('Remove rule','Trash2',()=>{change(()=>s.rules.splice(i,1));p.dialog.close()});
      remove.type='button';list.append(group(item,remove));
    });
    p.content.append(labelled('Rules on this sheet',[list]));
  }
  refresh();p.open(kind);
}

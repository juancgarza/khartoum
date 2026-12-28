"use strict";
const formatLabels={general:'General',number:'Number',currency:'Currency',accounting:'Accounting',percent:'Percent',fraction:'Fraction',scientific:'Scientific',date:'Date',time:'Time',datetime:'Date and time',duration:'Duration',text:'Text'};
const errorsByValue={
  '#DIV/0!':'A formula divided by zero or a blank cell.',
  '#BLOCKED!':'Review the source under Data → Text file sources, Connected formulas or Workbook pictures.',
  '#CONNECT!':'The source could not be loaded. Retry from Data → Connected formulas or Workbook pictures.',
  '#VALUE!':'One of the inputs has the wrong type.',
  '#FIELD!':'This value has no field with that name.',
  '#N/A':'No matching value was found.',
  '#REF!':'A reference is invalid or its cell was deleted.',
  '#NAME?':'Check function and range names.',
  '#NUM!':'Check the numerical inputs to this calculation.',
  '#CYCLE!':'The formula depends on its own result.',
  '#DEPTH!':'The formula exceeds the nesting limit.',
  '#SIZE!':'This array or calculation exceeds the worksheet limit.',
  '#PARSE!':'Check the formula syntax.',
  '#CIRC!':'The formula depends on its own result.',
  '#SPILL!':'The array cannot expand. Use Audit → Inspect spill to check the intended range.',
  '#CALC!':'The calculation failed or produced an empty array.',
  '#N/IMPL!':'This function is not implemented by the calculation engine.',
};
// An explicit cell format supersedes an entire row or column default.
// Copy before editing so a single-cell change cannot leak to adjacent cells.
function sheetCellStyle(s,x,y){
  return s.styles?.[ref(x,y)]||s.rowStyles?.[y]||s.columnStyles?.[x]||defaultCellFormat(s);
}
function editCellStyle(s,x,y){
  return s.styles[ref(x,y)]??=structuredClone(s.rowStyles?.[y]||s.columnStyles?.[x]||defaultCellFormat(s));
}
function typeAsText(x,y,s=current()){
  const st=sheetCellStyle(s,x,y);
  return st.numFmt?st.numFmt==='@':st.format==='text';
}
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
    duration:'[h]:mm:ss',text:'@'
  }[fmt]||'';
}
// The built-in percent format shows up to three decimals unless the
// operator picked a specific precision. Keep input, display and export in
// agreement even when the display omits trailing zeroes.
function displayPrecisionFormat(style){
  if(!style.numFmt&&style.format==='percent'&&style.decimals==null)return '0.###%';
  return decimalFormat(style);
}
function displayPrecisionBands(lines,i,{normal,rowStyles,columnStyles}){
  // Positions are relative to this sheet. An explicit General on a row
  // suppresses a column mask. A cell overrides both, including in a spill.
  const base=i*tabStride;
  let present=false;
  const emit=(offset,pattern)=>{
    if(pattern.length>1024)throw Error('Use a shorter number format with precision as displayed.');
    lines.push('ZQ'+(base+offset)+'\t'+packField(pattern));present=true;
  };
  const defaultMask=normal&&displayPrecisionFormat(normal);
  if(defaultMask)emit(0,defaultMask);
  for(const [x,st] of Object.entries(columnStyles||{}))emit(1+Number(x),displayPrecisionFormat(st));
  for(const [y,st] of Object.entries(rowStyles||{}))emit(maxCols+1+Number(y),displayPrecisionFormat(st));
  return present;
}
function renderedValue(v,n,st,date1904=book?.date1904){
  if(n==null)return v;
  if(!st.numFmt&&st.decimals==null){
    if(st.format==='currency')return money(n);
    if(st.format==='percent')return (n*100).toLocaleString('en-US',{maximumFractionDigits:3})+'%';
  }
  const pattern=decimalFormat(st);
  if(!pattern)return st.format==='general'?String(n):v;
  try{return worksheetNumber(pattern,n,date1904)}catch{return v}
}
// The formatter returns a text template, never code. Insert text with
// an ordinary join so dollar signs and formula-looking labels are literal.
function formattedLabel(text,style){
  const mask=style.numFmt;
  if(!mask||mask==='@'||!/[;@]/.test(mask))return text;
  const part=bloodFormat(mask,0,2);
  if(!part||part.text==='\0')return text;
  const pieces=part.text.split('\0');
  if((pieces.length-1)*text.length+part.text.length>1048576)return text;
  return pieces.join(text);
}
function formatInk(style,value,isText=false){
  if(style.conditionalInk)return style.color;
  const mask=decimalFormat(style);
  if(!mask?.includes('[')||value==null&&!isText)return '';
  const color=bloodFormat(mask,value??0,isText?2:book.date1904?1:0)?.color;
  if(!color)return '';
  // Named colors are fixed. Color 1..56 refers to workbook slots 8..63.
  const rgb=color>56?defaultIndexedColors[color-57]:
    book.indexedColors?.[color+7]||defaultIndexedColors[color+7];
  return rgb?'#'+rgb:'';
}
function visualStyle(x,y,base){
  const style=current().rules?.length?conditionalStyle(x,y,base):base;
  if(!style.numFmt?.includes('['))return style;
  const cell=model.getCell(book.index,y+1,x+1);
  const color=formatInk(style,cell?.type===1?+cell.text:null,cell?.type===2);
  return color?{...style,color}:style;
}
function applyNumberFormat(name,pattern=''){
  format({format:name,numFmt:pattern,decimals:null});
}
function changeDecimals(direction){
  changeSheets(()=>updateSelectionStyles((st,x,y,heading)=>{
    const text=heading?'':renderedValue(valueAt(x,y),numberAt(x,y),st);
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
    worksheetNumber(input.value,123.456,false);
    applyNumberFormat('custom',input.value);
  });
  const examples=selectInput('Format examples',[['','Choose an example'],['#,##0.00;[Red](#,##0.00);"-"','Accounting'],['0.0%','Percentage'],['0.00E+00','Scientific'],['0.00" kg"','Weight in kg'],['"ID-"00000','ID with leading zeros'],['dddd, mmmm d, yyyy','Long date'],['[h]:mm:ss','Elapsed hours']]);
  const refresh=()=>{
    try{
      const style={numFmt:input.value},value=numberAt(a.x,a.y),example=value??1234.5;
      const label=model.getCellType(book.index,a.y+1,a.x+1)===2&&/[;@]/.test(input.value);
      const numeric=worksheetNumber(input.value,example);
      const text=label?formattedLabel(valueAt(a.x,a.y),style):numeric;
      preview.textContent=text;
      preview.style.color=displayColor(formatInk(style,example,label),'');
      preview.title=text===''?'Hidden by this format':'';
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
    ['Format cells…',()=>formatCellsDialog(),'Grid2X2'],
    ['Cell styles…',cellStyleGallery,'Palette'],
    ['Alignment…',()=>formatCellsDialog('Alignment'),'AlignCenter'],
    ['Number format…',()=>numberMenu(el),'Hash'],['Conditional formatting…',()=>conditionalPanel(),'Palette'],
    [formatBrush?'Stop Format Painter':'Format Painter',()=>startPainter(),'PaintRoller'],
    ['Rich text…',()=>richEditor(),'TextCursorInput'],
    ['Phonetic guide…',phoneticPanel,'BookOpen'],
    ...(sheetProtected(current())?[]:[['Cell protection…',cellProtectionPanel,'Lock']]),
    ...protectionItems(),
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
  const [l,t,r,d]=selectionLimits();
  changeSheets(()=>updateSelectionStyles((st,x,y)=>{
    delete st.border;
    const map=st.edges={};
    const edges=activeAreas()?{left:!selectedCell(x-1,y),right:!selectedCell(x+1,y),top:!selectedCell(x,y-1),bottom:!selectedCell(x,y+1)}:
      {left:x===l,right:x===r,top:y===t,bottom:y===d};
    for(const [side,onEdge] of Object.entries(edges)){
      if(type==='all'||type==='outer'&&onEdge||type==='inner'&&!onEdge||type===side&&onEdge)
        map[side]={style:'thin',color:'#697d75'};
    }
    if(!Object.keys(map).length)delete st.edges;
  },{boundary:!['all','none'].includes(type)}),true);
}
function edgeShadow(st){
  if(!st.edges)return st.border?'inset 0 0 0 1px #697d75':'';
  const shadows=[];
  for(const [side,edge] of Object.entries(st.edges)){
    if(!edge||decoratedStroke(side,edge))continue;
    const w=edge.style==='thick'?3:edge.style==='medium'||edge.style==='double'?2:1;
    const x=side==='left'?w:side==='right'?-w:0,y=side==='top'?w:side==='bottom'?-w:0;
    shadows.push('inset '+x+'px '+y+'px 0 '+(edge.color||'#697d75'));
  }
  return shadows.join(',');
}
function mergeSelection(){
  requireRectangle();
  const s=current(),range=rect(),[l,t,r,d]=range;
  const touching=(s.merges||[]).filter(m=>overlap(range,m));
  if(touching.length){
    change(()=>s.merges=s.merges.filter(m=>!touching.includes(m)));return;
  }
  if(l===r&&t===d)throw Error('Select at least two cells to merge.');
  safeArea(...range);
  if(activeFilters().length)throw Error('Clear filters before merging cells.');
  if(s.whatIf?.some(p=>overlap(p.range,range)))throw Error('Convert the data table to values before merging cells.');
  if(current().tables?.some(t=>overlap(t.range,rect())))throw Error('Convert the table to a range before merging cells.');
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    if((x!==l||y!==t)&&(raw(x,y)||valueAt(x,y)))throw Error('Keep only the upper-left value or move the other data first.');
    if(model.getCellArrayStructure(book.index,y+1,x+1)!=='SingleCell')throw Error('Array results cannot be merged.');
  }
  change(()=>{
    (s.merges??=[]).push(range);
    a={x:l,y:t};b={...a};
  });
}
function mergeWindow(xs,ys,g){
  const merges=current().merges;
  if(!merges?.length)return [xs,ys,[]];
  const mounted=[];
  let xx,yy;
  for(const m of merges){
    const [l,t,r,d]=m;
    if(!xs.some(x=>x>=l&&x<=r)||!ys.some(y=>y>=t&&y<=d))continue;
    if(g.x.hidden(l)||g.y.hidden(t))continue;
    mounted.push(m);
    if(!g.byColumn.has(l)||!xs.includes(l))(xx??=new Set(xs)).add(l);
    if(!g.byRow.has(t)||!ys.includes(t))(yy??=new Set(ys)).add(t);
  }
  return [xx?[...xx].sort((a,b)=>a-b):xs,yy?[...yy].sort((a,b)=>a-b):ys,mounted];
}
function drawMerges(merges,g){
  for(const [l,t,r,d] of merges){
    const el=cell(l,t,g);if(!el)continue;
    const {x,y}=g;
    el.classList.add('merged');
    el.setAttribute('aria-colspan',r-l+1);el.setAttribute('aria-rowspan',d-t+1);
    el.style.width=x.start(r+1)-x.start(l)+'px';el.style.height=y.start(d+1)-y.start(t)+'px';
    for(const j of g.lines)if(j>=t&&j<=d){
      for(const i of g.columns)if(i>=l&&i<=r&&(i!==l||j!==t)){
        const other=cell(i,j,g);other.style.visibility='hidden';other.setAttribute('aria-hidden','true');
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
    const display=st.rotation?renderedValue(text,numberAt(x,y,text),st):text;
    const h=Math.min(600,alignedDimensions(display,st,width).height);
    if(h>rh)heights[y]=Math.max(heights[y]||0,h);
  };
  for(const [addr,st] of Object.entries(s.styles)){
    if(st.wrap||st.rotation||+st.size>=16)measure(...position(addr),st);
  }
  for(const [x,y] of usedBounds().multiline)measure(x,y,styleAt(x,y));
  for(const [addr,runs] of Object.entries(s.runs||{})){
    const [x,y]=position(addr),st=styleAt(x,y);
    const size=runs.reduce((max,r)=>Math.max(max,r.style.size||0),st.size||13);
    if(st.wrap||st.rotation||size>=16)measure(x,y,{...st,size});
  }
  return {...heights,...s.heights};
}
function installFormatting(){
  installPainter();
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
  if(!current().rules?.some(item=>conditionalContains(item,x,y)))return st;
  return conditionalStyle(x,y,st);
}

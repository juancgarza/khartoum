"use strict";
function formatNumberInput(name,value,min,max,step=1){
  const input=textInput(name,value,'number');
  Object.assign(input,{min,max,step,required:true});
  return input;
}
const numberExamples=[
  ['#,##0.00','1,234.56'],['0.00%','12.34%'],['0.00E+00','1.23E+03'],['# ??/??','2 1/4'],
  ['"ID-"00000','ID-00042'],['00000-0000','Postal code'],['[<=9999999]###-####;(###) ###-####','Phone number'],
  ['0.0,,"M"','Millions'],['0.00" kg"','Weight'],['yyyy-mm-dd','ISO date'],['dddd, mmmm d, yyyy','Long date'],
  ['h:mm AM/PM','12-hour time'],['[h]:mm:ss','Elapsed hours'],['[ss].00','Elapsed seconds'],
  ['#,##0.00;[Red](#,##0.00);"-"','Accounting with a dash'],
  ['[Blue]0;[Red](0);"-";"ID-"@','Signed amounts and text IDs'],
  ['0.00;-0.00;;@','Hide zero values'],[';;;','Hide numbers and text']
];
function numberFields({base,page,update}){
  const body=page('Number');
  const category=selectInput('Category',[...Object.entries(formatLabels),['custom','Custom']],
    base.numFmt==='@'?'text':base.numFmt?'custom':base.format||'general');
  if(!category.value)category.value='general';
  const decimals=formatNumberInput('Decimal places',base.decimals??2,0,14);
  const code=textInput('Format code',decimalFormat(base)||'General');
  code.maxLength=255;code.spellcheck=false;code.classList.add('cell-code');
  const example=selectInput('Examples',[['','Choose an example'],...numberExamples]);
  const set=()=>{
    const format=category.value,custom=format==='custom';
    decimals.disabled=!['currency','number','percent','accounting','scientific'].includes(format);
    const st={format,decimals:decimals.disabled?null:+decimals.value,numFmt:custom?code.value:format==='text'?'@':''};
    if(!custom)code.value=decimalFormat(st)||'General';
    update(st);
  };
  decimals.disabled=!['currency','number','percent','accounting','scientific'].includes(category.value);
  category.onchange=set;decimals.oninput=set;
  code.oninput=()=>{category.value='custom';example.value='';set()};
  example.onchange=()=>{if(example.value){category.value='custom';code.value=example.value;set()}};
  body.append(group(labelled('Category',[category]),labelled('Decimal places',[decimals])),
    labelled('Format code',[code]),labelled('Examples',[example]),
    element('small','','Use 0 for required digits, # for optional digits and ? for alignment. Put units or labels in double quotes.'));
}
function alignmentFields({base,page,update}){
  const body=page('Alignment');
  const horizontal=selectInput('Horizontal',textAlignments,base.align||'');
  const vertical=selectInput('Vertical',verticalAlignments,base.vertical||'center');
  const indent=formatNumberInput('Indent',base.indent||0,0,255);
  const order=selectInput('Reading order',[['','Context'],['ltr','Left to right'],['rtl','Right to left']],base.direction||'');
  const stacked=checkBox('Vertical text',base.rotation===255);
  const wrap=checkBox('Wrap text',!!base.wrap),shrink=checkBox('Shrink to fit',!!base.shrink);
  const angle=formatNumberInput('Degrees',stacked.el.checked?0:base.rotation||0,-90,90);
  const slider=textInput('Orientation',angle.value,'range');slider.min=-90;slider.max=90;
  const turn=value=>{
    if(Number.isFinite(value)&&Math.abs(value)<=90){slider.value=value;update({rotation:value||null})}
  };
  angle.oninput=()=>turn(angle.valueAsNumber);
  slider.oninput=()=>{angle.value=slider.value;turn(+slider.value)};
  for(const el of [angle,slider])el.disabled=stacked.el.checked;
  stacked.el.onchange=()=>{
    angle.disabled=slider.disabled=stacked.el.checked;
    update({rotation:stacked.el.checked?255:+angle.value||null});
  };
  wrap.el.onchange=()=>{
    if(wrap.el.checked)shrink.el.checked=false;
    update({wrap:wrap.el.checked,shrink:shrink.el.checked});
  };
  shrink.el.onchange=()=>{
    if(shrink.el.checked)wrap.el.checked=false;
    update({shrink:shrink.el.checked,wrap:wrap.el.checked});
  };
  horizontal.onchange=()=>update({align:horizontal.value});
  vertical.onchange=()=>update({vertical:vertical.value});
  indent.oninput=()=>{
    if(+indent.value&&!['left','right','distributed'].includes(horizontal.value)){
      horizontal.value='left';update({align:'left'});
    }
    update({indent:+indent.value||null});
  };
  order.onchange=()=>update({direction:order.value});
  const angles=group(slider,angle,element('small','','°'));angles.classList.add('angles');
  body.append(group(labelled('Horizontal',[horizontal]),labelled('Vertical',[vertical])),
    group(labelled('Reading order',[order]),labelled('Indent',[indent])),
    labelled('Orientation',[angles]),group(wrap.row,shrink.row,stacked.row),
    element('small','','Positive angles tilt up. Vertical text stacks characters. Center across selection keeps each cell separate.'));
}
const formatSwatches=['#161617','#414145','#84948e','#dce4e2','#f5f2eb','#ffffff',
  '#4c1921','#941c36','#e4193a','#ff5067','#ff9e9e','#fff0c5',
  '#402e1c','#986335','#e98632','#ffcc83','#ffdf9a','#fdf4df',
  '#15251e','#084132','#236452','#2ab488','#85d9b9','#e0f5eb',
  '#112441','#19325c','#4664ab','#688bd6','#9ebceb','#dce9fe'];
function styleColor(name,value,onchange,clear=''){
  const input=textInput(name,/^#[0-9a-f]{6}$/i.test(value)?value:'#ff5067','color');
  const row=group(input),swatches=element('div','cell-swatches');
  for(const color of formatSwatches){
    const btn=button(name+' '+color,'',()=>{input.value=color;pick(color)});
    btn.type='button';btn.style.backgroundColor=color;btn.dataset.color=color;
    swatches.append(btn);
  }
  function select(value){
    for(const el of swatches.children)el.setAttribute('aria-pressed',String(value?.toLowerCase()===el.dataset.color));
    input.classList.toggle('no-color',!value);
  }
  function pick(value){select(value);onchange(value)}
  select(value);
  input.oninput=()=>pick(input.value);
  row.append(swatches);
  if(clear)row.append(action(clear,()=>pick(null),'outline'));
  row.classList.add('color-options');
  return labelled(name,[row]);
}
function fontFields({base,page,update}){
  const body=page('Font');
  const fonts=[...new Set(['',...Array.from($('font').options,o=>o.value),base.font,'Calibri','Aptos','Cambria','Times New Roman','Courier New','Tahoma','Trebuchet MS'].filter(v=>v!=null))];
  const font=selectInput('Font family',fonts.map(f=>[f,f||'Workbook default']),base.font||'');
  const size=formatNumberInput('Font size',base.size||13,1,409,.5);
  const bold=checkBox('Bold',!!base.bold),italic=checkBox('Italic',!!base.italic),strike=checkBox('Strikethrough',!!base.strike);
  const underline=selectInput('Underline',[['','None'],['single','Single'],['double','Double'],['singleAccounting','Single accounting'],
    ['doubleAccounting','Double accounting']],base.underline===true?'single':base.underline||'');
  font.onchange=()=>update({font:font.value});
  size.oninput=()=>update({size:+size.value});
  underline.onchange=()=>update({underline:underline.value==='single'?true:underline.value||null});
  for(const [key,input] of Object.entries({bold,italic,strike}))input.el.onchange=()=>update({[key]:input.el.checked});
  body.append(group(labelled('Font family',[font]),labelled('Size',[size])),
    group(bold.row,italic.row,strike.row),labelled('Underline',[underline]),
    styleColor('Text color',base.color,color=>update({color}),'Automatic'));
}
function fillFields({base,page,update}){
  const body=page('Fill');
  const pattern=selectInput('Pattern',fillPatterns,base.fillPattern||'');
  const fg=styleColor('Pattern color',base.patternColor||'#000000',patternColor=>update({patternColor}));
  const bg=styleColor('Background color',base.bg,color=>{
    if(!color){pattern.value='';pattern.onchange()}
    update({bg:color});
  },'No fill');
  pattern.onchange=()=>{fg.hidden=!pattern.value;update({fillPattern:pattern.value})};
  fg.hidden=!pattern.value;
  body.append(bg,labelled('Pattern',[pattern]),fg);
}
function borderFields({base,page},update){
  const body=page('Border');
  const edge=Object.values(base.edges||{}).find(Boolean);
  const stroke={style:edge?.style||'thin',color:edge?.color||'#697d75'};
  const select=selectInput('Line style',lineStyles,stroke.style);
  const opts=[['none','No border'],['outside','Outline'],['inside','Inside'],['all','All borders'],['custom','Individual sides']];
  const preset=selectInput('Border placement',[['','Choose borders'],...opts]);
  const sides={},choices=element('div','cell-sides');
  const changed=()=>{if(preset.value)update({preset:preset.value,sides,stroke});else update(null)};
  for(const [key,label] of Object.entries({left:'Left',top:'Top',right:'Right',bottom:'Bottom',down:'Diagonal ↘',up:'Diagonal ↗'})){
    const checked=['up','down'].includes(key)?base.edges?.diagonal?.[key]:base.edges?.[key]||base.border;
    const input=checkBox(label,!!checked);sides[key]=input.el.checked;
    input.el.onchange=()=>{sides[key]=input.el.checked;preset.value='custom';changed()};
    choices.append(input.row);
  }
  preset.onchange=changed;
  select.onchange=()=>{stroke.style=select.value;if(!preset.value)preset.value='outside';changed()};
  const color=styleColor('Line color',stroke.color,value=>{stroke.color=value;if(!preset.value)preset.value='outside';changed()});
  body.append(group(labelled('Border placement',[preset]),labelled('Line style',[select])),color,choices,
    element('small','','Choose Outline for the outside of the selection. Individual sides apply to each selected cell.'));
}

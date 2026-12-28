"use strict";
const conditionComparisons=[
  ['GreaterThan','Greater than'],['GreaterThanOrEqual','Greater than or equal to'],['LessThan','Less than'],
  ['LessThanOrEqual','Less than or equal to'],['Equal','Equal to'],['NotEqual','Not equal to'],['Between','Between'],['NotBetween','Outside range']
];
const conditions=[
  ...conditionComparisons,['DataBar','Data bars'],['ColorScale','Color scale'],['IconSet','Icon sets'],
  ['Contains','Text contains'],['NotContains','Text does not contain'],['BeginsWith','Text starts with'],['EndsWith','Text ends with'],
  ['Blanks','Empty cells'],['NotBlanks','Nonempty cells'],['Errors','Errors'],['NotErrors','No errors'],['TimePeriod','A date occurring'],
  ['DuplicateValues','Duplicate values'],['UniqueValues','Unique values'],['AboveAverage','Above average'],['BelowAverage','Below average'],
  ['Top10','Top N values'],['Bottom10','Bottom N values'],['Formula','Custom formula']
];
function conditionTitle(rule){
  if(rule.type==='IconSet')return rule.custom?'Custom icons':iconFamilies[rule.family]||'Traffic lights';
  if(rule.type==='TimePeriod')return timePeriods[rule.period];
  const tag=rule.operator||rule.type;
  const title=conditions.find(([k])=>k===tag)?.[1]||tag;
  const value=rule.formula?localExpression(rule.formula):rule.value||rule.rank;
  return title+(value?' '+value+(rule.percent?'%':''):'');
}
function valueRuleControls(host,k,r={}){
  const comparison=conditionComparisons.some(([v])=>k===v),text=Object.hasOwn(textKinds,k);
  const ranked=k.endsWith('10'),average=k.endsWith('Average');
  const first=textInput('Value',r.formula?localExpression(r.formula):r.value??r.rank??(ranked?'10':''));
  const second=textInput('Second value',localExpression(r.formula2||'')),pair=k==='Between'||k==='NotBetween';
  const percent=checkBox('Percent',!!r.percent),equal=checkBox('Include equal',!!r.equalAverage);
  const deviation=selectInput('Standard deviations',[[0,'Average'],[1,'1 standard deviation'],[2,'2 standard deviations'],[3,'3 standard deviations']],r.stdDev||0);
  const period=selectInput('Time period',Object.entries(timePeriods),r.period||'today');
  if(k==='Formula')first.placeholder=localFormula('=B2>AVERAGE($B$2:$B$20)');
  if(ranked)host.append(group(first,percent.row));
  if(average)host.append(group(deviation,equal.row));
  if(k==='TimePeriod')host.append(period);
  if(comparison||text||k==='Formula')host.append(pair?group(first,second):first);
  const fmt=r.format,font=fmt?.font||{};
  const fill=textInput('Fill color',fmt?.fill?.color||'#ceefe2','color');
  const ink=textInput('Text color',font.color||'#076149','color');
  const useFill=checkBox('Fill',!fmt||!!fmt.fill?.color),useInk=checkBox('Text',!fmt||!!font.color);
  const bold=checkBox('Bold',font.b),italic=checkBox('Italic',font.i);
  const underline=checkBox('Underline',font.u),strike=checkBox('Strike',font.strike);
  const number=textInput('Number format',fmt?.numFmt||'');
  number.placeholder='0.00" kg"';
  const stop=checkBox('Stop if true',!!r.stop_if_true);
  const sample=element('div','condition-preview','Aa 123');
  function update(){
    fill.disabled=!useFill.el.checked;ink.disabled=!useInk.el.checked;
    Object.assign(sample.style,{backgroundColor:fill.disabled?'':fill.value,color:ink.disabled?'':ink.value,
      fontWeight:bold.el.checked?'bold':'',fontStyle:italic.el.checked?'italic':'',
      textDecoration:[underline.el.checked?'underline':'',strike.el.checked?'line-through':''].join(' ')});
  }
  const more=element('details','condition-extra');
  more.append(element('summary','','More formatting'),group(underline.row,strike.row),labelled('Number format',[number]));
  more.open=!!number.value||!!font.u||!!font.strike;
  const swatches=group(useFill.row,fill,useInk.row,ink,sample);swatches.classList.add('rule-palette');
  const toggles=group(bold.row,italic.row,stop.row);toggles.classList.add('rule-flags');
  host.append(swatches,toggles,more);host.addEventListener('input',update);update();
  return ()=>{
    const f=savedExpression(first.value),f2=savedExpression(second.value);
    if((comparison||k==='Formula')&&(!f||pair&&!f2)||text&&!first.value)throw Error('Enter the values for this condition.');
    const format={font:{b:bold.el.checked,i:italic.el.checked,u:underline.el.checked,strike:strike.el.checked}};
    if(!fill.disabled)format.fill={color:fill.value};
    if(!ink.disabled)format.font.color=ink.value;
    if(number.value.trim())format.numFmt=number.value.trim();
    const item={type:k,format,stop_if_true:stop.el.checked};
    if(comparison)Object.assign(item,{type:'CellIs',operator:k,formula:f,formula2:pair?f2:null});
    if(text)Object.assign(item,{type:'Text',operator:k,value:first.value});
    if(k==='Formula')item.formula=f;
    if(k==='TimePeriod')item.period=period.value;
    if(average)Object.assign(item,{stdDev:+deviation.value,equalAverage:equal.el.checked});
    if(ranked){
      const max=percent.el.checked?100:1000;
      if(!Number.isInteger(+f)||+f<1||+f>max)throw Error('Enter a whole number from 1 to '+max+'.');
      Object.assign(item,{rank:+f,percent:percent.el.checked});
    }
    return item;
  };
}
function conditionalPanel(editIndex=-1){
  const prior=current().rules?.[editIndex],original=prior?.rule;
  const areas=item=>conditionalAreas(item).map(storedAddress).join(', ');
  const range=textInput('Apply to range',prior?areas(prior):areaListText());
  const initial=original?.operator||original?.type||'GreaterThan';
  const kind=selectInput('Condition',conditions,initial),controls=element('div','condition-fields');
  let read;
  function refresh(){
    const host=element('div','condition-fields'),k=kind.value;
    const existing=initial===k?original:undefined;
    read=k==='DataBar'?barControls(host,existing):k==='ColorScale'?scaleControls(host,existing):
      k==='IconSet'?iconSetControls(host,existing):valueRuleControls(host,k,
        ['ColorScale','DataBar','IconSet'].includes(initial)?undefined:original);
    controls.replaceChildren(host);
  }
  kind.onchange=refresh;
  const p=panel('Conditional formatting',prior?'Update rule':'Add rule',()=>{
    const [bounds,...also]=range.value.trim().split(/\s*,\s*|\s+/).map(storedArea);
    const entry={range:bounds,rule:read()};
    if(also.length)entry.also=also;
    change(()=>{
      if(prior)current().rules[editIndex]=entry;
      else(current().rules??=[]).push(entry);
    });
  });
  p.dialog.classList.add('condition-panel');
  const tip=element('small','range-hint','Separate ranges with commas to share thresholds.');
  p.content.append(group(labelled('Apply to range',[range]),labelled('Format cells when',[kind])),tip,controls);
  const list=element('div','rule-list');
  function draw(){
    list.replaceChildren();
    const rules=current().rules;
    for(let i=rules.length-1;i>=0;i--){
      const entry=rules[i],title=conditionTitle(entry.rule)+' · '+areas(entry);
      const name=action(title,()=>{p.dialog.close();conditionalPanel(i)},'rule-name');
      if(i===editIndex)name.setAttribute('aria-current','true');
      const move=delta=>{
        change(()=>{
          const rows=current().rules;
          [rows[i],rows[i+delta]]=[rows[i+delta],rows[i]];
        });
        if(editIndex===i)editIndex+=delta;else if(editIndex===i+delta)editIndex-=delta;
        draw();
      };
      const up=button('Raise rule priority','ArrowUp',()=>move(1)),down=button('Lower rule priority','ArrowDown',()=>move(-1));
      up.disabled=i===rules.length-1;down.disabled=i===0;
      const remove=button('Remove rule','Trash2',()=>{
        change(()=>current().rules.splice(i,1));
        if(i===editIndex){p.dialog.close();return}
        if(i<editIndex)editIndex--;
        draw();
      });
      remove.type=up.type=down.type='button';list.append(group(name,up,down,remove));
    }
    list.parentNode.hidden=!rules.length;
  }
  if(current().rules?.length){
    p.content.append(labelled('Rules on this sheet · highest priority first',[list]));
    draw();
  }
  refresh();p.open(kind);
}

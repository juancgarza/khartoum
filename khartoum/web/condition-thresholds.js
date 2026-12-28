"use strict";
// Controls share the same threshold model as the worksheet and XLSX parts.
// Only extreme scale stops and bars can use an automatic limit.
function cutoffControl(label,value,edge='',bar=false){
  const options=[['Num','Number'],['Percent','Percent'],['Percentile','Percentile'],['Formula','Formula']];
  if(edge){
    options.unshift([edge,edge==='Min'?'Lowest value':'Highest value']);
    if(bar)options.unshift(['Auto'+edge,'Automatic']);
  }
  const [key,initial]=typeof value==='string'?[value,'']:value.Formula?[value.unit||'Formula','='+localExpression(value.Formula)]:Object.entries(value)[0];
  const kind=selectInput(label+' type',options,key),field=textInput(label+' value',showEntryNumber(String(initial)));
  function update(){
    const auto=['Min','Max','AutoMin','AutoMax'].includes(kind.value);
    field.disabled=auto;field.hidden=auto;
    field.placeholder=kind.value==='Formula'?'=$G$2':kind.value==='Num'?'Value':'0–100';
  }
  kind.onchange=update;update();
  const row=group(kind,field);
  row.classList.add('cutoff');
  function read(){
    const k=kind.value,text=numberEntry(field.value.trim());
    if(field.disabled)return k;
    const formula=k==='Formula'||text.startsWith('='),expr=savedExpression(text);
    if(!expr)throw Error('Enter a value for '+label.toLowerCase()+'.');
    if(formula)return k==='Formula'?{Formula:expr}:{Formula:expr,unit:k};
    if(!Number.isFinite(+text))throw Error('Enter a number or a formula starting with =.');
    if(k!=='Num'&&(+text<0||+text>100))throw Error('Percentages and percentiles must be from 0 to 100.');
    return {[k]:+text};
  }
  return {row,read};
}
function checkCutoffOrder(limits){
  for(let j=1;j<limits.length;j++){
    const prev=limits[j-1],v=limits[j];
    if(['Num','Percent','Percentile'].some(k=>prev[k]>v[k]))throw Error('Thresholds must run from low to high.');
  }
}
function scaleControls(container,rule){
  const stops=rule?.thresholds||[],three=checkBox('Include midpoint',stops.length!==2);
  const controls=[],sample=element('div','scale-sample');
  for(const [i,[label,val,initial]] of [
    ['Minimum','Min','#ef626a'],['Midpoint',{Percentile:50},'#ffe393'],['Maximum','Max','#5ac499']
  ].entries()){
    const saved=i===2?stops.at(-1):i===1&&stops.length===2?null:stops[i];
    const cutoff=cutoffControl(label,saved?.cfvo??val,typeof val==='string'?val:'');
    const color=textInput(label+' color',saved?.color||initial,'color');
    cutoff.row.append(color);
    const wrapper=labelled(label,[cutoff.row]);
    color.oninput=update;
    controls.push({wrapper,cutoff,color});
  }
  function update(){
    controls[1].wrapper.hidden=!three.el.checked;
    const colors=controls.filter(c=>!c.wrapper.hidden).map(c=>c.color.value);
    sample.style.background='linear-gradient(to right,'+colors.join(',')+')';
  }
  three.el.onchange=update;update();
  container.append(sample,three.row,...controls.map(c=>c.wrapper));
  return ()=>{
    const thresholds=controls.filter(c=>!c.wrapper.hidden).map(c=>({cfvo:c.cutoff.read(),color:c.color.value}));
    checkCutoffOrder(thresholds.map(t=>t.cfvo));
    return {type:'ColorScale',thresholds};
  };
}
function barControls(container,r={}){
  const low=cutoffControl('Minimum',r.min||'AutoMin','Min',true),high=cutoffControl('Maximum',r.max||'AutoMax','Max',true);
  const pos=textInput('Positive color',r.positive_color||'#148563','color');
  const neg=textInput('Negative color',r.negative_color||'#d94257','color');
  const axisColor=textInput('Axis color',r.axisColor||'#797c89','color');
  const borderPos=textInput('Positive border',r.positiveBorder||pos.value,'color');
  const borderNeg=textInput('Negative border',r.negativeBorder||neg.value,'color');
  const axis=selectInput('Axis position',[['automatic','Automatic'],['middle','Center'],['none','No axis']],r.axis||'automatic');
  const direction=selectInput('Bar direction',[['context','Context'],['leftToRight','Left to right'],['rightToLeft','Right to left']],r.direction||'context');
  const hide=checkBox('Bar only',r.show_value===false),gradient=checkBox('Gradient',!!r.is_gradient),border=checkBox('Border',!!r.border);
  const same=checkBox('Same fill for negatives',r.sameNegative),sameEdge=checkBox('Same border',r.sameBorder);
  const minLength=textInput('Shortest bar',r.minLength??0),maxLength=textInput('Longest bar',r.maxLength??100);
  const swatches=group(labelled('Positive',[pos]),labelled('Negative',[neg]),labelled('Axis',[axisColor]));
  const borders=group(labelled('Positive border',[borderPos]),labelled('Negative border',[borderNeg]));
  const details=element('details','condition-extra'),sample=element('div','bar-sample');
  details.append(element('summary','','Bar lengths and negative colors'),group(labelled('Shortest (%)',[minLength]),labelled('Longest (%)',[maxLength])),group(same.row,sameEdge.row),borders);
  function options(){
    return {type:'DataBar',positive_color:pos.value,negative_color:neg.value,axis:axis.value,direction:direction.value,
      axisColor:axisColor.value,sameNegative:same.el.checked,sameBorder:sameEdge.el.checked,
      positiveBorder:borderPos.value,negativeBorder:borderNeg.value,border:border.el.checked,
      show_value:!hide.el.checked,is_gradient:gradient.el.checked,minLength:+minLength.value,maxLength:+maxLength.value};
  }
  function update(){
    const rule=options();
    borders.hidden=sameEdge.row.hidden=!rule.border;
    neg.disabled=rule.sameNegative;axisColor.disabled=rule.axis==='none';borderNeg.disabled=rule.sameBorder;
    sample.replaceChildren();
    for(const n of [-60,90]){
      const item=element('div','bar-example',rule.show_value?n:'');
      const st=conditionalBar(rule,{low:-100,high:100},n);
      item.style.backgroundImage=st.bar;
      paintConditional(item,st);sample.append(item);
    }
  }
  container.append(sample,group(hide.row,gradient.row,border.row),swatches,group(labelled('Axis position',[axis]),labelled('Direction',[direction])),
    labelled('Minimum',[low.row]),labelled('Maximum',[high.row]),details);
  container.addEventListener('input',update);update();
  return ()=>{
    const item={...options(),min:low.read(),max:high.read()};
    const {minLength:l,maxLength:h}=item;
    if(!minLength.value.trim()||!maxLength.value.trim()||![l,h].every(Number.isInteger)||l<0||h>100||l>=h)
      throw Error('Bar lengths must be increasing whole percentages from 0 to 100.');
    checkCutoffOrder([item.min,item.max]);return item;
  };
}
function iconSetControls(container,r={}){
  const family=selectInput('Icon family',Object.entries(iconFamilies),r.family||'3TrafficLights1');
  const reverse=checkBox('Reverse order',!!r.reverse),hide=checkBox('Icon only',r.show_value===false);
  const custom=checkBox('Custom icons',!!r.custom);
  const list=element('div','icon-thresholds'),sample=element('div','condition-preview');
  const options=[['NoIcons/0','No icon'],...Object.entries(iconFamilies).flatMap(([name,title])=>
    seq(+name[0]).map(j=>[name+'/'+j,title+' · '+(j+1)]))];
  const buttons=group(reverse.row,hide.row,custom.row);
  container.append(group(labelled('Icon family',[family]),sample),buttons,list);
  let rows=[],low;
  function symbol(j){
    if(custom.el.checked){
      const [family,id]=rows[j].picker.value.split('/');
      return {family,index:+id};
    }
    return {family:family.value,index:reverse.el.checked?rows.length-1-j:j};
  }
  function update(){
    reverse.el.disabled=custom.el.checked;
    sample.replaceChildren();
    for(const [j,row] of rows.entries()){
      row.picker.hidden=!custom.el.checked;
      const icon=()=>conditionalIcon(symbol(j))||element('span','empty-symbol','–');
      row.mark.replaceChildren(icon());sample.append(icon());
    }
  }
  function choices(rule){
    rows=[];list.replaceChildren();
    const thresholds=rule?.thresholds||iconThresholds(family.value);
    low=thresholds[0].cfvo;
    for(const [j,t] of thresholds.entries()){
      const name='Level '+(j+1),saved=rule?.custom?.[j],mark=element('div','level-icon');
      const picker=selectInput(name+' icon',options,saved?saved.family+'/'+saved.index:family.value+'/'+j);
      const compare=selectInput(name+' comparison',[['ge','≥'],['gt','>']],t.is_strict?'gt':'ge');
      const cutoff=j?cutoffControl(name,t.cfvo):null;
      if(cutoff)cutoff.row.prepend(compare);
      const row=element('div','icon-level');
      row.append(mark,cutoff?.row||element('small','','All lower values'),picker);
      list.append(row);rows.push({mark,picker,cutoff,compare});
      picker.onchange=update;
    }
    update();
  }
  family.onchange=()=>{custom.el.checked=false;choices()};
  custom.el.onchange=()=>{
    if(custom.el.checked&&reverse.el.checked){
      for(const [j,row] of rows.entries())row.picker.value=family.value+'/'+(rows.length-1-j);
      reverse.el.checked=false;
    }
    update();
  };
  reverse.el.onchange=update;
  choices(r);
  return ()=>{
    const thresholds=rows.map(({cutoff,compare})=>({cfvo:cutoff?cutoff.read():low,is_strict:compare.value==='gt'}));
    checkCutoffOrder(thresholds.slice(1).map(t=>t.cfvo));
    const item={type:'IconSet',family:family.value,reverse:reverse.el.checked&&!custom.el.checked,show_value:!hide.el.checked,thresholds};
    if(custom.el.checked)item.custom=rows.map((_,j)=>symbol(j));
    return item;
  };
}

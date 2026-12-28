"use strict";
function modernOptions(original,type,category,labels){
  const panel=element('div','chart-modern'),settings=original.modern||{};
  const bins=selectInput('Group by',[['auto','Automatic bins'],['width','Bin width'],['count','Number of bins'],['category','Category']],settings.mode||'auto');
  const closed=selectInput('Interval boundary',[['r','Include upper end'],['l','Include lower end']],settings.closed||'r');
  const number=(label,value)=>{
    const input=textInput(label,value??'');input.inputMode='decimal';input.placeholder='Auto';
    return input;
  };
  const field=(label,input)=>labelled(label,[input]);
  const width=number('Bin width',settings.width??1),count=number('Number of bins',settings.count??5);
  const bottom=number('Underflow',settings.underflow),top=number('Overflow',settings.overflow);
  const size=field('Bin width',width),quantity=field('Number of bins',count),boundary=field('Interval boundary',closed);
  const limits=group(field('Underflow',bottom),field('Overflow',top));
  const distribution=element('div','modern-group');
  distribution.append(group(field('Group by',bins),size,quantity,boundary),limits);
  const connectors=checkBox('Connector lines',settings.connectors!==false);
  const totals=textInput('Total positions',(settings.totals||[]).map(i=>i+1).join(', '));
  totals.placeholder='1, 4, 8';
  const waterfall=group(field('Total positions',totals),connectors.row);
  const quartile=selectInput('Quartile calculation',[['exclusive','Exclusive median'],['inclusive','Inclusive median']],settings.quartile||'exclusive');
  const checks=[['meanMarker','Mean markers',true],['meanLine','Mean line'],['inner','Inner points'],['outliers','Outliers',true]]
    .map(([key,label,initial])=>({key,...checkBox(label,settings[key]??initial)}));
  const boxes=element('div','modern-group');
  boxes.append(field('Quartile calculation',quartile),group(...checks.map(c=>c.row)));
  const parent=selectInput('Parent labels',[['banner','Banner'],['overlapping','Overlapping'],['none','None']],settings.parent||'banner');
  const labelKind=selectInput('Label content',[['name','Category'],['amount','Value'],['both','Category and value']],
    settings.labelCategory===false?'amount':settings.labelValue?'both':'name');
  const parents=field('Parent labels',parent),caption=field('Label content',labelKind),hierarchy=group(parents,caption);
  const vary=checkBox('Vary colors by stage',settings.vary);
  const gap=number('Gap width (%)',settings.gap==null?'':Number((settings.gap*100).toPrecision(10)));
  const separate=field('Gap width (%)',gap);
  panel.append(distribution,waterfall,boxes,hierarchy,group(separate,vary.row));
  let previous=original.kind;
  function read(p){
    delete p.modern;
    const switchType=previous!==p.kind;
    previous=p.kind;
    panel.hidden=!modernPlot(p);
    if(panel.hidden)return;
    if(switchType){
      if(treePlot(p))category.el.checked=p.category=true;
      if(treePlot(p)||p.kind==='funnel'||p.kind==='waterfall')labels.el.checked=p.labels=true;
      if(p.kind==='boxWhisker'&&!p.pivot){
        const source=p.sheet?book.sheets.findIndex(s=>s.name===p.sheet):book.index;
        const x=p.l+Number(p.byRow&&p.header),y=p.t+Number(!p.byRow&&p.header);
        const many=p.byRow?p.d>p.t:p.r>p.l;
        category.el.checked=p.category=many&&model.getCell(source,y+1,x+1)?.type!==1;
      }
      if(binPlot(p)&&!binPlot(original))bins.value=p.category?'category':'auto';
    }
    const m=p.modern={};
    if(p.kind===original.kind){
      if(settings.names&&!p.header)m.names=settings.names;
      if(settings.colors&&original.palette===p.palette&&p.category===original.category&&
        p.byRow===original.byRow&&chartAddress(p)===chartAddress(original))m.colors=settings.colors;
    }
    distribution.hidden=!binPlot(p);
    waterfall.hidden=p.kind!=='waterfall';
    boxes.hidden=p.kind!=='boxWhisker';
    vary.row.hidden=p.kind!=='funnel';
    separate.hidden=treePlot(p);
    hierarchy.hidden=!treePlot(p);
    parents.hidden=p.kind!=='treemap';caption.hidden=!p.labels;
    size.hidden=bins.value!=='width';quantity.hidden=bins.value!=='count';
    boundary.hidden=limits.hidden=bins.value==='category';
    if(!distribution.hidden){
      m.mode=bins.value;
      if(!limits.hidden){
        m.closed=closed.value;
        if(m.mode==='width')m.width=+width.value;
        if(m.mode==='count')m.count=+count.value;
        if(bottom.value.trim())m.underflow=+bottom.value;
        if(top.value.trim())m.overflow=+top.value;
      }
    }
    if(!separate.hidden&&gap.value.trim())m.gap=+gap.value/100;
    if(!waterfall.hidden){
      m.connectors=connectors.el.checked;
      m.totals=totals.value.trim()?totals.value.trim().split(/\s*[,;]\s*|\s+/).map(v=>+v-1):[];
    }
    if(!vary.row.hidden)m.vary=vary.el.checked;
    if(!boxes.hidden){
      for(const c of checks)m[c.key]=c.el.checked;
      m.quartile=quartile.value;
    }
    if(treePlot(p)){
      if(!parents.hidden)m.parent=parent.value;
      m.labelCategory=labelKind.value!=='amount';m.labelValue=labelKind.value!=='name';
    }
  }
  return {panel,read};
}

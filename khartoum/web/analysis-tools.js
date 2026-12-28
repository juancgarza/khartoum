"use strict";
// Each analysis builds a normal worksheet, including its source references.
// The dialog preview and the installed sheet run through the same Blood model.
const significanceTools=['summary','regression','anova','replicated','twoWay','fTest','zTest','paired','pooled','welch'];
const analysisTools=[
  ['summary','Descriptive statistics'],['correlation','Correlation'],['covariance','Covariance'],['regression','Regression'],
  ['anova','ANOVA · single factor'],['twoWay','ANOVA · two factors without replication'],['replicated','ANOVA · two factors with replication'],
  ['fTest','F-test · two samples for variances'],['paired','t-test · paired samples'],['pooled','t-test · equal variances'],
  ['welch','t-test · unequal variances'],['zTest','z-test · two samples for means'],
  ['histogram','Histogram'],['rank','Rank and percentile'],['average','Moving average'],['smooth','Exponential smoothing'],
  ['fourier','Fourier analysis'],['sample','Sampling'],['random','Random number generation']
];
function analysisInput(options){
  const {source,labels,byRow}=options;
  const {i,range:[l,t,r,d]}=sourceArea(source);
  const s=book.sheets[i],prefix=quoteSheet(s.name)+'!';
  const count=byRow?d-t+1:r-l+1,length=(byRow?r-l+1:d-t+1)-Number(labels);
  if(count<1||count>64||length<1||length*count>500000)
    throw Error('Use up to 64 variables and 500,000 values with at least one observation.');
  const variables=seq(count).map(j=>{
    const x=l+(byRow?0:j),y=t+(byRow?j:0);
    const coords=k=>byRow?[x+k+Number(labels),y]:[x,y+k+Number(labels)];
    const header=labels?model.getCell(i,y+1,x+1)?.text:'';
    const name=header||(byRow?'Row '+(y+1):'Column '+col(x));
    const read=k=>{const [c,r]=coords(k);return model.getCell(i,r+1,c+1)};
    const at=k=>prefix+absolute(...coords(k));
    const part=(a,b)=>at(a)+':'+absolute(...coords(b));
    return {name,read,at,part,range:part(0,length-1),style:s.styles[ref(...coords(0))]||{},coords};
  });
  const area=(a,b,start=0,last=length-1)=>variables[a].at(start)+':'+absolute(...variables[b].coords(last));
  return {i,range:area(0,count-1),area,count,length,variables,byRow,caption:source.trim().slice(0,140)};
}
function checkSamples(input,min=1,full=false){
  for(const v of input.variables){
    let n=0;
    for(let j=0;j<input.length;j++){
      const value=v.read(j);
      if(value?.type===1)n++;
      else if(full||value?.text)throw Error('Expected a numeric observation in '+v.at(j)+'. Check the labels option.');
    }
    if(n<min)throw Error('Use at least '+min+' numeric observations for '+v.name+'.');
  }
}
function toolReport(options,input){
  const name=options.tool==='solver'?'Solver Results':analysisTools.find(([k])=>k===options.tool)?.[1];
  if(!name)throw Error('Unknown analysis.');
  const short=({summary:'Statistics',regression:'Regression',twoWay:'Two-way',replicated:'Replicated',average:'Moving average',
    smooth:'Smoothing',fourier:'Spectrum',sample:'Sample',random:'Random'})[options.tool]||name.split(' · ')[0];
  const dest=sheet(uniqueName(short),[]);
  Object.assign(dest,{merges:[],notes:{},heights:{0:45,1:29,2:11},widths:{0:193},hideGrid:true,freezeRows:2,
    print:{orientation:'landscape',fit:'width',grid:false}});
  const format={numFmt:'0.0#####;[Red](0.0#####);0'};
  const style={
    title:{color:'#fffaf5',bg:'#2b2027',size:20,bold:true,align:'left'},
    tag:{color:'#713145',bg:'#f9dce3',size:12,bold:true,align:'left'},
    head:{color:'#ffffff',bg:'#5c1f35',size:12,bold:true,align:'left'},
    main:{color:'#ffffff',bg:'#ae173a',size:12,bold:true,align:'left'},
    label:{color:'#432f39',bold:true,align:'left'},text:{align:'left'},
    focus:{color:'#ae173a',bg:'#fde8ec',bold:true,...format},
    number:format,probability:{numFmt:'0.0000%;[Red](0.0000%);0.00%'},percent:{format:'percent',decimals:2},
    integer:{numFmt:'#,##0'},value:{},small:{numFmt:'0.0000E+00'}
  };
  let width=3,rows=0;
  function cell(x,row,value,kind='number'){
    const y=row-1;
    if(row<1||row>maxRows||x<0||x>=maxCols)throw Error('Output exceeds the sheet dimensions.');
    if(value!=null&&value!=='')put(dest,x,y,String(value));
    width=Math.max(width,x+1);rows=Math.max(rows,row);
    if(dest.widths[x]==null)dest.widths[x]=139;
    if(kind==='head'||kind==='main')dest.heights[y]=30;
    const base={size:12,color:'#292129',bg:row%2?'#fff9f6':'#ffffff'};
    dest.styles[ref(x,y)]={...base,...(typeof kind==='string'?style[kind]:kind)};
    return ref(x,y);
  }
  const line=(row,values,kind='number',start=0)=>values.forEach((v,j)=>cell(start+j,row,v,Array.isArray(kind)?kind[j]||'number':kind));
  const band=(row,text,through,kind='head',from=0)=>{
    cell(from,row,text,kind);
    if(through>from){
      dest.merges.push([from,row-1,through,row-1]);
      for(let j=from+1;j<=through;j++)cell(j,row,null,kind);
    }
  };
  const hide=(from,to)=>{
    if(from>to)return;
    const outline=dest.outline??={columns:[],left:true};
    outline.columns.push([from,to,1,true]);
  };
  const chart=(title,kind,l,t,r,d,x,y,settings={})=>{
    const p={...defaultPlot,kind,title,l,t:t-1,r,d:d-1,x,y:y-1,width:534,height:257,...settings};
    validatePlot(p);(dest.plots??=[]).push(p);
  };
  function finish(){
    if(rows*width>1000000)throw Error('Please reduce the input range for this report.');
    const last=Math.max(2,Math.min(5,width-1,dest.outline?.columns[0]?.[0]-1||width-1));
    band(1,name,last,'title');
    band(2,excelLiteral(input.caption),last,'tag');
    return dest;
  }
  return {cell,line,band,hide,chart,dest,finish};
}
function makeAnalysis(options){
  const opts={labels:true,byRow:false,alpha:.05,delta:0,response:0,constant:true,residuals:true,chart:true,
    bins:'',smoothing:.3,interval:3,replicates:2,firstVariance:1,secondVariance:1,pareto:false,
    inverse:false,count:10,periodic:false,distribution:'uniform',p1:0,p2:1,variables:1,...options};
  if(significanceTools.includes(opts.tool)&&!(opts.alpha>0&&opts.alpha<1))throw Error('Use a significance level between 0 and 1.');
  const input=opts.tool==='random'?{caption:opts.distribution==='pattern'?'Fixed step sequence':'Random draws · recalculate with the workbook'}:analysisInput(opts);
  const report=toolReport(opts,input);
  switch(opts.tool){
    case 'summary':case 'correlation':case 'covariance':case 'rank':describeSamples(opts,input,report);break;
    case 'regression':regressionSheet(opts,input,report);break;
    case 'anova':oneWaySheet(opts,input,report);break;
    case 'twoWay':case 'replicated':twoWaySheet(opts,input,report);break;
    case 'paired':case 'pooled':case 'welch':case 'fTest':case 'zTest':twoSampleSheet(opts,input,report);break;
    case 'histogram':histogramSheet(opts,input,report);break;
    case 'average':case 'smooth':smoothingSheet(opts,input,report);break;
    case 'fourier':fourierSheet(opts,input,report);break;
    case 'sample':sampleSheet(opts,input,report);break;
    case 'random':randomSheet(opts,report);break;
  }
  return report.finish();
}
function previewAnalysis(dest){
  const test=previewModel(),i=model.tabs.length,errors=[];
  test.tabs[i]=dest.name;test.styles[i]=dest.styles;
  for(const [x,y,v] of entries(dest))test.setUserInput(i,y+1,x+1,v);
  test.evaluate();
  for(const [id,c] of test.results[i].cells)if(c.type===16&&errors.length<30)
    errors.push([ref(id%maxCols,Math.floor(id/maxCols)),c.text]);
  return {test,i,errors};
}

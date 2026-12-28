"use strict";
function histogramSheet(o,input,r){
  if(input.count!==1)throw Error('Use one column or row of measurements.');
  checkSamples(input);
  const data=input.range;
  let bins;
  if(o.bins.trim()){
    const source=analysisInput({source:o.bins.trim(),labels:false,byRow:o.byRow});
    if(source.count!==1||source.length>2048)throw Error('Choose a single sequence of up to 2,048 bin limits.');
    bins=source.variables[0];
    let prev=-Infinity;
    for(let j=0;j<source.length;j++){
      const v=bins.read(j);
      if(v?.type!==1||!(+v.text>prev))throw Error('Choose increasing numeric upper bin limits without a heading.');
      prev=+v.text;
    }
    bins.count=source.length;
  }
  const n=bins?.count||Math.min(100,Math.max(2,Math.ceil(Math.sqrt(input.length))));
  const last=5+n;
  r.line(4,['Upper limit','Frequency','Cumulative %'],'head');
  const start=o.pareto?4:0,key=col(start),value=col(start+1);
  if(o.pareto)r.line(4,['Limit','Count'],'head',start);
  for(let j=0;j<n;j++){
    const formula=bins?bins.at(j):'MIN('+data+')+(MAX('+data+')-MIN('+data+'))*'+(j+1)+'/'+n;
    r.cell(start,5+j,'='+formula);
  }
  r.cell(start,last,'More','label');
  for(let j=5;j<=last;j++){
    r.cell(start+1,j,j===5?'=FREQUENCY('+data+','+key+'5:'+key+(last-1)+')':null,'integer');
    if(o.pareto){
      r.cell(0,j,j===5?'=SORT('+key+'5:'+value+last+',2,-1)':null);
      r.cell(1,j,null,'integer');
    }
    r.cell(2,j,'=IFERROR(SUM($B$5:B'+j+')/SUM($B$5:$B$'+last+'),0)','percent');
  }
  if(o.pareto)r.hide(4,5);
  r.line(last+1,['Total','=SUM(B5:B'+last+')'],['head','focus']);
  if(o.chart)r.chart(o.pareto?'Cumulative frequency':'Distribution',o.pareto?'combo':'column',0,4,o.pareto?2:1,last,o.pareto?6:4,4,{legend:o.pareto});
}
function smoothingSheet(o,input,r){
  const {count,length,variables}=input;
  if(count!==1||length>20000)throw Error('Select a single series with up to 20,000 values.');
  checkSamples(input,2,true);
  const v=variables[0],moving=o.tool==='average';
  if(moving&&(!Number.isInteger(o.interval)||o.interval<1||o.interval>length))throw Error('Choose a window up to the length of the series.');
  if(!moving&&!(o.smoothing>=0&&o.smoothing<1))throw Error('Choose a damping factor from 0 up to, but below, 1.');
  r.line(4,[moving?'Window':'Damping factor',moving?o.interval:o.smoothing],['label',moving?'integer':'percent']);
  r.line(6,['Observation',excelLiteral(v.name),moving?'Moving average':'Forecast','Error','Squared error'],'head');
  const end=length+6;
  for(let j=0;j<length;j++){
    const row=j+7,actual='B'+row,fitted='C'+row;
    const forecast=moving?'=IF(A'+row+'>=$B$4,AVERAGE(INDEX($B$7:$B$'+end+',A'+row+'-$B$4+1):B'+row+'),"")':
      j===0?'':j===1?'=B7':'=(1-$B$4)*B'+(row-1)+'+$B$4*C'+(row-1);
    r.line(row,[j+1,'='+v.at(j),forecast,'=IF(ISNUMBER('+fitted+'),'+actual+'-'+fitted+',"")',
      '=IF(ISNUMBER(D'+row+'),D'+row+'^2,"")'],['integer','number','focus']);
  }
  r.line(4,['RMSE','=SQRT(AVERAGE(E7:E'+end+'))'],['label','focus'],2);
  if(o.chart&&length<=4096)r.chart(moving?'Moving average':'One-step forecast','line',0,6,2,end,5,4,{palette:'Forecast'});
}
// Iterative radix-2 transform. Every stage remains visible by opening the
// worksheet outline, and every complex arithmetic operation runs in Blood.
function fourierSheet(o,input,r){
  const {count,length:n,variables:[v]}=input,stages=Math.log2(n);
  if(count!==1||n<2||n>4096||!Number.isInteger(stages))
    throw Error('Choose one series with 2, 4, 8, … or 4,096 measurements.');
  r.dest.widths[1]=306;
  r.line(4,[o.inverse?'Observation':'Frequency index','Complex output','Real','Imaginary','Magnitude'],'head');
  for(let j=0;j<=stages;j++)r.cell(5+j,4,j?'Stage '+j:'Reordered','head');
  for(let j=0;j<n;j++){
    const row=j+5;
    let reverse=0;
    for(let k=0;k<stages;k++)reverse=reverse*2+(j>>k&1);
    r.cell(5,row,'='+v.at(reverse),'value');
    for(let level=1;level<=stages;level++){
      const size=2**level,half=size/2,k=j%half,base=j-j%size+k;
      const prev=col(4+level),angle=(o.inverse?'':'-')+'2*PI()*'+k+'/'+size;
      const weight='COMPLEX(COS('+angle+'),SIN('+angle+'))';
      const pair=k?'IMPRODUCT('+prev+(base+5+half)+','+weight+')':prev+(base+5+half);
      r.cell(5+level,row,'='+(j%size<half?'IMSUM':'IMSUB')+'('+prev+(base+5)+','+pair+')','value');
    }
    const term=col(5+stages)+row;
    r.line(row,[j,'='+(o.inverse?'IMDIV('+term+','+n+')':term),'=IMREAL(B'+row+')','=IMAGINARY(B'+row+')','=IMABS(B'+row+')'],
      ['integer','text','number','number','number']);
  }
  r.hide(5,5+stages);
  if(o.chart)r.chart(o.inverse?'Reconstructed values':'Magnitude spectrum',o.inverse?'line':'column',0,4,4,4+n,6+stages,4,
    {fields:o.inverse?[0,2]:[0,4],legend:false});
}
function sampleSheet(o,input,r){
  const {variables,count,length}=input;
  if(o.periodic&&(!Number.isInteger(o.interval)||o.interval<=0))throw Error('Choose a positive sampling interval.');
  const n=o.periodic?Math.floor(length/o.interval):o.count;
  if(!Number.isInteger(n)||n<1||n*count>50000)throw Error('Choose a sample with 1–50,000 values.');
  r.line(4,['Source observation',...variables.map(v=>excelLiteral(v.name))],'head');
  r.dest.notes.A4=o.periodic?'Observations at a fixed interval.':'Random rows sampled with replacement. Recalculating draws another sample.';
  for(let j=0;j<n;j++){
    const row=j+5;
    r.cell(0,row,o.periodic?(j+1)*o.interval:'=RANDBETWEEN(1,'+length+')','integer');
    for(const [k,v] of variables.entries())r.cell(k+1,row,'=INDEX('+v.range+','+(o.byRow?'1,':'')+'$A'+row+')','value');
  }
}

const analysisDistributions=[
  ['uniform','Uniform','Minimum','Maximum'],['normal','Normal','Mean','Std. deviation'],
  ['bernoulli','Bernoulli','Probability'],['binomial','Binomial','Trials','Probability'],
  ['poisson','Poisson','Mean'],['pattern','Patterned','Start','Step'],['discrete','Discrete']
];
function randomSheet(o,r){
  const {distribution:kind,p1,p2,count,variables}=o;
  if(![count,variables].every(n=>Number.isInteger(n)&&n>0)||count*variables>50000||variables>64)
    throw Error('Choose 1–64 variables and up to 50,000 values.');
  const choice=analysisDistributions.find(v=>v[0]===kind);
  if(!choice||![p1,p2].every(Number.isFinite))throw Error('Choose a distribution and numeric parameters.');
  const pos=variables+1,key=col(pos),u='MAX(1E-15,RAND())';
  const probability=x=>x>=0&&x<=1;
  let formula;
  switch(kind){
    case 'uniform':
      if(p2<=p1)throw Error('The maximum must be larger than the minimum.');
      formula='=$B$4+RAND()*($D$4-$B$4)';break;
    case 'normal':
      if(p2<=0)throw Error('Standard deviation must be positive.');
      formula='=NORM.INV('+u+',$B$4,$D$4)';break;
    case 'bernoulli':
      if(!probability(p1))throw Error('Enter a probability from 0 to 1.');
      formula='=IF(RAND()<$B$4,1,0)';break;
    case 'binomial':
      if(!probability(p2)||!Number.isInteger(p1)||p1<1||p1>1000000)throw Error('Choose 1–1,000,000 trials and a probability from 0 to 1.');
      formula='=BINOM.INV($B$4,$D$4,'+u+')';break;
    case 'poisson':{
      if(!(p1>0&&p1<=1000))throw Error('Choose a Poisson mean above 0 and at most 1,000.');
      const end=4+Math.ceil(p1+12*Math.sqrt(p1)+32);
      for(let row=4;row<=end;row++)r.cell(pos,row,'=POISSON.DIST('+(row-4)+',$B$4,TRUE)','percent');
      r.hide(pos,pos);
      formula='=XMATCH(RAND(),'+key+'4:'+key+end+',1)-1';break;
    }
    case 'pattern':formula='=$B$4+(ROW()-ROW($A$7))*$D$4';break;
    case 'discrete':{
      const {length,variables:v}=analysisInput({source:o.bins,labels:false,byRow:false});
      if(v.length!==2||length>4096)throw Error('Choose two columns of outcomes and weights without headings.');
      let sum=0;
      for(let j=0;j<length;j++){
        const p=v[1].read(j);
        if(p?.type!==1||+p.text<0)throw Error('Weights must be nonnegative numbers.');
        sum+=+p.text;
        r.cell(pos,j+4,'='+(j?key+(j+3)+'+':'')+v[1].at(j)+'/SUM('+v[1].range+')','percent');
      }
      if(sum<=0)throw Error('The weights must have a positive sum.');
      r.hide(pos,pos);
      formula='=INDEX('+v[0].range+',XMATCH('+u+','+key+'4:'+key+(length+3)+',1))';break;
    }
  }
  if(choice[2])r.line(4,[choice[2],p1],['label','number']);
  if(choice[3])r.line(4,[choice[3],p2],['label','number'],2);
  r.line(6,seq(variables).map(j=>choice[1]+' '+(j+1)),'head');
  for(let j=0;j<count;j++)for(let k=0;k<variables;k++)r.cell(k,j+7,formula,'number');
}

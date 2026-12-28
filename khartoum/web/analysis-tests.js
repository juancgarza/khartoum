"use strict";
function twoSampleSheet(o,input,{line,cell,band,dest}){
  if(input.count!==2)throw Error('Select exactly two samples.');
  const paired=o.tool==='paired',f=o.tool==='fTest',z=o.tool==='zTest',pooled=o.tool==='pooled';
  checkSamples(input,2,paired);
  if(!f&&!Number.isFinite(o.delta))throw Error('Choose a numeric difference between means.');
  if(z&&![o.firstVariance,o.secondVariance].every(v=>Number.isFinite(v)&&v>0))throw Error('Supply two positive known variances.');
  const [a,b]=input.variables.map(v=>v.range);
  dest.widths[0]=237;dest.widths[1]=175;dest.widths[2]=175;
  const put=(row,title,value,style='number')=>line(row,[title,value],['label',style]);
  line(4,['Sample',...input.variables.map(v=>excelLiteral(v.name))],'head');
  line(5,['Mean','=AVERAGE('+a+')','=AVERAGE('+b+')'],['label']);
  line(6,z?['Known variance',o.firstVariance,o.secondVariance]:['Variance','=VAR.S('+a+')','=VAR.S('+b+')'],['label']);
  line(7,['Observations','=COUNT('+a+')','=COUNT('+b+')'],['label','integer','integer']);
  put(8,'Significance level',o.alpha,'percent');
  if(f){
    line(9,['Degrees of freedom','=B7-1','=C7-1'],['label','integer','integer']);
    put(10,'F statistic','=B6/C6','focus');
    put(11,'One-tail P-value','=IF(B10>=1,F.DIST.RT(B10,B9,C9),F.DIST(B10,B9,C9,TRUE))','small');
    put(12,'One-tail critical F','=IF(B10>=1,F.INV.RT(B8,B9,C9),F.INV(B8,B9,C9))');
    put(13,'Two-tail P-value','=F.TEST('+a+','+b+')','small');
    return;
  }
  put(9,'Hypothesized difference',o.delta);
  put(10,'Observed difference','=B5-C5');
  if(paired)put(11,'Pearson correlation','=CORREL('+a+','+b+')');
  else if(pooled)put(11,'Pooled variance','=((B7-1)*B6+(C7-1)*C6)/(B7+C7-2)');
  if(!z){
    const welch='=ROUND((B6/B7+C6/C7)^2/((B6/B7)^2/(B7-1)+(C6/C7)^2/(C7-1)),0)';
    put(12,'Degrees of freedom',paired?'=B7-1':pooled?'=B7+C7-2':welch,'integer');
    if(!paired&&!pooled)dest.notes.B12='The Analysis ToolPak rounds the Welch–Satterthwaite degrees of freedom to the nearest integer.';
  }
  put(13,'Standard error',paired?'=STDEV.S('+a+'-'+b+')/SQRT(B7)':pooled?'=SQRT(B11*(1/B7+1/C7))':'=SQRT(B6/B7+C6/C7)');
  put(14,z?'z statistic':'t statistic','=(B10-B9)/B13','focus');
  put(15,'One-tail P-value',z?'=NORM.S.DIST(-ABS(B14),TRUE)':'=T.DIST.RT(ABS(B14),B12)','small');
  put(16,'One-tail critical value',z?'=NORM.S.INV(1-B8)':'=T.INV(1-B8,B12)');
  put(17,'Two-tail P-value','=2*B15','small');
  put(18,'Two-tail critical value',z?'=NORM.S.INV(1-B8/2)':'=T.INV.2T(B8,B12)');
  band(20,'Interval for the difference of means',2,'main');
  line(21,['Lower bound','=B10-B18*B13'],['label','focus']);
  line(22,['Upper bound','=B10+B18*B13'],['label','focus']);
}
function anovaSection(r,row){
  r.band(row,'Analysis of variance',6,'main');
  r.line(row+1,['Source','SS','df','MS','F','P-value','F critical'],'head');
}
function anovaLine(r,row,title,ss,df,error,alpha){
  const values=[title,ss,df];
  if(error!=null)values.push('=B'+row+'/C'+row);
  if(error)values.push('=D'+row+'/D'+error,'=F.DIST.RT(E'+row+',C'+row+',C'+error+')',
    '=F.INV.RT('+alpha+',C'+row+',C'+error+')');
  r.line(row,values,['label','number','integer','number','focus','small','number']);
}
function oneWaySheet(o,input,r){
  const {variables,count,range}=input;
  if(count<2)throw Error('Select at least two groups.');
  checkSamples(input,2);
  r.line(4,['Group','Count','Sum','Mean','Variance'],'head');
  for(const [j,v] of variables.entries())r.line(5+j,[excelLiteral(v.name),
    ...['COUNT','SUM','AVERAGE','VAR.S'].map(fn=>'='+fn+'('+v.range+')')],['label','integer']);
  const last=4+count,total=last+1,start=total+5;
  r.line(total,['Combined','=SUM(B5:B'+last+')','=SUM(C5:C'+last+')','=C'+total+'/B'+total],['label','integer','number','focus']);
  r.line(total+1,['Significance level',o.alpha],['label','percent']);
  anovaSection(r,start-2);
  anovaLine(r,start,'Between groups','=SUMPRODUCT(B5:B'+last+'*(D5:D'+last+'-D'+total+')^2)',count-1,start+1,'B'+(total+1));
  anovaLine(r,start+1,'Within groups','=SUMPRODUCT((B5:B'+last+'-1)*E5:E'+last+')','=B'+total+'-'+count,0);
  anovaLine(r,start+2,'Total','=DEVSQ('+range+')','=B'+total+'-1');
}
function twoWaySheet(o,input,r){
  const replicated=o.tool==='replicated',reps=replicated?o.replicates:1;
  const {variables,count:n,length,range}=input;
  if(n<2||!Number.isInteger(reps)||reps<(replicated?2:1)||length%reps||length/reps<2)
    throw Error('Use at least two factor levels in each direction with the same number of observations in every group.');
  if(length*n>30000||n>32)throw Error('Use up to 32 columns of groups and 30,000 measurements.');
  checkSamples(input,2,true);
  const m=length/reps,last=m+5,end=col(n),mean=col(n+1),ss=col(n+2);
  r.line(4,['Significance level',o.alpha,'Replicates',reps],['label','percent','label','integer']);
  r.line(5,['Group means',...variables.map(v=>excelLiteral(v.name)),'Row mean',...replicated?['Within SS']:[]],'head');
  for(let j=0;j<m;j++){
    const row=j+6;
    const intervals=variables.map(v=>v.part(j*reps,(j+1)*reps-1));
    r.line(row,['Group '+(j+1),...intervals.map(q=>'=AVERAGE('+q+')'),'=AVERAGE(B'+row+':'+end+row+')',
      ...replicated?['=SUM('+intervals.map(q=>'DEVSQ('+q+')').join(',')+')']:[]],['label']);
  }
  const overall=last+1,start=last+6,error=start+(replicated?3:2);
  r.line(overall,['Column mean',...variables.map(v=>'=AVERAGE('+v.range+')'),'=AVERAGE('+range+')'],['label']);
  anovaSection(r,start-2);
  anovaLine(r,start,'Rows','=DEVSQ('+mean+'6:'+mean+last+')*'+n*reps,m-1,error,'B4');
  anovaLine(r,start+1,'Columns','=DEVSQ(B'+overall+':'+end+overall+')*'+m*reps,n-1,error,'B4');
  if(replicated)anovaLine(r,start+2,'Interaction','=B'+(error+1)+'-SUM(B'+start+':B'+(start+1)+')-B'+error,(m-1)*(n-1),error,'B4');
  anovaLine(r,error,'Error',replicated?'=SUM('+ss+'6:'+ss+last+')':'=B'+(error+1)+'-SUM(B'+start+':B'+(start+1)+')',
    replicated?m*n*(reps-1):(m-1)*(n-1),0);
  anovaLine(r,error+1,'Total','=DEVSQ('+range+')',m*n*reps-1);
}

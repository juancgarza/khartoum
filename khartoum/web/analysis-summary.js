"use strict";
function describeSamples(o,input,{cell,line,band,dest}){
  const {variables,count,length}=input;
  checkSamples(input,1,o.tool==='rank');
  const titles=variables.map(v=>excelLiteral(v.name));
  if(o.tool==='rank'){
    if(length<2||length*count>24000)throw Error('Rank 2 or more observations with up to 24,000 values.');
    for(const [j,v] of variables.entries()){
      const start=j*4;
      band(4,titles[j],start+3,'main',start);
      line(5,['Observation','Value','Rank','Percentile'],'head',start);
      for(let k=0;k<length;k++){
        const row=k+6,a=col(start+1)+row,value=v.at(k);
        line(row,[k+1,'='+value,'=RANK.EQ('+a+','+v.range+',0)','=PERCENTRANK.INC('+v.range+','+a+',9)'],
          ['integer','number','integer','percent'],start);
      }
    }
    return;
  }
  line(4,['Variable',...titles],'head');
  dest.freezeCols=1;
  if(o.tool==='correlation'||o.tool==='covariance'){
    if(count<2||count*count*length>10000000)throw Error('Select two or more variables and limit the size of the comparison matrix.');
    const op=o.tool==='correlation'?'CORREL':'COVARIANCE.P';
    for(const [j,v] of variables.entries()){
      cell(0,5+j,titles[j],'label');
      for(let k=0;k<=j;k++)
        cell(k+1,5+j,'='+op+'('+v.range+','+variables[k].range+')',j===k?'focus':'number');
    }
    return;
  }
  const percent=(100*(1-o.alpha)).toFixed(3).replace(/\.?0+$/,'')+'%';
  const stats=[
    ['Mean','AVERAGE(v)','focus'],['Standard error','STDEV.S(v)/SQRT(COUNT(v))'],
    ['Median','MEDIAN(v)'],['Mode','MODE.SNGL(v)'],['Standard deviation','STDEV.S(v)'],
    ['Sample variance','VAR.S(v)'],['Kurtosis','KURT(v)'],['Skewness','SKEW(v)'],
    ['Range','MAX(v)-MIN(v)'],['Minimum','MIN(v)'],['Maximum','MAX(v)'],['Sum','SUM(v)'],
    ['Count','COUNT(v)','integer'],[percent+' margin','CONFIDENCE.T('+o.alpha+',STDEV.S(v),COUNT(v))'],
    ['Lower bound','m-e'],['Upper bound','m+e'],['First quartile','QUARTILE.INC(v,1)'],['Third quartile','QUARTILE.INC(v,3)']
  ];
  for(const [k,[label,f,kind]] of stats.entries()){
    cell(0,k+5,label,'label');
    for(const [j,v] of variables.entries()){
      const formula=f.replace(/\b[mve]\b/g,k=>k==='m'?col(j+1)+'5':k==='e'?col(j+1)+'18':v.range);
      cell(j+1,k+5,'=IFERROR('+formula+',"—")',kind);
    }
  }
  dest.notes.A18='Two-sided Student t confidence margin for the sample mean.';
}
function regressionSheet(o,input,{cell,line,band,hide,dest,chart}){
  const {variables,count,length:n,area,byRow}=input;
  const p=count-1,response=variables[o.response];
  if(!response||p<1||p>16)throw Error('Choose one response and 1–16 predictor variables.');
  if(n<=p+Number(o.constant))throw Error('Select more observations than fitted coefficients.');
  if(n*p>180000||o.residuals&&n>20000)throw Error('Reduce the number of observations or disable the residual table.');
  checkSamples(input,2,true);
  const xs=variables.filter(v=>v!==response);
  const y=response.range,x=o.response===0?area(1,p):o.response===p?area(0,p-1):
    (byRow?'VSTACK':'HSTACK')+'('+xs.map(v=>v.range).join(',')+')';
  const anchor='$I$4#',index=(i,j)=>'INDEX('+anchor+','+i+','+j+')';
  // One QR fit supplies every coefficient and test. Empty cells replace
  // the unused #N/A padding of a multi-predictor LINEST statistics block.
  cell(8,4,'=IFERROR(LINEST('+y+','+x+','+(o.constant?'TRUE':'FALSE')+',TRUE),"")');
  hide(8,8+p);
  dest.widths[0]=200;
  dest.widths[1]=153;dest.widths[2]=148;dest.widths[5]=136;dest.widths[6]=136;
  band(4,'Regression statistics',1,'main');
  band(4,excelLiteral('Response · '+response.name),6,'head',2);
  const rows=[
    ['Multiple R','=SQRT(B6)'],['R square','='+index(3,1)],['Adjusted R square','=1-(1-B6)*(B9-'+Number(o.constant)+')/B14'],
    ['Standard error','='+index(3,2)],['Observations','=COUNT('+y+')']
  ];
  for(const [j,row] of rows.entries())line(j+5,row,['label',j===1?'focus':j===4?'integer':'number']);
  line(5,['Confidence level',1-o.alpha],['label','percent'],2);
  line(6,['Predictors',p],['label','integer'],2);
  line(7,['Constant',o.constant?'Estimated':'Zero'],['label','text'],2);
  line(8,['Critical t','=T.INV.2T(1-D5,B14)'],['label','number'],2);
  band(11,'Analysis of variance',5,'main');
  line(12,['Source','df','SS','MS','F','Significance F'],'head');
  line(13,['Regression','=B9-B14-'+Number(o.constant),'='+index(5,1),'=IFERROR(C13/B13,"—")','=IFERROR(D13/D14,"—")','=IFERROR(F.DIST.RT(E13,B13,B14),"—")'],
    ['label','integer','number','number','focus','small']);
  line(14,['Residual','='+index(4,2),'='+index(5,2),'=C14/B14'],['label','integer']);
  line(15,['Total','=B13+B14','=C13+C14'],['label','integer']);
  line(17,['Variable','Coefficient','Std. error','t statistic','P-value','Lower','Upper'],'head');
  for(const [j,v] of [null,...xs].entries()){
    const row=18+j,id=v?p-j+1:p+1;
    const name=v?excelLiteral(v.name):'Intercept';
    if(!v&&!o.constant){line(row,[name,0],['label','focus']);continue}
    line(row,[name,'='+index(1,id),'='+index(2,id),'=IFERROR(B'+row+'/C'+row+',"—")',
      '=IFERROR(T.DIST.2T(ABS(D'+row+'),$B$14),"—")','=B'+row+'-$D$8*C'+row,'=B'+row+'+$D$8*C'+row],
      ['label','focus','number','number','small']);
  }
  if(!o.residuals)return;
  const start=22+p,end=start+n-1;
  band(start-2,'Residuals',4,'main');
  line(start-1,['Observation','Actual','Predicted','Residual','Standardized'],'head');
  for(let j=0;j<n;j++){
    const row=start+j;
    const prediction=xs.map((v,k)=>v.at(j)+'*$B$'+(19+k)).join('+');
    line(row,[j+1,'='+response.at(j),'=$B$18+'+prediction,'=B'+row+'-C'+row,
      '=IFERROR(D'+row+'/SQRT($C$14/($B$9-1)),0)'],['integer','number','number','number','number']);
  }
  if(o.chart&&n<=4096)chart('Actual and fitted','line',0,start-1,2,end,5,start-1,{width:420});
}

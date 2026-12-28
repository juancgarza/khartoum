// Worksheet styles and layouts for the two offline compatibility reports.
'use strict';
const ink='#291822',wine='#601630',red='#b61435',rose='#ffdbce',gold='#ffce87',
  cream='#fffaf1',linen='#faebdf',paper='#ffffff',muted='#744657';
const dark={bg:ink,color:cream,bold:true},light={bg:cream,color:ink},hot={bg:red,color:paper,bold:true},
  plum={bg:wine,color:cream,bold:true},left={align:'left',indent:1},int={numFmt:'#,##0'},
  percent={numFmt:'0.00%'},headline={...hot,...left,size:22},label={...dark,...left,size:13,color:gold};
const col=x=>String.fromCharCode(65+x);
const positions=a=>Object.fromEntries(a.entries());
function sheet(name,widths,heights,tabColor=wine,freezeRows=0){
  return {name,rows:[],merges:[],styles:{},charts:false,tabColor,hideGrid:true,
    widths:positions(widths),heights:positions(heights),freezeRows,
    print:{paper:'A4',fit:'page',orientation:'landscape',headings:false,grid:false},
    page:{horizontalCentered:true,verticalCentered:true}};
}
function cell(t,n,x,value,style={},last=x){
  while(t.rows.length<n)t.rows.push([]);
  const row=t.rows[n-1];
  while(row.length<=last)row.push('');
  row[x]=String(value);
  if(x!==last)t.merges.push([x,n-1,last,n-1]);
  for(let k=x;k<=last;k++)t.styles[col(k)+n]={font:'Arial',size:14,align:'center',...light,...style};
}
function band(t,n,values,style=dark,start=0){
  values.forEach((v,i)=>cell(t,n,i+start,v,{...style,...i?{}:left}));
}
function bar(range,max='Max',color=gold){
  return {range,rule:{type:'DataBar',min:{Num:0},max,minLength:0,maxLength:96,
    positive_color:color,negative_color:red,show_value:true,is_gradient:false}};
}
module.exports={ink,wine,red,rose,gold,cream,linen,paper,muted,dark,light,hot,plum,left,int,percent,headline,label,col,sheet,cell,band,bar};

"use strict";
// A working PivotTable and GETPIVOTDATA dashboard over the same 90 receipts
// as Tack Room. The example uses the normal PivotTable creation path.
function grandstandWorkbook(){
  const source=tackRoomWorkbook(),previous=book,live=model;
  source.name='Grandstand';
  source.sheets.shift();
  source.macros=[{name:'All categories',source:'SHEET "Grandstand"\nSET B2 All\nASSERT =B3=SUM(Orders[Sales])'}];
  let layout;
  try{
    book=source;model=freshModel();
    layout=buildPivotLayout({
      name:'BranchSales',at:[0,6],source:{sheet:'Ledger',table:'Orders',range:[0,0,8,90]},
      rowFields:['Category','Item'],colFields:['Branch'],values:[
        pivotValue('Sales','SUM','Revenue'),pivotValue('Profit','SUM','Gross profit')
      ],pages:[],totals:true,subtotals:true
    });
  }finally{book=previous;model=live}
  const {view,styles,data}=layout,bottom=view.range[3];
  const report=sheet('Grandstand',[...seq(6).map(()=>[]),...data]);
  const widths=[134,163,...Array(8).fill(109)];
  Object.assign(report,{pivotViews:[view],styles,widths:Object.fromEntries(widths.map((v,i)=>[i,v])),
    hideGrid:true,freezeRows:4,freezeCols:2,merges:[],heights:{0:47,1:34,2:40,3:32,4:13,5:31,6:29,7:28},
    print:{orientation:'landscape',fit:'page',grid:false}});
  const dark='#221a1e',wine='#521426',red='#bc1637',ink='#302327',cream='#fffaf5',
    soft='#f9edf0',rose='#f3ccd5',white='#ffffff',gold='#ffd6a9';
  const style=(x,y,props)=>Object.assign(report.styles[ref(x,y)]??={},props);
  function band(x,y,last,text,props){
    if(last!==x)report.merges.push([x,y,last,y]);
    put(report,x,y,text);
    for(let k=x;k<=last;k++)style(k,y,props);
  }
  const title={bold:true,color:white,bg:dark,align:'left'};
  band(0,0,1,'Grandstand',{...title,size:23,bg:red});
  band(2,0,7,'TACK ROOM     /     SALES BY BRANCH',{...title,size:13});
  band(8,0,9,'JAN – JUN  2026',{...title,color:gold,align:'center'});
  band(0,1,0,'Category',{...title,bg:wine});
  band(1,1,1,'All',{...title,color:wine,bg:rose});
  report.validations=[{range:[1,1,1,1],kind:'list',options:['All','Tack','Apparel','Care']}];
  band(0,2,0,'Revenue',{bold:true,color:ink,bg:cream,size:16});
  band(0,3,0,'Gross profit',{bold:true,color:wine,bg:soft});
  for(let j=0;j<4;j++){
    const x=2+j*2,branch=view.cols[j*2].items[0]?.value;
    band(x,1,x+1,branch||'Share of total',{...title,bg:branch?wine:red,align:'center'});
    for(const [row,measure] of [[2,'Sales'],[3,'Profit']]){
      const field='GETPIVOTDATA("'+measure+'",$A$7'+(branch?',"Branch",'+col(x)+'$2':'');
      const formula='=IF($B$2="All",'+field+'),'+field+',"Category",$B$2))';
      const style={size:row===2?19:14,align:'center',bold:true};
      if(branch)band(x,row,x+1,formula,{...style,format:'currency',decimals:0,color:row===2?ink:wine,bg:row===2?cream:soft});
      else{
        band(1,row,1,formula,{...style,format:'currency',decimals:0,color:white,bg:row===2?red:wine});
        band(x,row,x+1,'=IFERROR(B'+(row+1)+'/'+field+'),0)',{...style,numFmt:'0.0%',color:white,bg:row===2?red:wine});
      }
    }
  }
  band(0,4,9,'',{bg:cream});
  band(0,5,1,'ALL CATEGORIES',{...title,bg:red,size:12});
  band(2,5,9,'Double-click any amount below to see the orders behind it.',{...title,size:12,color:gold});
  for(let j=0;j<4;j++){
    const x=2+j*2;
    band(x,6,x+1,view.cols[j*2].items[0]?.value||'Grand total',{...title,align:'center',bg:j===3?red:wine});
    // Both value fields point to the same merged branch heading.
    for(let y=8;y<=bottom;y++)put(report,x+1,y,report.rows[y][x+1].replaceAll(col(x+1)+'$7',col(x)+'$7'));
  }
  band(0,6,1,'Product mix',{...title,bg:wine});
  for(let x=0;x<10;x++)style(x,7,{bg:x>=8?wine:dark,color:white,size:12,align:x<2?'left':'right'});
  for(let y=8;y<=bottom;y++){
    const total=view.rows[y-8].items.length<2,grand=y===bottom;
    report.heights[y]=grand?36:total?30:26;
    for(let x=0;x<10;x++){
      style(x,y,{color:grand?white:total||x>=8?wine:ink,
        bg:grand?(x>=8?red:dark):total?(x>=8?rose:soft):x>=8?'#fcf2ef':y%2?cream:white,
        bold:total||x===0||x===8,align:x<2?'left':'right',size:grand?14:12});
    }
  }
  report.notes={B2:'Choose a category to update the numbers above the pivot.',A7:'Use Data → Edit pivot table to change the fields. Refresh to include new items.'};
  source.sheets.unshift(report);
  return source;
}
function openGrandstand(){loadBook(grandstandWorkbook());select(1,1)}

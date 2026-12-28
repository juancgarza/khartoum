'use strict';
// Preserve the paired evidence as literals. Rebuild the allocation a
// second way in ordinary Excel formulas, one row per order of changes.
// Only internal addresses below are ever interpolated into formulas.
function changeReport(data){
  const n=data.inputs,rows=data.items,all=data.combinations-1;
  const common={prefix:'Change',scope:'Result cell    /    '+data.address+'      ·      '+
    data.combinations+' combinations checked in both files      ·      '+data.orders+' orders',
    note:changeSavedSummary(data.savedResults)+(data.resultType?'    /    Excel '+data.dateSystem+' · Effects in days. Text and calendar inputs omitted.':
      '    /    Text, dates, source formulas and file names omitted.'),
    empty:'No inputs changed on the paths to this result.'};
  const tab=(...args)=>snapshotReportSheet(common,...args);
  const ids=rows.map((_,j)=>j);
  const shown=(item,current)=>(current?item.current:item.earlier)??changeLiteralLabel(item,current);
  const code=j=>'Input '+(j+1);
  const trials=tab('Trials','03    /    Paired calculations',
    ['Trial',...ids.map(code),'Earlier file','Current file','Difference'],
    [90,...ids.map(()=>146),156,156,150],
    data.trials.map(({mask,result,earlierResult})=>[mask+1,...rows.map((e,j)=>shown(e,!!(mask&(1<<j)))),earlierResult,result]),
    'These are recalculated results. Trial 1 uses earlier inputs. The last trial uses current inputs. Keep this sheet in order.');
  // Keep literal trial positions fixed. This is a source grid rather than
  // a sortable table, since every order below references its rows.
  delete trials.tables;
  for(let j=0;j<n+4;j++){
    trials.styles[ref(j,4)]={bg:'#66132e',color:'#fff7e8',bold:true};
    for(let mask=0;mask<=all;mask++){
      const latest=j>0&&j<=n&&mask&(1<<(j-1));
      trials.styles[ref(j,mask+5)]={bg:latest?'#fce4c4':mask%2?'#f7f1e5':'#fffaf2',color:'#351526'};
    }
  }
  for(let y=5;y<=5+all;y++)put(trials,n+3,y,'='+ref(n+2,y)+'-'+ref(n+1,y));
  const changes=tab('Contributions','01    /    Why the result changed',
    ['Input','Earlier','Current','Blood','Order mean','Lowest','Highest','If restored'],
    [223,112,112,133,154,115,115,164],
    rows.map(e=>[e.address,shown(e,false),shown(e,true),e.effect]),
    'Compare full precision with the mean across all orders. The final column tests one earlier input at a time.');
  const paths=tab('Paths','02    /    Input to result',['Input','Step','Cell','Role'],[120,98,380,239],
    rows.flatMap((item,j)=>item.path.map((address,k)=>[code(j),k+1,address,k===0?'Input':k===item.path.length-1?'Result':'Formula'])),
    'Read one path per input from top to bottom. One input may feed more than one formula.');
  const sheets=[changes,paths,trials];
  if(n){
    const orderRows=[],links=[];
    function orders(mask,sequence,steps){
      if(mask===all){
        orderRows.push([sequence.map(j=>j+1).join(' → ')]);
        links.push(steps);
        return;
      }
      for(const j of ids)if(!(mask&(1<<j))){
        const next=mask|(1<<j),targets=steps.slice();
        targets[j]=[mask,next];
        orders(next,[...sequence,j],targets);
      }
    }
    orders(0,[],[]);
    const walks=tab('Orders','04    /    Order by order',['Order of inputs',...ids.map(code),'Sum'],
      [224,...ids.map(()=>182),133],orderRows,
      'Each effect is the difference between two trials that differ in just one input. Each row must sum to the full change.');
    const at=mask=>'Trials!'+ref(n+2,mask+5);
    links.forEach((steps,k)=>{
      steps.forEach(([before,after],j)=>put(walks,j+1,k+5,'='+at(after)+'-'+at(before)));
      put(walks,n+1,k+5,'=SUM(B'+(k+6)+':'+ref(n,k+5)+')');
    });
    for(const j of ids){
      const range='Orders!'+ref(j+1,5)+':'+ref(j+1,links.length+4);
      for(const [k,fn] of ['AVERAGE','MIN','MAX'].entries())put(changes,4+k,j+5,'='+fn+'('+range+')');
      put(changes,7,j+5,'='+at(all^(1<<j)));
    }
    sheets.push(walks);
  }
  const y=7+n;
  for(const [x,v] of ['Total change','=Trials!'+ref(n+2,5),'=Trials!'+ref(n+2,5+all),
    n?'=SUM(D6:D'+(5+n)+')':'0',n?'=SUM(E6:E'+(5+n)+')':'0'].entries()){
    put(changes,x,y,v);
    changes.styles[ref(x,y)]={bold:true,bg:'#251621',color:'#ffdc96'};
  }
  put(changes,0,y+1,'Unallocated difference');
  for(const x of [3,4])put(changes,x,y+1,'='+ref(2,y)+'-'+ref(1,y)+'-'+ref(x,y));
  if(data.resultType){
    for(let row=5;row<=5+all;row++){
      for(const x of [n+1,n+2])changeResultStyle(trials,x,row,data);
      changeIntervalStyle(trials,n+3,row);
    }
    for(let row=5;row<5+n;row++){
      changeResultStyle(changes,7,row,data);
      for(let x=3;x<=6;x++)changeIntervalStyle(changes,x,row);
    }
    if(n)for(let row=5;row<5+data.orders;row++)for(let x=1;x<n+2;x++)changeIntervalStyle(sheets[3],x,row);
    for(const x of [1,2])changeResultStyle(changes,x,y,data);
    for(const row of [y,y+1])for(const x of [3,4])if(n||x===3||row===y+1)changeIntervalStyle(changes,x,row);
  }
  return {name:'Change evidence',index:0,sheets,...(data.dateSystem==='1904'?{date1904:true}:{})};
}

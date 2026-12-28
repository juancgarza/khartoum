"use strict";
// Excel scenarios store constants for at most 32 changing cells on one tab.
// A summary is a snapshot. Editing or opening it never replays the scenarios.
function scenarioAddresses(text,resolve=true,limit=32){
  const list=new Set();
  for(const piece of text.split(/[,;]/)){
    const {i,range}=resolve?sourceArea(piece):{i:book.index,range:rangeOf(piece)};
    if(i!==book.index)throw Error('Use cells from this worksheet.');
    safeArea(...range,limit);
    const [l,t,r,d]=range;
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
      list.add(ref(x,y));
      if(list.size>limit)throw Error('Select at most '+limit+' scenario cells.');
    }
  }
  return [...list];
}
function checkScenario(item,seen){
  const {name,inputs,comment,hidden,locked}=item;
  if(typeof name!=='string'||!name.trim()||Array.from(name).length>255||seen.has(name.toUpperCase()))
    throw Error('Use a unique scenario name with at most 255 characters.');
  if(comment!=null&&(typeof comment!=='string'||comment.length>1024)||
    [hidden,locked].some(v=>v!=null&&typeof v!=='boolean'))throw Error('Invalid scenario properties.');
  if(!Array.isArray(inputs)||!inputs.length||inputs.length>32)throw Error('Choose 1 to 32 changing cells.');
  const used=new Set();
  for(const {address,value} of inputs){
    if(typeof address!=='string'||whatIfAddress(address)!==address||used.has(address))throw Error('Use distinct changing cells.');
    if(typeof value!=='string'||value.length>32767||inputText(value).startsWith('='))
      throw Error('Use a constant in '+address+'. Start formula-like text with an apostrophe.');
    used.add(address);
  }
  seen.add(name.toUpperCase());
}
function validateScenarios(s){
  if(s.scenarios!=null&&!Array.isArray(s.scenarios))throw Error('Invalid scenario list.');
  const seen=new Set();
  for(const item of s.scenarios||[])checkScenario(item,seen);
  for(const i of [s.scenarioIndex,s.scenarioShown])
    if(i!=null&&(!Number.isInteger(i)||!s.scenarios?.[i]))throw Error('Invalid saved scenario.');
  if(s.scenarioResults!=null&&(!Array.isArray(s.scenarioResults)||s.scenarioResults.length>32||
    s.scenarioResults.some(v=>typeof v!=='string'||whatIfAddress(v)!==v)))throw Error('Invalid scenario results.');
}
function scenarioTrial(item,now=Date.now()/86400000+25569){
  checkScenario(item,new Set());
  const test=trialModel(),checks=[];
  for(const {address,value} of item.inputs){
    const [x,y]=changingCell(address);
    checks.push({x,y,v:value});
    test.setUserInput(book.index,y+1,x+1,value);
  }
  test.calculate(now);
  validationSnapshot(checks,test);
  return test;
}
function saveScenario(item,prior){
  const s=current(),items=s.scenarios||[],index=prior?items.indexOf(prior):items.length;
  if(index<0)throw Error('Reopen this scenario.');
  checkScenario(item,new Set(items.filter(v=>v!==prior).map(v=>v.name.toUpperCase())));
  scenarioTrial(item);
  change(()=>{
    (s.scenarios??=[])[index]=item;
    s.scenarioIndex=index;
    if(s.scenarioShown===index)delete s.scenarioShown;
  },true);
}
function showScenario(item,results){
  const s=current(),index=s.scenarios?.indexOf(item)??-1;
  if(index<0)throw Error('Reopen this scenario.');
  scenarioTrial(item);
  change(()=>{
    for(const {address,value} of item.inputs)set(...position(address),value);
    s.scenarioIndex=index;s.scenarioShown=index;
    if(results)s.scenarioResults=results;
  });
}
function deleteScenario(item){
  const s=current(),index=s.scenarios?.indexOf(item)??-1;
  if(index<0)throw Error('Reopen this scenario.');
  change(()=>{
    s.scenarios.splice(index,1);
    for(const key of ['scenarioIndex','scenarioShown']){
      if(s[key]===index)delete s[key];
      else if(s[key]>index)s[key]--;
    }
    if(!s.scenarios.length){delete s.scenarios;delete s.scenarioResults}
  },true);
}
function summaryConstant(cell){
  if(!cell)return '';
  if(cell.type===2)return excelLiteral(cell.text);
  return cell.text;
}
function scenarioSummary(results){
  const s=current(),list=s.scenarios||[],index=book.index;
  if(!list.length)throw Error('Save a scenario first.');
  if(book.sheets.length>=maxSheets)throw Error('Make room for a new worksheet.');
  const changing=[...new Set(list.flatMap(item=>item.inputs.map(c=>c.address)))];
  const width=list.length+2,height=6+changing.length+results.length;
  safeArea(0,0,width-1,height-1);
  const out=sheet(uniqueName('Scenario Summary'),[]);
  Object.assign(out,{widths:{0:220},heights:{0:42,1:32,2:29},merges:[[0,0,width-1,0]],hideGrid:true,
    freezeRows:2,freezeCols:1,print:{orientation:'landscape',fit:'width',grid:false}});
  const title={bold:true,color:'#ffffff',bg:'#311823',align:'left'};
  const accent={...title,bg:'#b41940'},head={...title,bg:'#551c32'};
  function cell(x,y,v,props){
    put(out,x,y,v);
    out.styles[ref(x,y)]={...props};
  }
  const split=3+changing.length;
  const now=Date.now()/86400000+25569;
  for(let x=0;x<width;x++){
    const item=list[x-2],test=item?scenarioTrial(item,now):model;
    const name=x===0?'Cell':x===1?'Current values':item.name;
    if(x)out.widths[x]=Math.min(360,Math.max(143,name.length*8+22));
    cell(x,0,x?'':excelLiteral('Scenario summary   /   '+s.name),{...title,size:17});
    cell(x,1,excelLiteral(name),x===1?accent:head);
    cell(x,2,x?'':'Changing cells',title);
    cell(x,split,x?'':'Result cells',accent);
    const values=(addresses,first,result)=>addresses.forEach((address,j)=>{
      const [cx,cy]=position(address),st=s.styles[address]||EMPTY_STYLE;
      const changed=item?.inputs.some(c=>c.address===address),y=first+j;
      out.heights[y]=result?32:28;
      let value=address;
      if(x)value=summaryConstant(test.getCell(index,cy+1,cx+1));
      else{
        const left=cx?model.getCell(index,cy+1,cx):null;
        if(left?.type===2&&left.text.length<=18)value=excelLiteral(left.text+'  ·  '+address);
      }
      const bg=result?'#fae4eb':changed?'#fff3d9':j%2?'#fffaf6':'#f5f1f1';
      cell(x,y,value,{bg,bold:!x||result,color:changed||result?'#841434':'#301a23',align:x?'right':'left',
        ...(x&&decimalFormat(st)?{numFmt:decimalFormat(st)}:{})});
    });
    values(changing,3,false);
    values(results,split+1,true);
  }
  const note=split+2+results.length;
  out.merges.push([0,note,width-1,note]);
  cell(0,note,'Snapshot of saved inputs and results. Rebuild after edits.',{color:'#70545d',italic:true});
  rememberTab();
  change(()=>{
    s.scenarioResults=results;
    book.sheets.push(out);
    book.index=book.sheets.length-1;
    a={x:0,y:0};b={...a};
  });
  switchTo(book.index);
}

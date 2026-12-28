"use strict";
// A snapshot follows Excel's Advanced Filter semantics. Editing criteria
// leaves the current visibility alone until the user asks to reapply.
function advancedArea(value,origin=book.index,list=false){
  value=value.trim();
  if(!value)throw Error('Select a list with a header row.');
  const table=list&&tableByName(value);
  const source=table?{i:table.i,range:table.table.range.slice()}:sourceArea(value,origin);
  if(table?.table?.totals)source.range[3]--;
  const {i,range}=source;
  safeArea(...range);
  return {i,range,ref:nameAddress(range,book.sheets[i])};
}
function advancedLabel(value){
  if(!value)return '';
  try{
    const {i,range}=sourceArea(value);
    return (i===book.index?'':quoteSheet(book.sheets[i].name)+'!')+selectionAddress(range);
  }catch{return value}
}
function advancedMatches({list,criteria='',copyTo='',unique=false},origin=book.index){
  const data=advancedArea(list,origin,true),[l,t,r,d]=data.range,source=book.sheets[data.i];
  const test=criteria.trim()?advancedArea(criteria,origin):null;
  const target=copyTo.trim()?advancedArea(copyTo,origin):null;
  if(!target&&data.i!==origin)throw Error('To filter in place, open the worksheet containing the list.');
  if(target&&target.i!==origin)throw Error('Copy to the current sheet. Open the destination sheet to extract from another sheet.');
  if(t===d)throw Error('Include the headings and at least one record in the list.');
  const get=(x,y)=>model.getCell(data.i,y+1,x+1);
  const columns=seq(r-l+1).map(j=>l+j);
  const headings=columns.map(x=>get(x,t)?.text||'');
  if(headings.some(text=>!text.trim()))throw Error('Each list column needs a heading.');
  let output=columns,project=false,bits;
  if(test){
    if(test.range[3]===test.range[1])throw Error('Include the headings and at least one row of criteria.');
    if(test.i===data.i&&overlap(test.range,data.range))throw Error('Keep the criteria separate from the list.');
    if((d-t+1)*(test.range[2]-test.range[0]+1)*(test.range[3]-test.range[1]+1)>20000000)throw Error('Use a smaller list or a narrower criteria range.');
    try{
      [[{text:bits}]]=model.probe([{i:data.i,x:l,y:t,advanced:true,formula:data.ref+'\t'+test.ref}]);
      if(bits.length!==d-t||/[^01]/.test(bits))throw Error('Incomplete filter result.');
    }catch(e){
      if(e.message==='#VALUE!')throw Error('Use a list heading above each condition. For a formula, use a blank or different heading.');
      if(e.message==='#SIZE!')throw Error('Use a smaller list or simpler criteria.');
      throw e;
    }
  }
  if(target){
    const [a,b,c,z]=target.range;
    if(z!==b)throw Error('Choose one destination cell or a single row of headings.');
    const labels=seq(c-a+1).map(j=>model.getCell(origin,b+1,a+j+1)?.text||'');
    if(labels.some(Boolean)){
      project=true;
      const keys=headings.map(h=>h.toUpperCase());
      output=labels.map(h=>{
        const j=keys.indexOf(h.toUpperCase());
        if(j<0)throw Error('Choose an empty cell or copy list headings into the destination row first.');
        return l+j;
      });
    }else if(a!==c&&labels.length!==columns.length)throw Error('Select one empty cell or enter the headings to extract.');
  }
  const rows=[],hidden=[],seen=new Set();
  function display(cell,x,y){
    if(!cell)return '';
    return renderedValue(cell.text,cell.type===1?+cell.text:null,source.styles[ref(x,y)]||{});
  }
  for(let y=t+1;y<=d;y++){
    if(bits&&bits[y-t-1]==='0'){hidden.push(y);continue}
    if(unique){
      const key=JSON.stringify(output.map(x=>display(get(x,y),x,y).toUpperCase()));
      if(seen.has(key)){hidden.push(y);continue}
      seen.add(key);
    }
    rows.push(y);
  }
  let dest;
  if(target){
    const [x,y]=target.range;
    dest=[x,y,x+output.length-1,y+rows.length];
    safeArea(...dest);
    if([data,test].some(s=>s?.i===origin&&overlap(dest,s.range)))throw Error('Choose an output separate from the list and criteria.');
  }
  const sample=[t,...rows.slice(0,5)].map(y=>output.slice(0,8).map(x=>display(get(x,y),x,y)));
  const settings={list:data.ref,unique:!!unique};
  if(test)settings.criteria=test.ref;
  if(target)settings.extract=nameAddress([dest[0],dest[1],dest[2],dest[1]],book.sheets[origin]);
  return {data,settings,output,rows,hidden,dest,sample,project,total:d-t};
}
function applyAdvanced(result,overwrite=false){
  const s=current(),{settings,rows,hidden,dest,data,output,project,total}=result;
  const hits=rows.length.toLocaleString('en-US')+' of '+total.toLocaleString('en-US')+' records';
  if(!dest){
    requireAction(s,'autoFilter');
    change(()=>{s.advanced={...settings,hidden}});
    selectRect([data.range[0],data.range[1],data.range[2],data.range[1]],true);
    notice(hits+' matched · Data → Reapply filters to refresh');
    return;
  }
  const [l,t]=dest,source=book.sheets[data.i];
  if(s.tables?.some(table=>overlap(dest,table.range)))throw Error('Choose a destination outside Excel tables.');
  areaRange(dest,(x,y)=>{
    if(project&&y===t)return;
    fillCheckCell(x,y);
    if(!overwrite&&raw(x,y))throw Error(ref(x,y)+' contains data. Choose empty cells or allow replacement.');
  });
  change(()=>{
    const all=[data.range[1],...rows];
    for(let i=project?1:0;i<all.length;i++)for(const [j,x] of output.entries()){
      const y=all[i],cell=model.getCell(data.i,y+1,x+1);
      set(l+j,t+i,pivotLiteral(cell));
      const fmt=source.styles[ref(x,y)];
      if(fmt&&(fmt.numFmt||fmt.format||fmt.decimals!=null)){
        const st=s.styles[ref(l+j,t+i)]??={};
        for(const key of ['format','numFmt','decimals'])if(fmt[key]!=null)st[key]=fmt[key];else delete st[key];
      }
    }
    // A copy never changes the source filter or its reapply criteria.
    if(!s.advanced?.hidden&&!sheetProtected(s))s.advanced=settings;
  });
  selectRect(dest,true);notice('Copied '+hits+' to '+selectionAddress(dest));
}
function refreshAdvanced(s){
  if(!s.advanced?.hidden)return;
  const {hidden}=advancedMatches(s.advanced);
  s.advanced.hidden=hidden;
}

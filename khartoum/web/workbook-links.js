"use strict";
// XLSX stores an external workbook as an index in brackets. A matching name
// in the open file is never enough to bind it. The user picks a replacement.
// This module does not read relationship URLs or fetch any data.
function localLinkFormula(value,visit){
  const text=inputText(value);
  if(!text.startsWith('=')||!/\[\d+\]/.test(text))return value;
  const cells=editReferences(text,({raw,prefix},parts,sheet)=>{
    if(!parts.length||!sheet?.startsWith('['))return;
    const match=/^(\[\d+\])(.+)$/.exec(sheet);
    if(!match)return;
    const local=visit('sheet',match[1],match[2],null,parts);
    if(local)return quoteSheet(local)+'!'+raw.slice(prefix.length);
  });
  const next=mapStructured(cells,item=>{
    if(!item.external)return;
    const local=visit('table',item.external.slice(0,-1),item.name,item.spec);
    if(local)return local+item.spec;
  });
  return next===text?value:next;
}
function workbookLinkKey(type,id,name){return JSON.stringify([type,id,name.toUpperCase()])}
function workbookLinkGroups(records=workbookFormulas()){
  return finishWorkbookSteps(workbookLinkSteps(records));
}
function* workbookLinkSteps(records){
  const groups=new Map();
  let n=0;
  for(const record of records){
    if(++n%128===0)yield;
    const {source,field,implicit}=record;
    const value=(implicit?'=':'')+source[field];
    localLinkFormula(value,(type,id,name,spec,points)=>{
      const key=workbookLinkKey(type,id,name);
      if(!groups.has(key))groups.set(key,{type,id,name,entries:[],columns:new Set(),points:new Set(),regions:new Map()});
      const link=groups.get(key);
      if(points){
        const {column:c,row:r}=points[0];
        if(points.length===1)link.points.add(ref(c-1,r-1));
        else{
          const {column:d,row:s}=points[1],area=[Math.min(c,d)-1,Math.min(r,s)-1,Math.max(c,d)-1,Math.max(r,s)-1];
          link.regions.set(area.join(','),area);
        }
      }
      if(link.entries.at(-1)!==record)link.entries.push(record);
      if(spec)for(const {column} of selectorTerms(spec))if(column!=null)link.columns.add(column);
    });
  }
  return [...groups.values()];
}
function replaceWorkbookLink(link,destination,value){
  return localLinkFormula(value,(type,id,name)=>{
    if(type===link.type&&id===link.id&&name.toUpperCase()===link.name.toUpperCase())return destination;
  });
}
function workbookLinksPanel(){
  const links=workbookLinkGroups();
  if(!links.length){
    const ui=panel('Workbook links',null);
    ui.dialog.classList.add('link-panel');ui.open(workbookSourceActions(ui));return;
  }
  const from=selectInput('Workbook link',links.map(({type,id,name,entries},index)=>
    [index,id+(type==='table'?'!':'')+name+' · '+type+' · '+entries.length]),0);
  const to=selectInput('Local source',[]),summary=element('small'),preview=element('div','link-examples');
  let snapshot;
  const p=panel('Workbook links','Reconnect',()=>reconnectWorkbookLink(links[+from.value],to.value,snapshot));
  p.dialog.classList.add('link-panel');
  function show(){
    const link=links[+from.value],count=link.entries.length;
    p.ok.disabled=!to.value;preview.replaceChildren();
    const saved=to.value===snapshotChoice;
    const destination=saved?snapshot.name:to.value;
    p.ok.textContent=saved?'Import and reconnect':'Reconnect';
    if(!to.value){
      summary.textContent=link.type==='table'?'Choose a table with matching columns. Required headings include '+[...link.columns].slice(0,6).join(', ')+'.':
        'Choose the sheet that contains the source values. Cell addresses stay the same.';
      return;
    }
    summary.textContent=count+' formula'+(count===1?'':'s')+' will change, including any names and column formulas.';
    if(saved){
      summary.textContent+=' Import '+snapshot.cells.size.toLocaleString()+' saved values into “'+destination+'”. They may be incomplete or out of date. Missing cells stay blank.'+
        (snapshot.refreshError?' Excel reported a refresh error.':'');
      const sample=element('div','link-snapshot');
      for(const [addr,input] of [...snapshot.cells].slice(0,4)){
        sample.append(element('code','',addr),element('span','',input.replace(/^'/,'')));
      }
      preview.append(sample);
    }
    for(const {i,x,y,title,implicit,source,field} of link.entries.slice(0,3)){
      const old=(implicit?'=':'')+source[field];
      preview.append(element('strong','',title||book.sheets[i].name+'!'+ref(x,y)),
        element('code','before',old),element('code','after',replaceWorkbookLink(link,destination,old)));
    }
  }
  function options(){
    const link=links[+from.value];
    to.replaceChildren(new Option('Choose a local '+link.type+'…',''));
    snapshot=savedLinkSource(link);
    if(snapshot){
      const opt=new Option('Saved snapshot · '+snapshot.cells.size.toLocaleString()+' values',snapshotChoice);
      opt.disabled=book.sheets.length>=maxSheets;
      to.add(opt);
    }
    for(const s of book.sheets){
      if(link.type==='sheet')to.add(new Option(s.name+(s.hidden?' · hidden':''),s.name));
      else for(const t of s.tables||[]){
        const keys=new Set(t.columns.map(c=>c.name.toUpperCase()));
        const compatible=[...link.columns].every(name=>keys.has(name.toUpperCase()));
        const option=new Option(t.name+' · '+s.name+(compatible?'':' · missing columns'),t.name);
        option.disabled=!compatible;to.add(option);
      }
    }
    show();
  }
  from.onchange=options;to.onchange=show;
  const choose=action('Choose workbook…',()=>{p.dialog.close();fileLinkPanel(links[+from.value])},'outline','FolderOpen');
  p.content.append(element('small','','Choose a local source, saved values in this XLSX or a file on your device.'),
    labelled('External source',[from]),choose,labelled('Use data from',[to]),summary,preview);
  if(workbookSnapshots.has(book))p.content.append(action('Review saved sources…',()=>{
    p.dialog.close();agentWorkbench('sources');
  },'outline','FileClock'));
  workbookSourceActions(p);
  options();p.open(from);
}

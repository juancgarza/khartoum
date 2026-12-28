"use strict";
const issueTitles={
  evalError:'Formula error',numberStoredAsText:'Number stored as text',
  formula:'Inconsistent formula',formulaRange:'Omitted cells',
  calculatedColumn:'Calculated column exception',emptyCellReference:'Empty input',
  unlockedFormula:'Unlocked formula',listDataValidation:'Invalid table value'
};
let errorTool;
function ignoredIssue(s,x,y,kind){
  return !!s.ignoredErrors?.some(item=>inRect(x,y,item.range)&&item.flags.includes(kind));
}
function checkNumberText(text){
  return text&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text)&&Number.isFinite(+text);
}
function quickIssue(s,x,y,cell,formula){
  if(cell?.type===16&&formula&&!ignoredIssue(s,x,y,'evalError'))return 'evalError';
  if(cell?.type===2&&!formula&&checkNumberText(cell.text)&&!ignoredIssue(s,x,y,'numberStoredAsText'))return 'numberStoredAsText';
}
function oddFormula(s,x,y,source){
  for(const [dx,dy] of [[0,1],[1,0]]){
    if(x<dx||y<dy)continue;
    const before=inputText(cellSource(x-dx,y-dy,s)),after=inputText(cellSource(x+dx,y+dy,s));
    if(!before.startsWith('=')||!after.startsWith('='))continue;
    const expected=translated(before,dx,dy);
    if(expected===source||expected.includes('#REF!'))continue;
    if(translated(after,-dx,-dy)===expected)return expected;
  }
}
function omittedRange(i,x,y,source){
  const match=/^=(SUM|AVERAGE|COUNT|COUNTA|MAX|MIN|PRODUCT)\(([A-Z]+\d+):([A-Z]+\d+)\)$/i.exec(source);
  if(!match)return;
  const [l,t]=position(match[2].toUpperCase()),[r,d]=position(match[3].toUpperCase());
  if(r>=maxCols||d>=maxRows||l>r||t>d)return;
  const num=(x,y)=>model.getCellType(i,y+1,x+1)===1;
  if(x===l&&l===r&&y>d+1&&y-d<128){
    for(let z=d;z<y;z++)if(!num(x,z))return;
    return '='+match[1]+'('+match[2]+':'+ref(x,y-1)+')';
  }
  if(y===t&&t===d&&x>r+1&&x-r<128){
    for(let z=r;z<x;z++)if(!num(z,y))return;
    return '='+match[1]+'('+match[2]+':'+ref(x-1,y)+')';
  }
}
function sheetIssues(i,kind){
  const s=book.sheets[i],results=[],checks=[];
  if(!s||s.hidden)return results;
  const want=flag=>kind==='all'||flag===kind;
  function issue(x,y,flag,message,repair,fix){
    if(!want(flag)||ignoredIssue(s,x,y,flag)||concealedCell(s,x,y))return;
    results.push({x,y,id:auditId(i,x,y),flag,message,repair,fix});
  }
  for(const [key,source] of model.inputs[i]){
    const x=key%maxCols,y=Math.floor(key/maxCols);
    if(concealedCell(s,x,y))continue;
    const formula=source.startsWith('='),cell=model.results[i].cells.get(key);
    const problem=quickIssue(s,x,y,cell,formula);
    if(problem==='evalError')issue(x,y,problem,cell.text+' · '+(errorsByValue[cell.text]||'Review the formula and its inputs.'));
    if(problem==='numberStoredAsText'){
      const digits=cell.text.replace(/\D/g,'').length;
      issue(x,y,problem,'Text can be skipped by arithmetic functions. Keep identifiers and leading zeroes as text.',
        digits<=15?String(+cell.text):undefined,'Convert to number');
    }
    const t=tableAt(x,y,s);
    if(t&&inRect(x,y,tableBody(t))){
      const [l,top]=tableBody(t),definition=t.columns[x-l].formula;
      if(definition&&want('calculatedColumn')&&!concealedCell(s,x,top)){
        const expected=translated(definition,0,y-top);
        if(source!==expected)issue(x,y,'calculatedColumn','The entry differs from the calculated column.',expected,'Restore column formula');
      }
      if(want('listDataValidation')){
        const rule=s.validations?.find(rule=>inRect(x,y,rule.range));
        if(rule)checks.push({x,y,i,rule,v:source});
      }
    }
    if(!formula||cell?.type===16)continue;
    if(want('formula')&&!t){
      const expected=oddFormula(s,x,y,source);
      if(expected)issue(x,y,'formula','The two neighboring formulas follow a different pattern.',expected,'Match neighbors');
    }
    if(want('formulaRange')){
      const expected=omittedRange(i,x,y,source);
      if(expected)issue(x,y,'formulaRange','The range ends before adjacent numbers.',expected,'Include omitted cells');
    }
    if(want('unlockedFormula')&&lockSetting(s,x,y,'locked')===false)
      issue(x,y,'unlockedFormula','The formula can be changed even when sheet protection is active.');
    if(kind==='emptyCellReference'){
      for(const {i:tab,range:[l,t,r,d]} of directReferences(source,i,x,y)){
        if(l===r&&t===d&&!model.getCell(tab,t+1,l+1)&&!book.sheets[tab].hidden){
          issue(x,y,'emptyCellReference','The formula references an empty cell in '+book.sheets[tab].name+'!'+ref(l,t)+'.');
          break;
        }
      }
    }
  }
  if(checks.length)for(const {x,y,message} of validationResults(checks))issue(x,y,'listDataValidation',message);
  return results.sort((a,b)=>a.id-b.id);
}

function errorChecking(){
  if(errorTool){errorTool.expand();errorTool.refresh();return}
  clearArrows();
  const w=errorTool=sheetTool('Error checking','error-window',()=>{errorTool=null});
  let scanned=book,items=[],cursor=0;
  const scope=selectInput('Check range',[['tab','This sheet'],['all','Workbook']],'tab');
  const filter=selectInput('Check for',[['all','Standard checks'],...Object.entries(issueTitles)],'all');
  const count=element('small'),card=element('div','issue-box');
  const previous=button('Previous issue','ChevronLeft',()=>move(-1)),next=button('Next issue','ChevronRight',()=>move(1));
  const reset=action('Reset ignored',()=>change(()=>{
    for(const s of scope.value==='all'?book.sheets:[current()])delete s.ignoredErrors;
  },true));
  const scan=button('Check again','RefreshCw',()=>{cursor=0;w.refresh()});
  w.content.append(group(scope,filter,flexSpace(),scan),card,group(count,previous,next,flexSpace(),reset));
  function move(offset){
    if(!items.length)return;
    cursor=(cursor+offset+items.length)%items.length;
    const item=items[cursor];
    draw();
    attempt(()=>jumpAuditCell(item.id));
  }
  function draw(){
    previous.disabled=next.disabled=items.length<2;
    count.textContent=items.length?(cursor+1)+' of '+items.length:'No issues';
    const item=items[cursor];
    card.replaceChildren();
    if(!item){
      card.append(element('small','watch-empty','No issues found for these checks.'));
      return;
    }
    const {id,flag,message,repair,fix}=item,{s,x,y,addr,i}=auditPoint(id);
    const source=cellSource(x,y,s);
    const where=action(s.name+'!'+addr,()=>jumpAuditCell(id),'outline','Crosshair');
    const title=element('strong','',issueTitles[flag]);
    card.append(group(where,title),element('code','',source),element('small','',message));
    const ignore=action('Ignore error',()=>{
      change(()=>{(s.ignoredErrors??=[]).push({range:[x,y,x,y],flags:[flag]})},true);
    });
    const edit=action('Edit cell',()=>{jumpAuditCell(id);startEdit()},'outline');
    edit.disabled=!editableCell(s,x,y);
    const actions=group(edit,ignore);
    if(repair!=null){
      const replace=action(fix,()=>{
        jumpAuditCell(id);
        if(current()!==s||source!==raw(x,y))throw Error('This cell changed. Check again.');
        writeCells(()=>set(x,y,repair));
        focusGrid();
      },'primary','Check');
      replace.disabled=edit.disabled;
      card.append(element('small','','Suggested replacement'),element('code','suggestion',repair),replace);
    }
    if(auditSource(id))actions.append(action('Evaluate',()=>evaluationPanel(id),'outline'));
    if(flag==='evalError'&&model.getCell(i,y+1,x+1)?.text==='#SPILL!')
      actions.prepend(action('Inspect spill…',()=>{w.close();jumpAuditCell(id);inspectSpill()},'outline','Grid2X2'));
    if(flag==='evalError')actions.append(action('Trace error',()=>{w.close();jumpAuditCell(id);traceCell('error',id)},'outline'));
    card.append(actions);
  }
  w.refresh=()=>{
    if(scanned!==book){scanned=book;cursor=0}
    const indexes=scope.value==='all'?book.sheets.map((_,i)=>i):[book.index];
    items=indexes.flatMap(i=>sheetIssues(i,filter.value));
    cursor=Math.min(cursor,Math.max(0,items.length-1));
    reset.disabled=!indexes.some(i=>book.sheets[i].ignoredErrors?.length);
    draw();w.fit();
  };
  scope.onchange=filter.onchange=()=>{cursor=0;attempt(w.refresh)};
  try{w.refresh()}catch(e){w.close();throw e}
}
function refreshAuditing(){
  reviewTool?.refresh();
  watchTool?.refresh();
  if(errorTool)attempt(errorTool.refresh);
  if(spillWindow)attempt(spillWindow.refresh);
}
function markIssue(td,x,y,printing){
  if(printing)return;
  const cell=model.getCell(book.index,y+1,x+1);
  if(!cell||cell.type!==16&&cell.type!==2||concealedCell(current(),x,y))return;
  const formula=model.getCellContent(book.index,y+1,x+1).startsWith('=');
  const kind=quickIssue(current(),x,y,cell,formula);
  if(!kind)return;
  const mark=element('i','issue-marker');mark.setAttribute('aria-hidden','true');
  td.append(mark);
  td.title=issueTitles[kind]+' · Audit → Error checking\n'+td.title;
}

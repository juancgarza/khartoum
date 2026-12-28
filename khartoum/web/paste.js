"use strict";
const pasteKinds=[
  ['all','All'],['formulas','Formulas'],['values','Values'],['formats','Formats'],
  ['comments','Comments and notes'],['validation','Validation'],
  ['exceptBorders','All except borders'],['widths','Column widths'],
  ['formulasNumbers','Formulas and number formats'],['valuesNumbers','Values and number formats'],
  ['valuesFormats','Values and source formatting'],['sourceWidths','All with column widths'],
  ['merge','All, merge conditional formats'],['link','Link to source cells']
];
const pasteOperators={add:'+',subtract:'-',multiply:'*',divide:'/'};
function pasteOptions(opts){
  if(typeof opts==='string')opts=opts==='transpose'?{transpose:true}:{mode:opts};
  const {mode='all',operation='none',skip=false,transpose=false}=opts;
  if(!pasteKinds.some(([k])=>k===mode))throw Error('Unknown paste option.');
  const all=['all','exceptBorders','sourceWidths','merge'].includes(mode);
  const formats=all||['formats','valuesFormats'].includes(mode),numbers=mode.endsWith('Numbers');
  const values=mode.startsWith('values'),widths=mode==='widths'||mode==='sourceWidths';
  const content=all||values||mode.startsWith('formulas')||mode==='link';
  const canOperate=content&&mode!=='link';
  if(operation!=='none'&&(!canOperate||!Object.hasOwn(pasteOperators,operation)))throw Error('Choose a paste operation for values or formulas.');
  if(widths&&transpose)throw Error('Paste column widths without transposing the cells.');
  return {mode,all,formats,numbers,values,widths,content,canOperate,operation,skip,transpose};
}
// Compute coordinates before writing anything. Source and destination may
// overlap, contain filtered rows or use a repeating multi-cell pattern.
function pasteTargets(p,clip,cut){
  const mask=activeAreas(),[l,t,r,d]=rect(),filter=activeFilters().length;
  const across=p.transpose?clip.cells.length:clip.cells[0].length;
  const down=p.mode==='widths'?1:p.transpose?clip.cells[0].length:clip.cells.length;
  const items=[];
  function add(x,y,i,j){
    const c=p.transpose?clip.cells[i%across][j%down]:clip.cells[j%down][i%across];
    if(p.skip&&c.blank)return;
    if(p.mode!=='widths'&&mergeAt(x,y))throw Error('Unmerge the destination before pasting.');
    if(p.content){
      const type=model.getCellArrayStructure(book.index,y+1,x+1);
      if(type.DynamicChild||type.ArrayChild)throw Error('Edit the first cell of this array formula.');
    }
    items.push({c,x,y,i:i%across});
  }
  if(mask){
    if(cut)throw Error('Move cells to one rectangular range.');
    if(across*down===1)forAreas((x,y)=>add(x,y,0,0),true);
    else{
      const xs=mask.columns,ys=mask.lines.filter(y=>!filter||!gridState.y.hidden(y));
      if(mask.ids.length!==xs.length*mask.lines.length||xs.length%across||ys.length%down)
        throw Error('Choose matching rows or columns that fit the copied cells.');
      ys.forEach((y,j)=>xs.forEach((x,i)=>add(x,y,i,j)));
    }
    return {items};
  }
  safeArea(l,t,l+across-1,t+down-1);
  const repeat=!cut&&(r-l+1)%across===0&&(d-t+1)%down===0&&!filter;
  const w=repeat?r-l+1:across,h=repeat&&p.mode!=='widths'?d-t+1:down;
  safeArea(l,t,l+w-1,t+h-1);
  let y=t;
  for(let j=0;j<h;j++){
    if(j||filter&&gridState.y.hidden(y)){
      const n=filter?gridState.y.next(y,1):y+1;
      if(n===y||n>=maxRows||filter&&gridState.y.hidden(n))throw Error('Not enough visible rows. Clear the filter or paste higher.');
      y=n;
    }
    for(let i=0;i<w;i++)add(l+i,y,i,j);
  }
  return {items,dest:[l,t,l+w-1,y]};
}
function preparePaste(items,p,clip){
  const calculated=[];
  const op=pasteOperators[p.operation];
  if(p.mode==='link'&&!book.sheets.includes(clip.source))throw Error('The source sheet has changed. Copy the cells again.');
  for(const item of items){
    const {c,x,y}=item;
    if(p.mode==='link'){
      if(clip.source===current()&&x===c.x&&y===c.y)throw Error('A linked cell cannot refer to itself.');
      item.input='='+chartReference(clip.source,[c.x,c.y]);
      continue;
    }
    const v=p.values?c.literal:translated(c.v,x-c.x,y-c.y);
    if(!op){item.input=v;continue}
    const cell=model.getCell(book.index,y+1,x+1);
    if(!c.blank&&c.number==null||cell&&cell.type!==1||concealedCell(current(),x,y))continue;
    const old=inputText(raw(x,y)),source=inputText(v);
    const left=old.startsWith('=')?old.slice(1):cell?.text||'0';
    const right=source.startsWith('=')?source.slice(1):String(c.number??0);
    item.input='=('+left+')'+op+'('+right+')';
    if(!old.startsWith('=')&&!source.startsWith('='))calculated.push(item);
  }
  // Constants remain editable numbers. Let Blood evaluate them in one batch
  // so its rounding and worksheet error handling match ordinary formulas.
  if(calculated.length){
    const calc=new BloodWorkbook(['Paste']);
    calculated.forEach(({input},i)=>calc.setUserInput(0,i+1,1,input));
    calc.evaluate();
    calculated.forEach((item,i)=>{
      const cell=calc.getCell(0,i+1,1);
      if(cell?.type===1)item.input=cell.text;
    });
  }
  return op?items.filter(item=>item.input!==undefined):items;
}
function pasteStyle(x,y,c,p){
  const prior=styleAt(x,y);
  const next={...(p.numbers?prior:c.style)};
  function keep(keys,source){
    for(const key of keys){
      if(source[key]!=null)next[key]=source[key];else delete next[key];
    }
  }
  if(p.numbers)keep(['format','numFmt','decimals'],c.style);
  if(p.mode==='exceptBorders')keep(['edges','border'],prior);
  if(!p.all||p.external)keep(['choices'],prior);
  if(p.external)keep(['locked','hideFormula'],prior);
  duplicateStyle(x,y,next);
}
function pasteMerges(items,p,clip){
  if(!clip.merges||!p.all||p.operation!=='none'||p.skip)return [];
  if(activeAreas()||activeFilters().length)throw Error('Paste merged cells into a single unfiltered area or paste values only.');
  const ranges=[],s=current();
  requireAction(s,'formatCells');
  for(const {c,x,y} of items){
    if(!c.span)continue;
    const [w,h]=c.span,r=x+(p.transpose?h:w)-1,d=y+(p.transpose?w:h)-1;
    const range=[x,y,r,d];
    if(s.tables?.some(t=>overlap(t.range,range))||s.whatIf?.some(t=>overlap(t.range,range))||
      sheetPivots(s).some(t=>overlap(t.range,range)))throw Error('Paste merged cells outside tables and reports.');
    for(let j=y;j<=d;j++)for(let i=x;i<=r;i++){
      requireWritable(s,i,j);
      if(model.getCellArrayStructure(book.index,j+1,i+1)!=='SingleCell')throw Error('Array results cannot be merged.');
    }
    if(ranges.push(range)>4096)throw Error('Paste fewer merged cells at a time.');
  }
  return ranges;
}
function pasteCells(options='all',clip=clipboard,others=false){
  if(!clip)throw Error('Copy a range first or use Ctrl+V to paste from another app.');
  const p=pasteOptions(clip.summary&&options==='all'?'values':options),{mode}=p;
  p.external=!!clip.external;
  const cut=clip.cut&&mode==='all'&&!p.transpose&&!p.skip&&p.operation==='none';
  if(clip.cut&&!cut)throw Error('Use Copy for Paste Special or paste the cut cells normally.');
  const grouped=groupedSheets().length>0;
  if(cut&&grouped)throw Error('Ungroup the worksheets before moving a range.');
  const plan=pasteTargets(p,clip,cut);
  const items=p.content&&!cut&&!grouped?preparePaste(plan.items,p,clip):plan.items;
  if(!items.length)throw Error('No eligible cells to paste. Check the selection and source values.');
  const formulas=p.content&&!p.values&&mode!=='link'&&p.operation==='none';
  const targets=formulas&&items.some(({c})=>c.arrayTarget);
  if(targets&&items.some(({c})=>c.arrayTarget?.[0])&&(p.transpose||p.skip||activeAreas()||activeFilters().length))
    throw Error('Copy a fixed array to one unfiltered range, or paste its values.');
  const apply=(items=plan.items)=>{
    if(cut)return pasteCut(clip,...plan.dest.slice(0,2));
    const sparks=[],s=current(),merges=pasteMerges(items,p,clip);
    if(mode==='validation')requireUnprotected(s);
    if(mode==='formats'||p.numbers)requireAction(s,'formatCells');
    if(p.widths)requireAction(s,'formatColumns');
    if(!p.external&&!sheetProtected(s)){
      // Retain existing input checks during an ordinary paste. Replace or
      // remove those checks only on a deliberate validation-only paste.
      if(mode==='validation')pasteRules(items,'validation');
      else if(p.all){
        const fresh=items.filter(({c,x,y})=>c.validation&&!validationAt(x,y));
        if(fresh.length)pasteRules(fresh,'validation');
      }
      if(p.formats)pasteRules(items,'conditions',mode==='merge');
    }
    for(const {c,x,y,i,input} of items){
      if(p.widths&&clip.widths[i]!=null)(s.widths??={})[x]=clip.widths[i];
      if(p.content){
        set(x,y,input);
        if(formulas&&c.arrayTarget)(s.arrayTargets??={})[ref(x,y)]=c.arrayTarget.slice();
        if(mode!=='link')setCellPicture(x,y,p.values?c.resultPicture:c.picture);
      }
      if(p.formats||p.numbers)pasteStyle(x,y,c,p);
      if(!p.external&&(p.all||mode==='comments'))setAnnotations(x,y,c,true);
      if(p.all){
        if(c.spark)sparks.push({spark:c.spark,x,y});
        if(!p.external)setLink(x,y,c.link);
        if(p.operation==='none'){
          if(!p.external)setReading(x,y,c.reading);
          setTextRuns(x,y,c.runs);
        }
      }
    }
    if(merges.length)(s.merges??=[]).push(...merges);
    transferSparks(sparks,clip.source);
  };
  if(grouped)changeSheets(()=>{
    for(const {x,y} of plan.items){
      if(p.mode!=='widths'&&mergeAt(x,y))throw Error('Unmerge the destination before pasting.');
    }
    const local=p.content?preparePaste(plan.items.map(v=>({...v})),p,clip):plan.items;
    if(!local.length)throw Error('No eligible cells to paste.');
    apply(local);
  },!p.content&&!p.formats,others);
  else if(!targets&&['values','formulas','link'].includes(mode)&&!items.some(({c})=>c.picture||c.resultPicture))writeCells(()=>apply(items));
  else change(()=>apply(items),!p.content&&!p.formats);
  if(cut)clipboard=null;
  if(plan.dest)selectRect(plan.dest);
  focusGrid();
}

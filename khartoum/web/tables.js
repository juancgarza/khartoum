"use strict";
// Table ranges include the optional header and totals row. Column formulas
// use the first data row as their origin. Cells remain the source of truth,
// so an exception in a calculated column survives a save or a sort.
const tableTotals=[
  ['','None',0],['sum','Sum',109],['average','Average',101],['count','Count values',103],
  ['countNums','Count numbers',102],['min','Minimum',105],['max','Maximum',104],
  ['stdDev','Std deviation',107],['var','Variance',110]
];
function validateTableName(name,source=book,except){
  if(typeof name!=='string'||!/^[\p{L}_\\][\p{L}\p{N}_.\\]{0,254}$/u.test(name)||
    isA1Address(name)||/^(?:true|false|r|c|r\d+c\d+)$/i.test(name))
    throw Error('Start the table name with a letter or underscore. Avoid spaces and cell addresses.');
  const key=name.toUpperCase();
  if(source.sheets.some(s=>s.tables?.some(t=>t!==except&&t.name.toUpperCase()===key))||
    source.names?.some(n=>n.name?.toUpperCase()===key))throw Error('This table or defined name already exists.');
}
function newTableName(base='Table',taken=new Set()){
  for(let n=1;;n++){
    const name=base.slice(0,255-String(n).length)+n;
    if(!taken.has(name.toUpperCase())&&!tableByName(name)&&!book.names?.some(d=>d.name.toUpperCase()===name.toUpperCase()))return name;
  }
}
function validColumnName(name){
  return typeof name==='string'&&name.trim().length>0&&Array.from(name).length<=255&&!name.includes('\0');
}
function uniqueColumnName(name,index,seen){
  let label=name?.trim()||'Column'+(index+1);
  if(!validColumnName(label))throw Error('A table heading can have up to 255 characters.');
  const base=label;
  for(let n=2;seen.has(label.toUpperCase());n++)label=Array.from(base).slice(0,255-String(n).length).join('')+n;
  seen.add(label.toUpperCase());
  return label;
}
function checkTableRange(s,range,except){
  if(!Array.isArray(range)||range.length!==4)throw Error('Expected one rectangular table range.');
  safeArea(...range);
  if(s.tables?.some(t=>t!==except&&overlap(t.range,range)))throw Error('That range overlaps another table.');
  if(s.whatIf?.some(t=>overlap(t.range,range)))throw Error('That range overlaps a what-if data table.');
  if(s.merges?.some(m=>overlap(m,range)))throw Error('Unmerge cells in this range before creating a table.');
  if(s.query&&overlap(range,[0,0,s.query.width-1,s.query.height-1]))throw Error('Unlink the live query before making a table here.');
}
function validateTable(s,table,source){
  checkTableRange(s,table.range,table);
  validateTableName(table.name,source,table);
  const [l,t,r,d]=tableBody(table);
  if(!Array.isArray(table.columns)||table.columns.length!==r-l+1||t>d+1)throw Error('Invalid table dimensions.');
  for(const key of ['totals','header','stripes','bandColumns','first','last','filterButtons'])
    if(table[key]!=null&&typeof table[key]!=='boolean')throw Error('Invalid table option.');
  if(table.queryName!=null&&(typeof table.queryName!=='string'||!table.queryName.trim()||table.queryName.length>255))throw Error('Invalid query table name.');
  if(table.style!=null&&(typeof table.style!=='string'||table.style.length>255))throw Error('Invalid table style.');
  const fields=new Set();
  for(const c of table.columns){
    if(!c||!validColumnName(c.name)||fields.has(c.name.toUpperCase()))throw Error('Use a unique heading for every column.');
    fields.add(c.name.toUpperCase());
    for(const key of ['formula','totalFormula']){
      if(c[key]!=null&&(typeof c[key]!=='string'||!c[key].startsWith('=')||c[key].length>1048576))throw Error('Invalid table formula.');
    }
    if(c.total!=null&&!tableTotals.some(([key])=>key===c.total))throw Error('Invalid totals calculation.');
    if(c.label!=null&&typeof c.label!=='string')throw Error('Invalid totals label.');
  }
  if(table.filters!=null&&(!Array.isArray(table.filters)||table.filters.some(f=>!Number.isInteger(f?.x)||f.x<l||f.x>r)))throw Error('Invalid table filters.');
}
function ensureTableSpace(range,except,empty=false){
  checkTableRange(current(),range,except);
  if(sheetPivots(current()).some(p=>overlap(p.range,range)))throw Error('That range overlaps a PivotTable.');
  if(usedBounds().spills.some(m=>overlap(m,range)))throw Error('Move the spilled array before extending the table.');
  if(empty){
    const [l,t,r,d]=range,s=current();
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
      if(raw(x,y)||s.notes?.[ref(x,y)]||s.threads?.[ref(x,y)]||s.links?.[ref(x,y)])throw Error('Make space first. '+ref(x,y)+' contains data.');
    }
  }
}
function tableHeaderText(x,y){
  const v=raw(x,y);
  if(/^[=@+]/.test(v))return valueAt(x,y);
  return v.replace(/^'/,'');
}
function tableColumns(l,t,r,prior=[]){
  const fields=prior.slice(0,r-l+1),seen=new Set(fields.map(c=>c.name.toUpperCase()));
  for(let x=l+fields.length;x<=r;x++){
    const name=uniqueColumnName(tableHeaderText(x,t),x-l,seen);
    fields.push({name});
  }
  return fields;
}
function writeTableHeaders(t){
  if(t.header!==false)for(const [i,c] of t.columns.entries())put(current(),t.range[0]+i,t.range[1],excelLiteral(c.name));
}
function tableTotalText(c){
  const code=tableTotals.find(([k])=>k===c.total)?.[2];
  if(code)return '=SUBTOTAL('+code+',['+escapeHeading(c.name)+'])';
  return c.totalFormula||excelLiteral(c.label||'');
}
function writeTableTotals(t){
  if(t.totals)for(const [i,c] of t.columns.entries())put(current(),t.range[0]+i,t.range[3],tableTotalText(c));
}
function initialTotals(t){
  if(t.columns.some(c=>c.total||c.label||c.totalFormula))return;
  if(t.columns.length>1)t.columns[0].label='Total';
  t.columns.at(-1).total='sum';
}
function fillTableRow(t,y){
  const [l,top]=tableBody(t);
  for(const [j,column] of t.columns.entries()){
    if(column.formula&&!raw(l+j,y)){
      const s=current(),x=l+j,prior=y>top&&s.styles[ref(x,y-1)];
      if(y>top&&prior&&!s.styles[ref(x,y)]){
        const look=selectStyleParts(prior,['NumberFormat','Alignment','Font','Border']);
        const stripe=y>top+1?s.styles[ref(x,y-2)]:prior;
        if(stripe)stylePart(look,stripe,'Fill');
        if(Object.keys(look).length)Object.assign(editCellStyle(s,x,y),look);
      }
      put(s,x,y,translated(column.formula,0,y-top));
    }
    extendCheckbox(l+j,y,top);
  }
}
function fillTableColumn(t,x,formula,replace=true){
  const [l,top,,d]=tableBody(t);
  const column=t.columns[x-l],prior=column.formula;
  column.formula=formula;
  for(let y=top;y<=d;y++){
    if(!replace&&raw(x,y)&&(!prior||raw(x,y)!==translated(prior,0,y-top)))continue;
    const v=translated(formula,0,y-top);
    clearOrValidate(x,y,v);put(current(),x,y,v);
  }
}
function inferTableColumns(t){
  const [l,top,,d]=tableBody(t);
  if(top>d)return;
  for(const [j,c] of t.columns.entries()){
    const first=raw(l+j,top);
    if(!first.startsWith('='))continue;
    let same=true;
    for(let y=top+1;y<=d;y++)if(raw(l+j,y)!==translated(first,0,y-top)){same=false;break}
    if(same)c.formula=first;
  }
}
function tableStyleOptions(table,options){
  for(const key of ['style','stripes','first','last','bandColumns','filterButtons']){
    if(options[key]!=null)table[key]=options[key];
  }
}
function moveTableRow(s,l,r,from,to,translate=false){
  for(let x=l;x<=r;x++){
    const old=ref(x,from),next=ref(x,to);
    const text=raw(x,from),reading=s.readings?.[old];
    put(s,x,to,translate?translated(text,0,to-from):text);
    setReading(x,to,reading);setTextRuns(x,to,s.runs?.[old]);setCellPicture(x,to,s.pictures?.[old]);
    put(s,x,from,'');
    for(const group of [s.styles,s.notes,s.noteDetails,s.threads,s.links]){
      if(group?.[old]!=null){group[next]=group[old];delete group[old]}
    }
  }
}
function attachTable(s,table,filterRange){
  inferTableColumns(table);
  (s.tables??=[]).push(table);
  if(s.autoFilter&&s.autoFilter.every((v,i)=>filterRange[i]===v)){
    table.filters=sheetFilters(s);
    delete s.autoFilter;delete s.filters;delete s.filter;
  }
}
function createTable(range,name,options={}){
  const s=current(),[l,t,r,end]=range;
  validateTableName(name);
  const d=Math.max(t+1,end+Number(options.hasHeaders===false));
  ensureTableSpace([l,t,r,d]);
  if(d>end)ensureTableSpace([l,end+1,r,d],null,true);
  const table={name,range:[l,t,r,d],header:true,totals:false,style:'TableStyleMedium3',stripes:true,columns:[]};
  tableStyleOptions(table,options);
  change(()=>{
    if(options.hasHeaders===false){
      for(let y=end;y>=t;y--)moveTableRow(s,l,r,y,y+1);
      moveReferences(book.index,range,book.index,l,t+1);
    }
    table.columns=tableColumns(l,t,r);
    writeTableHeaders(table);
    attachTable(s,table,range);
    if(options.totals)toggleTableTotals(table,true);
    selectTableArea(table.range);
  });
  return table;
}
function selectTableArea([l,t,r,d]){
  a={x:l,y:t};b={x:r,y:d};
}
function toggleTableTotals(t,show){
  if(!!t.totals===show)return;
  const [l,top,r,d]=t.range;
  if(show){
    safeArea(l,top,r,d+1);
    ensureTableSpace([l,d+1,r,d+1],t,true);
    t.range[3]++;t.totals=true;
    initialTotals(t);writeTableTotals(t);
  }else{
    for(let x=l;x<=r;x++)put(current(),x,d,'');
    t.range[3]--;t.totals=false;
  }
}
function setTableTotal(t,x,total){
  if(!tableTotals.some(([k])=>k===total))throw Error('Unknown totals function.');
  const c=t.columns[x-t.range[0]];
  delete c.totalFormula;delete c.label;c.total=total;
  if(t.totals)put(current(),x,t.range[3],tableTotalText(c));
}
function resizeTable(t,range){
  const [l,top,r,d]=range,old=t.range.slice();
  if(l!==old[0]||top!==old[1])throw Error('Keep the upper-left corner at '+ref(old[0],old[1])+'.');
  if(d<top+Number(t.header!==false)+Number(!!t.totals))throw Error('Keep at least one data row.');
  if(range.every((v,i)=>v===old[i]))return;
  ensureTableSpace(range,t);
  const oldEnd=tableBody(t)[3];
  if(t.totals&&d!==old[3]){
    ensureTableSpace([l,d,r,d],t,true);
    moveTableRow(current(),l,Math.min(old[2],r),old[3],d,true);
  }
  for(const c of t.columns.slice(r-l+1))rewriteTable(t,'removeColumn',null,c.name);
  if(t.header===false&&r>old[2])throw Error('Add columns to a table with visible headers.');
  t.columns=tableColumns(l,top,r,t.columns);
  t.range=range.slice();
  if(t.filters)t.filters=t.filters.filter(rule=>rule.x<=r);
  resizeSortState(t);
  writeTableHeaders(t);
  for(let y=oldEnd+1;y<=tableBody(t)[3];y++)fillTableRow(t,y);
  if(t.totals)for(const [j,c] of t.columns.entries())if(c.totalFormula)c.totalFormula=translated(c.totalFormula,0,d-old[3]);
}
function addTableRow(t){
  const [l,top,r,d]=t.range;
  change(()=>{
    ensureTableSpace([l,d+1,r,d+1],t,true);
    resizeTable(t,[l,top,r,d+1]);
    a={x:l,y:tableBody(t)[3]};b={...a};
  });
  revealCell(a.x,a.y);
}
function sortTable(table,x,order){
  sortRecords(tableBody(table),[{x,order}],table);
}
function convertTable(t){
  change(()=>{
    rewriteTable(t,'convert');
    current().tables=current().tables.filter(item=>item!==t);
    selectTableArea(t.range);
  });
}
function renameTableHeader(t,x,label){
  const c=t.columns[x-t.range[0]];
  if(!validColumnName(label)||t.columns.some(other=>other!==c&&other.name.toUpperCase()===label.toUpperCase()))
    throw Error('Use a unique, nonempty table heading of up to 255 characters.');
  if(c.name!==label)rewriteTable(t,'column',label,c.name);
  c.name=label;
  put(current(),x,t.range[1],excelLiteral(label));
}
function tableTotalInput(column,next){
  delete column.total;delete column.label;delete column.totalFormula;
  if(inputText(next).startsWith('='))column.totalFormula=inputText(next);
  else if(next)column.label=next.replace(/^'/,'');
}
function tableInputChanges(s,edits){
  // Grow only into newly entered, contiguous rows. A separate summary
  // formula under a table must not become part of its own source.
  for(const t of s.tables){
    // A file link owns the size of its imported table. An adjacent edit
    // belongs to the user, and must block a later refresh into that cell.
    if(s.workbookSource?.table&&t.range.every((v,i)=>v===s.workbookSource.areas[0][i]))continue;
    const [l,top,r,d]=t.range;
    if(!t.totals){
      const added=new Set(edits.filter(([x,y,prior,next])=>x>=l&&x<=r&&y>d&&!prior&&next&&!/^[=+@]/.test(next)).map(e=>e[1]));
      let end=d;
      while(added.has(end+1))end++;
      if(end>d)resizeTable(t,[l,top,r,end]);
    }
    if(t.header!==false){
      const fields=new Set(edits.filter(([x,y,prior,next])=>x>r&&y===top&&!prior&&next&&!/^[=+@]/.test(next)).map(e=>e[0]));
      let right=r;
      while(fields.has(right+1))right++;
      if(right>r)resizeTable(t,[l,top,right,t.range[3]]);
    }
  }
  for(const [x,y,prior,next] of edits){
    const t=tableAt(x,y,s);
    if(!t)continue;
    const [l,top,,bottom]=tableBody(t),column=t.columns[x-l];
    if(y<top){
      if(/^[=+@]/.test(next))throw Error('Use a text heading in a table. Enter formulas in the rows below.');
      renameTableHeader(t,x,next.replace(/^'/,'').trim());
    }else if(y>bottom){
      tableTotalInput(column,next);
    }else if(edits.length===1&&inputText(next).startsWith('=')){
      // Match the blank-column behavior. Preserve deliberate exceptions to
      // an existing formula unless Fill column is explicitly requested.
      let fill=!!column.formula&&prior===translated(column.formula,0,y-top);
      if(!column.formula){
        fill=true;
        for(let row=top;row<=bottom;row++)if(row!==y&&raw(x,row)){fill=false;break}
      }
      if(fill)fillTableColumn(t,x,translated(inputText(next),0,top-y),false);
    }
  }
}

// Reconcile structural grid changes before the normal A1 rewrite. Removed
// columns must not silently start referring to a different field.
function shiftTables(s,horizontal,index,count,remove,shift,shiftedRange,span){
  const insertions=[];
  for(const table of [...s.tables||[]]){
    if(span&&!span.touches(table.range))continue;
    const [l,t,r,d]=table.range,range=shiftedRange(table.range);
    if(!range){
      rewriteTable(table,'remove');
      s.tables=s.tables.filter(v=>v!==table);
      continue;
    }
    if(horizontal){
      if(remove){
        for(let x=r;x>=l;x--)if(shift(x)==null){
          rewriteTable(table,'removeColumn',null,table.columns[x-l].name);
          table.columns.splice(x-l,1);
        }
      }else if(index>l&&index<=r){
        const seen=new Set(table.columns.map(c=>c.name.toUpperCase()));
        for(let j=0;j<count;j++)table.columns.splice(index-l+j,0,{name:uniqueColumnName('',index-l+j,seen)});
      }
      if(table.filters)table.filters=table.filters.map(rule=>({...rule,x:shift(rule.x)})).filter(rule=>rule.x!=null);
    }else if(remove){
      if(table.header!==false&&shift(t)==null)throw Error('Convert the table to a range before removing its header.');
      if(table.totals&&shift(d)==null)table.totals=false;
    }else if(index>t&&index<=d)insertions.push(table);
    table.range=range;
    safeArea(...range);
  }
  return ()=>{
    for(const table of s.tables||[])writeTableHeaders(table);
    for(const table of insertions)for(let j=0;j<count;j++)fillTableRow(table,index+j);
  };
}
function duplicateTableSheet(s,name){
  const copy={...structuredClone(s),name},taken=new Set(),renames=new Map();
  delete copy.customViews;
  for(const [addr,t] of Object.entries(copy.threads||{}))copy.threads[addr]=copyThread(t);
  for(const info of Object.values(copy.noteDetails||{}))if(info.uid)info.uid=reviewId();
  for(const t of copy.tables||[]){
    const next=newTableName(t.name+'_',taken);
    taken.add(next.toUpperCase());renames.set(t.name.toUpperCase(),next);t.name=next;
  }
  const local=v=>renameReferences('='+v,s.name,name).slice(1);
  if(copy.advanced)for(const key of ['list','criteria','extract'])if(copy.advanced[key])copy.advanced[key]=local(copy.advanced[key]);
  for(const group of copy.sparklines||[]){
    if(group.dates)group.dates=local(group.dates);
    for(const item of group.series)item.data=local(item.data);
  }
  for(const [i,view] of (copy.pivotViews||[]).entries()){
    const previous=view.name;
    view.name=nextPivotName()+(i?'_'+(i+1):'');
    for(const p of copy.plots||[])if(!p.sheet&&p.pivot===previous)p.pivot=view.name;
    if(view.source.sheet===s.name){
      view.source.sheet=name;
      if(view.source.table)view.source.table=renames.get(view.source.table.toUpperCase());
    }
  }
  for(const p of copy.plots||[])if(!p.sheet&&p.table&&renames.has(p.table.toUpperCase()))p.table=renames.get(p.table.toUpperCase());
  if(renames.size){
    const update=v=>mapStructured(editReferences(v,({token})=>token.call?undefined:renames.get(token.Ident?.toUpperCase())),
      item=>!item.external&&renames.has(item.name.toUpperCase())?renames.get(item.name.toUpperCase())+item.spec:item.raw);
    for(const [x,y,v] of entries(copy))if(v.startsWith('='))put(copy,x,y,update(v));
    for(const t of copy.tables)for(const c of t.columns){
      if(c.formula)c.formula=update(c.formula);
      if(c.totalFormula)c.totalFormula=update(c.totalFormula);
    }
  }
  return copy;
}
function navigateTable(direction){
  const t=tableAt();
  if(!t)return false;
  const [l,top,r,d]=tableBody(t);
  if(a.y<top||a.y>d)return false;
  if(direction>0&&a.x===r){
    const next=gridState.y.next(a.y,1);
    if(a.y===d||next>d||next===a.y){
      if(activeFilters().length)return false;
      addTableRow(t);
    }else select(l,next);
    return true;
  }
  if(direction<0&&a.x===l&&a.y>top){
    const y=gridState.y.next(a.y,-1);
    if(y>=top){select(r,y);return true}
  }
  return false;
}

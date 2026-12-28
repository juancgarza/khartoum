"use strict";
const tableStyles=[
  ['TableStyleMedium3','Blood','#b51c3c'],
  ['TableStyleMedium2','Cobalt','#23519c'],
  ['TableStyleMedium4','Olive','#427148'],
  ['TableStyleMedium5','Violet','#674691'],
  ['TableStyleMedium6','Lagoon','#07697b'],
  ['TableStyleDark1','Ink','#393940'],
];
function tableColor(style){
  return (tableStyles.find(([key])=>key===style)||tableStyles.at(-1))[2];
}
function tableMenuItems(){
  const t=tableAt();
  if(!t)return [['Create table…',()=>tablePanel(),'Table2']];
  return [
    ['Table settings…',()=>tablePanel(t),'TableProperties'],
    ['Add table row',()=>addTableRow(t),'Rows3'],
    ['Find record…',()=>agentWorkbench('record'),'Search'],
    ['Add calculated column…',()=>agentWorkbench('column'),'Plus'],
    ['Calculated column…',()=>calculatedColumnPanel(t,a.x),'SquareFunction'],
    ['Row cards…',()=>rowCardPanel(t),'Box'],
    ['Query table…',()=>{
      const source=workbookSources().find(item=>item.t===t);
      if(!source)throw Error('This table is outside the SQL workspace limits.');
      dataStudio('sql',{source:'sheets',table:source.name});
    },'SquareTerminal'],
    [t.totals?'Hide totals row':'Show totals row',()=>change(()=>toggleTableTotals(t,!t.totals)),'Sigma']
  ];
}
function paintTableCell(td,t,x,y,printing){
  const [l,top,r,d]=tableBody(t),header=y<top,total=y>d;
  td.classList.add('table-cell');
  td.style.setProperty('--table-accent',tableColor(t.style));
  if(header)td.classList.add('table-head');
  if(total)td.classList.add('table-total');
  if(!header&&!total&&((t.stripes&&(y-top)%2===0)||(t.bandColumns&&(x-l)%2===0)))td.classList.add('table-band');
  if(t.first&&x===l||t.last&&x===r)td.classList.add('table-emphasis');
  if(printing)return;
  const label=t.columns[x-l].name;
  if(header&&t.filterButtons!==false){
    const filtered=t.filters?.some(rule=>rule.x===x);
    const control=button('Filter '+t.name+' · '+label,filtered?'Filter':'ChevronDown',()=>{
      select(x,y,false,false);filterPanel(x,t);
    });
    control.className='table-button'+(filtered?' applied':'');
    control.tabIndex=-1;
    control.onpointerdown=e=>e.stopPropagation();
    td.append(control);
  }else if(total){
    const control=button('Totals for '+label,'ChevronDown',btn=>{
      select(x,y,false,false);
      popup(btn,tableTotals.map(([id,label])=>[label,()=>change(()=>setTableTotal(t,x,id)),id===t.columns[x-l].total?'Check':'']));
    });
    control.className='table-button';control.tabIndex=-1;
    control.onpointerdown=e=>e.stopPropagation();
    td.append(control);
  }
}
function tableSelection(){
  const area=rect(),[x,y,r,d]=area;
  if(x!==r||y!==d||!raw(x,y))return area;
  // Grow a single-cell selection to its current region. Stop on an empty
  // column or row, keeping a neighboring report out of the new table.
  let left=x,right=x,top=y,end=y;
  const column=col=>{
    for(let j=top;j<=end;j++)if(raw(col,j))return true;
    return false;
  };
  const row=row=>{
    for(let i=left;i<=right;i++)if(raw(i,row))return true;
    return false;
  };
  while(true){
    const oldWidth=right-left,oldHeight=end-top;
    while(left&&column(left-1))left--;
    while(right+1<maxCols&&column(right+1))right++;
    while(top&&row(top-1))top--;
    while(end+1<maxRows&&row(end+1))end++;
    safeArea(left,top,right,end);
    if(right-left===oldWidth&&end-top===oldHeight)break;
  }
  return [left,top,right,end];
}
function tablePanel(t=tableAt()){
  const initial=t?.range||tableSelection(),editing=!!t,original=t?.name;
  const name=textInput('Table name',t?.name||newTableName());
  const range=textInput('Table range',selectionAddress(initial));
  const headers=checkBox('My table has headers',true),stripes=checkBox('Banded rows',t?.stripes??true),
    totals=checkBox('Totals row',!!t?.totals),first=checkBox('Bold first column',!!t?.first),
    filters=checkBox('Filter buttons',t?.filterButtons!==false);
  const gallery=element('div','table-gallery'),sample=element('div','table-sample'),meta=element('small','table-meta');
  let style=t?.style??tableStyles[0][0];
  const p=panel(editing?'Table settings':'Create table',editing?'Save table':'Create table',()=>{
    // A failed change restores a cloned workbook. Reacquire the table so
    // correcting the input in the same dialog edits the restored sheet.
    if(editing)t=tableByName(original).table;
    const area=rangeOf(range.value),id=name.value.trim();
    validateTableName(id,book,t);
    const options={style,stripes:stripes.el.checked,first:first.el.checked,filterButtons:filters.el.checked};
    if(!t){
      const added=createTable(area,id,{...options,hasHeaders:headers.el.checked,totals:totals.el.checked});
      notice(added.name+' · '+selectionAddress(added.range));
    }else{
      change(()=>{
        resizeTable(t,area);
        if(id!==t.name){rewriteTable(t,'rename',id);t.name=id}
        tableStyleOptions(t,options);
        toggleTableTotals(t,totals.el.checked);
      });
    }
  });
  p.dialog.classList.add('table-panel');
  function preview(){
    const source=tableStyles.find(([id])=>id===style)||tableStyles.at(-1);
    Array.from(gallery.children).forEach(b=>b.setAttribute('aria-pressed',String(b.dataset.style===style)));
    sample.style.setProperty('--table-accent',source[2]);
    sample.replaceChildren();
    try{
      const [l,top,r,d]=rangeOf(range.value);
      const head=t?t.header!==false:headers.el.checked;
      const start=top+Number(head),height=Math.max(1,d-start+1-Number(!!t?.totals));
      const width=Math.min(r-l+1,4);
      meta.textContent=height.toLocaleString('en-US')+(height===1?' row':' rows')+' × '+(r-l+1)+(r===l?' column':' columns');
      sample.style.gridTemplateColumns='repeat('+width+',minmax(0,1fr))';
      for(let j=-1;j<Math.min(height,3);j++)for(let i=0;i<width;i++){
        const label=j<0?(t?.columns[i]?.name||(head?valueAt(l+i,top):'')||'Column'+(i+1)):valueAt(l+i,start+j);
        const cell=element('span',j<0?'table-head':stripes.el.checked&&j%2===0?'table-band':'',label||'');
        if(j<0&&filters.el.checked)cell.insertAdjacentHTML('beforeend',icon('ChevronDown'));
        if(i===0&&first.el.checked)cell.classList.add('table-emphasis');
        sample.append(cell);
      }
      if(totals.el.checked)for(let i=0;i<width;i++)sample.append(element('span','table-total',i===width-1?'Σ':i===0?'Total':''));
    }catch{meta.textContent='Check the range'}
  }
  for(const [id,label,tint] of tableStyles){
    const b=button(label+' style','Check',()=>{style=id;preview()});
    b.type='button';b.style.setProperty('--table-accent',tint);b.dataset.style=id;gallery.append(b);
  }
  gallery.setAttribute('role','group');gallery.setAttribute('aria-label','Table style');
  p.content.append(group(labelled('Table name',[name]),labelled('Range',[range])));
  if(!editing)p.content.append(headers.row);
  const options=element('div','table-options');
  options.append(stripes.row,totals.row,first.row,filters.row);
  p.content.append(group(gallery,element('div','grow'),meta),sample,options);
  const hint=element('small','','');
  const example=()=>{
    const column=t?.columns.at(-1)?.name||valueAt(initial[2],initial[1])||'Column1';
    hint.textContent='Try =SUM('+(name.value.trim()||'Table1')+'['+escapeHeading(column)+']) outside the table.';
  };
  name.oninput=example;example();p.content.append(hint);
  if(editing){
    const convert=action('Convert to range',()=>{
      convertTable(tableByName(original).table);p.dialog.close();notice('Converted to cells. Structured references now use addresses.');
    },'outline');
    p.footer.prepend(convert);
  }
  range.oninput=preview;
  for(const box of [headers,stripes,totals,first,filters])box.el.onchange=preview;
  preview();p.open(name);
}
function calculatedColumnPanel(t,x){
  const [l,top,,d]=tableBody(t),original=t.name;
  const field=selectInput('Calculated column',t.columns.map((c,i)=>[i+l,c.name]),x);
  const formula=textInput('Column formula','','textarea');formula.className='expression';
  const selectors=element('div','table-selectors'),replace=checkBox('Replace existing values in this column');
  const p=panel('Calculated column','Fill column',()=>{
    t=tableByName(original).table;
    const value=workbookFormula(formula.value.trim()),col=+field.value;
    if(!value.startsWith('=')||value.length===1)throw Error('Enter a formula starting with =.');
    if(!replace.el.checked){
      const previous=t.columns[col-l].formula;
      for(let y=top;y<=d;y++)if(raw(col,y)&&(!previous||raw(col,y)!==translated(previous,0,y-top)))
        throw Error('There is data in this column. Check Replace to fill the entire column.');
    }
    change(()=>fillTableColumn(t,col,value));
  });
  const refresh=()=>{
    const col=+field.value;
    formula.value=localFormula(t.columns[col-l].formula||'=');
    replace.el.checked=false;
    selectors.replaceChildren();
    for(const [j,c] of t.columns.entries())if(j+l!==col){
      const token=rowHeading(c.name);
      selectors.append(action(token,()=>{
        formula.setRangeText(token,formula.selectionStart,formula.selectionEnd,'end');formula.focus();
      },'outline'));
    }
    formula.setSelectionRange(formula.value.length,formula.value.length);
  };
  field.onchange=refresh;refresh();
  p.content.append(labelled(t.name,[field]),labelled('Formula for the first row',[formula]),selectors,
    element('small','','Choose a heading to refer to this row. New rows will inherit the formula.'),replace.row);
  p.open(field);
}

// A completion may contain commas, brackets or spaces. Always insert the
// entire escaped heading, never interpret part of it as a function or A1.
function formulaCompletions(before){
  const fields=recordCompletions(before);
  if(fields)return fields;
  let open;
  for(const item of structuredTokens(before,true))if(item.open)open=item;
  if(open){
    const {index,a:anchor}=formulaHome||{index:book.index,a};
    const source=structuredTarget(open,index,anchor.x,anchor.y);
    if(!source)return [];
    const {table}=source,{spec}=open;
    const match=/\[(@?)((?:'['#@\[\]]|[^\[\]])*)$/.exec(spec);
    if(!match)return [];
    const prefix=spec.slice(0,match.index);
    const row=match[1]==='@',filter=unescapeHeading(match[2]).toUpperCase(),out=[];
    const add=(name,text,detail)=>{
      if(!name.toUpperCase().startsWith(filter)||out.length>=7)return;
      out.push({name,text,detail,start:open.start+open.name.length});
    };
    for(const c of table.columns){
      const token=row?rowHeading(c.name):'['+escapeHeading(c.name)+']';
      add(c.name,prefix+token+(prefix?']':''),table.name+(row?' · this row':''));
    }
    if(!row&&(!prefix||prefix==='['))for(const section of ['#All','#Data','#Headers','#Totals','#This Row','#Entities']){
      if(section==='#Entities'&&prefix||section==='#Totals'&&!table.totals||section==='#Headers'&&table.header===false)continue;
      add(section,prefix+'['+section+']'+(prefix?']':''),table.name+' · section');
    }
    return out;
  }
  const token=before.match(/(?:^|[^\p{L}\p{N}_.$!])([\p{L}_\\][\p{L}\p{N}_.\\]*)$/u);
  if(!token)return [];
  // A quoted string in progress is data, not a reference.
  if((maskedTables(before).match(/"/g)?.length||0)%2)return [];
  const filter=token[1].toUpperCase(),start=before.length-token[1].length;
  if(book.r1c1&&/^R\d*C\d*$/.test(filter))return [];
  const origin=formulaHome?.index??book.index;
  const options=functionCatalog(origin).flatMap(f=>{
    if(!implemented(f))return [];
    const name=functionLabel(f);
    if(!name.startsWith(filter)&&!f.name.startsWith(filter))return [];
    const note=name===f.name?'':f.name+' · ';
    return [{name,text:name+'(',detail:note+(hintFor(f.name)||f.group),start}];
  });
  for(const n of visibleNames(origin))if(n.name.toUpperCase().startsWith(filter)&&!lambdaSpec(n.formula))
    options.push({name:n.name,text:n.name,detail:n.scope==null?'Workbook name':'Name · '+book.sheets[n.scope].name,start});
  for(const s of book.sheets)for(const t of s.tables||[])if(t.name.toUpperCase().startsWith(filter))
    options.push({name:t.name,text:t.name+'[',detail:'Table · '+s.name,start});
  return options.sort((a,b)=>a.name.length-b.name.length).slice(0,7);
}
function pickedTableReference(first,last){
  const {index,a:anchor}=formulaHome||{index:book.index,a};
  const [left,top]=position(first),[right,bottom]=position(last),t=tableAt(left,top);
  if(!t||tableAt(right,bottom)!==t)return;
  const [l,start,,end]=tableBody(t);
  const col=x=>t.columns[x-l].name,field=x=>'['+escapeHeading(col(x))+']';
  const one=left===right,fields=one?field(left):field(left)+':'+field(right);
  if(top===bottom&&top===anchor.y&&index===book.index&&top>=start&&top<=end&&tableAt(anchor.x,anchor.y)===t)
    return one?rowHeading(col(left)):'[@'+fields+']';
  if(top===start&&bottom===end&&start!==end)
    return t.name+(one?fields:'['+fields+']');
}

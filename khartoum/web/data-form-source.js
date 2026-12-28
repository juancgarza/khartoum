'use strict';
// Resolve the current table by name after every transaction. A failed
// validation restores a snapshot and replaces every sheet and table object.
function dataFormSource(){
  requireRectangle();
  if(activeBand()||current().chartSheet)throw Error('Select a cell in a list, or select the list and its headings.');
  if(groupedSheets().length)throw Error('Ungroup the sheets before editing individual records.');
  const s=current(),table=tableAt(),single=a.x===b.x&&a.y===b.y;
  const range=table?table.range.slice():single?regionAround():rect();
  const [l,t,r,d]=range,count=r-l+1;
  if(count>32)throw Error('The data form supports up to 32 fields. Select a narrower range with its headings.');
  if(!table&&s.tables?.some(item=>overlap(item.range,range)))throw Error('Choose a cell inside one table or select a separate list.');
  if(s.merges?.some(m=>overlap(range,m)))throw Error('Choose a list without merged cells.');
  const headers=table?table.columns.map(c=>c.name):seq(count).map(j=>valueAt(l+j,t).trim());
  if(headers.some(h=>!h))throw Error('Add a heading in '+ref(l+headers.findIndex(h=>!h),t)+' and try again.');
  if(new Set(headers.map(h=>h.toUpperCase())).size!==count)throw Error('Give each field in the first row a different heading.');
  const linked=table?.queryName||s.query&&overlap(range,[0,0,s.query.width-1,s.query.height-1])||
    s.workbookSource?.areas?.some(area=>overlap(range,area));
  const report=sheetPivots(s).some(p=>overlap(range,p.range))||s.whatIf?.some(p=>overlap(range,p.range));
  const reason=linked?'Edit the source of this linked result.':report?'Edit the source of this report.':'';
  const name=table?.name;
  return {l,r,t,d,name,headers,reason,
    get table(){return name?current().tables?.find(o=>o.name===name):null},
    get bottom(){return this.table?.range[3]??this.d},
    get range(){return [l,t,r,this.bottom]},
    get first(){return t+Number(this.table?.header!==false)},
    get last(){return this.bottom-Number(!!this.table?.totals)},
    get size(){return Math.max(0,this.last-this.first+1)}
  };
}
function formVisibleRecords(source){
  const hidden=new Set(hiddenGridRows(current(),book.index)),rows=[];
  const last=source.last;
  for(let y=source.first;y<=last;y++)if(!hidden.has(y))rows.push(y);
  return rows;
}
// Search the actual sheet values, including held manual results. Only
// queried fields cross the Wasm boundary. Cached scalar records keep both
// the input criteria and cell text literal, even if they start with '='.
// The native Advanced Filter probe handles wildcard and comparison syntax.
function formMatchingRecords(source,rows,criteria){
  const fields=criteria.flatMap((v,j)=>v===''?[]:[{x:source.l+j,v}]);
  const width=fields.length;
  if(!width||!rows.length)return rows;
  const header=['T\tRecords'];
  if(model.date1904)header.push('D4\t1904');
  if(model.dateOrder==='DMY')header.push('D\tDMY');
  if(model.region&&model.region!=='en-US')header.push('LR\t'+model.region);
  for(const [i,{v}] of fields.entries()){
    header.push('C'+i+'\t2\tField'+i,'C'+(i+width)+'\t2\tField'+i,
      'C'+(maxCols+width+i)+'\t2\t'+packCellText(v));
  }
  const found=[];
  for(let start=0;start<rows.length;){
    let end=start,bytes=0;
    const lines=header.slice();
    // Bound the memory spent on text and the size of each temporary list.
    while(end<rows.length&&bytes<2_000_000&&(end-start+2)*width<=blockLimit){
      const key=maxCols*(end-start+1);
      for(const [i,{x}] of fields.entries()){
        const cell=model.getCell(book.index,rows[end]+1,x+1);
        if(!cell)continue;
        const line='C'+(key+i)+'\t'+cell.type+'\t'+packCellText(cell.text);
        lines.push(line);bytes+=line.length;
      }
      end++;
    }
    lines.push('UA0\tA1:'+ref(width-1,end-start)+'\t'+ref(width,0)+':'+ref(2*width-1,1));
    const [result]=bloodResults(runBloodWorkbook(engine,lines.join('\n'),model.lastCalculation));
    if(result?.type!==2||result.text.length!==end-start||/[^01]/.test(result.text))throw Error('Could not check all the records.');
    for(let y=start;y<end;y++)if(result.text[y-start]==='1')found.push(rows[y]);
    start=end;
  }
  return found;
}
function formPlainFormula(source,x){
  const first=source.first,last=source.last;
  if(first>last)return '';
  const formula=inputText(raw(x,first));
  if(!formula.startsWith('='))return '';
  for(let row=first+1;row<=last;row++){
    if(inputText(raw(x,row))!==translated(formula,0,row-first))return '';
  }
  return translated(formula,0,last+1-first);
}
function formRecordFields(source,row,adding=false){
  const s=current(),table=source.table;
  const sample=adding&&source.size?source.last:row;
  return source.headers.map((name,j)=>{
    const x=source.l+j,addr=ref(x,sample),style=sheetCellStyle(s,x,sample);
    const template=adding?(table?table.columns[j].formula:formPlainFormula(source,x)):'';
    const stored=adding?'':raw(x,row);
    const cell=adding?null:model.getCell(book.index,row+1,x+1);
    const array=adding?{}:model.getCellArrayStructure(book.index,row+1,x+1);
    const computed=!!(template||inputText(stored).startsWith('=')||array.ArrayChild||array.DynamicChild||array.ArrayAnchor||array.DynamicAnchor);
    const locked=!!(source.reason||!editableCell(s,x,row)||concealedCell(s,x,row)||!adding&&s.pictures?.[addr]);
    const rule=validationAt(x,sample);
    const mask=decimalFormat(style);
    const date=rule?.kind==='date'||!!(mask&&Codec.SSF.is_date(mask)&&/[dy]/i.test(mask));
    const checkbox=style.checkbox||rule?.kind==='checkbox';
    const shown=cell?showNumberSeparators(renderedValue(valueAt(x,row),cell.type===1?+cell.text:null,style),style):'';
    let value=stored.replace(/^'/,'');
    if(locked||computed)value=shown;
    else if(checkbox)value=cell?.text==='TRUE'||cell?.text==='1'?'TRUE':'FALSE';
    else if(cell?.type===1){
      value=date&&Number.isInteger(+cell.text)&&worksheetCalendar(+cell.text)?
        worksheetNumber('yyyy-mm-dd',+cell.text):showEntryNumber(stored);
    }
    const choices=!computed&&!locked&&!checkbox&&!rule?.hideDropdown?
      choicesFor(rule,x,sample)||style.choices:null;
    return {name,x,row,stored,value,shown,computed,locked,checkbox,date,choices,template,rule,
      prompt:validationHint(x,sample),literal:stored.startsWith("'")};
  });
}
function formRecordValue(field,value){
  if(!value)return '';
  if(field.checkbox)return value;
  if(value.length>32767)throw Error(field.name+' exceeds the 32,767 character limit.');
  // An entry form writes values. Formula authoring stays in the grid.
  if(inputText(value).startsWith('=')||field.literal&&!value.startsWith("'"))return "'"+value;
  return typedEntry(value,field.x,field.row);
}

function formExtendRecord(source,row,fields){
  const s=current(),{table,l,t,r,bottom}=source,next=bottom+1;
  if(next>=maxRows)throw Error('This list reaches the last row of the worksheet.');
  ensureTableSpace([l,next,r,next],table,true);
  for(let x=l;x<=r;x++)if(s.pictures?.[ref(x,next)])throw Error('Make space first. '+ref(x,next)+' contains a picture.');
  if(table)resizeTable(table,[l,t,r,next]);
  else if(s.autoFilter?.every((v,i)=>v===source.range[i]))s.autoFilter[3]=next;
  if(row===source.first)return;
  for(const {x,template} of fields){
    const before=ref(x,row-1),after=ref(x,row);
    if(s.styles[before]&&!s.styles[after])duplicateStyle(x,row,s.styles[before]);
    if(!table){
      if(template)put(s,x,row,template);
      extendCheckbox(x,row,source.first);
    }
    if(validationAt(x,row,s))continue;
    const prev=validationAt(x,row-1,s);
    if(!prev)continue;
    if(prev.range[0]>=l&&prev.range[2]<=r&&prev.range[3]===row-1)prev.range[3]=row;
    else s.validations.push(movedValidation(prev,[x,row,x,row]));
  }
}
function formWriteRecord(source,row,fields,values,adding){
  if(source.reason)throw Error(source.reason);
  if(adding)requireUnprotected(current());
  if(row<source.first||row>source.last+Number(adding)||adding&&row!==source.last+1)
    throw Error('The records have changed. Open the form again.');
  const changes=[];
  for(const [j,field] of fields.entries()){
    if(field.computed||field.locked||!adding&&field.value===values[j])continue;
    changes.push([field.x,formRecordValue(field,values[j])]);
  }
  if(!changes.length&&!adding)return;
  if(adding&&!changes.some(([x,v])=>v!==''&&(!fields[x-source.l].checkbox||v==='TRUE')))throw Error('Enter at least one value for the new record.');
  const s=current(),table=source.table;
  change(()=>{
    if(adding)formExtendRecord(source,row,fields);
    for(const [x,value] of changes)set(x,row,value);
    if(s.savedFilterRows)delete s.savedFilterRows;
    a={x:source.l,y:row};b={...a};
  });
  if(adding&&!table)source.d++;
}
// Reuse the worksheet reference, style, validation and chart rewrite.
// Restrict the move to the list itself. Data underneath stays put.
function formDeleteRecord(source,row){
  const s=current(),{table,l,r,bottom}=source;
  if(source.reason)throw Error(source.reason);
  requireUnprotected(s);
  if(row<source.first||row>source.last)throw Error('Choose a record to delete.');
  if(table?.header===false&&source.size===1&&!table.totals)
    throw Error('Show the table headings before deleting the last record.');
  const affected=[l,row,r,bottom];
  if(usedBounds().spills.some(m=>overlap(affected,m)))throw Error('Move the array outside the list before deleting a record.');
  const span=cellShiftSpan(false,[l,row,r,row],true,bottom);
  const shift=n=>n<row||n>bottom?n:n===row?null:n-1;
  const shiftedRange=area=>{
    const result=area.slice();
    if(!span.touches(area)||!span.contains(area)||area[1]===0&&area[3]===maxRows-1)return result;
    if(area[1]===row&&area[3]===row)return null;
    result[1]=shift(area[1])??row;
    result[3]=shift(area[3])??row-1;
    return result;
  };
  change(()=>{
    // If the first data row is removed, rewrite the calculated-column
    // template from the next row's origin before shifting its references.
    // A table with no body still owns the calculated-column template.
    // Its next record will start at the same address as the deleted one.
    const empty=table&&source.size===1?table.columns.map(c=>c.formula):null;
    if(table&&!empty&&row===source.first)for(const field of table.columns)if(field.formula)
      field.formula=translated(field.formula,0,1);
    applyGridShift({horizontal:false,index:row,last:row+1,count:1,remove:true,shift,shiftedRange,
      shiftBoundary:n=>Math.max(row,n-1),span});
    if(empty)for(const [j,formula] of empty.entries())if(formula)table.columns[j].formula=formula;
    if(s.savedFilterRows)delete s.savedFilterRows;
    a={x:l,y:Math.min(row,Math.max(source.t,bottom-1))};b={...a};
  });
  if(!table)source.d--;
  clipboard=null;
}

// Recalculate formula fields against a detached input map. Expanding a
// table in this preview must never change its real extent or totals.
function formDraftResults(source,fields,values,adding){
  const calc=trialModel(),i=book.index,table=source.table;
  calc.textFiles=model.textFiles;
  if(adding&&table){
    const range=table.range.slice();
    range[3]++;
    calc.tables=model.tables.slice();
    calc.tables[i]=model.tables[i].map(t=>t.name===source.name?{...t,range}:t);
  }
  for(const [j,f] of fields.entries()){
    if(adding&&table?.totals)calc.setUserInput(i,f.row+2,f.x+1,translated(inputText(raw(f.x,f.row)),0,1));
    if(adding&&f.template){
      calc.setUserInput(i,f.row+1,f.x+1,table?translated(f.template,0,f.row-source.first):f.template);
    }else if(!f.computed&&!f.locked&&(adding||f.value!==values[j])){
      calc.setUserInput(i,f.row+1,f.x+1,inputText(formRecordValue(f,values[j])));
    }
  }
  calc.calculate(model.lastCalculation??Date.now()/86400000+25569);
  return fields.map(f=>{
    if(!f.computed)return '';
    const cell=calc.getCell(i,f.row+1,f.x+1);
    if(!cell)return '';
    const style=sheetCellStyle(current(),f.x,adding&&source.size?source.last:f.row);
    const shown=cell.type===1?renderedValue(cell.formatted,+cell.text,style):cell.text;
    return showNumberSeparators(shown,style);
  });
}

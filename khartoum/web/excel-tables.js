"use strict";
// SpreadsheetML table parts carry column identities, reusable formulas, totals
// and AutoFilter rules separately from the ordinary worksheet cells.
const importedVisibility=new WeakSet();
function readExcelTables(files,xml,rels,s,warnings,empty,formats,ids){
  const auto=child(xml.documentElement,'autoFilter');
  readSortState(s,xml.documentElement,auto,formats,warnings);
  if(s.autoFilter&&auto){
    const rules=readFilterRules(auto,s.autoFilter,warnings,formats);
    if(rules.length)s.filters=rules;
  }
  for(const part of childrenNamed(child(xml.documentElement,'tableParts'),'tablePart')){
    const rel=rels.get(relAttr(part));
    if(!rel||rel.external||rel.type!=='table'||!files[rel.target]){
      warnings.add('a missing or external table');continue;
    }
    const root=xmlPart(files,rel.target).documentElement;
    if(root.localName!=='table')throw Error('Invalid Excel table part.');
    const name=attr(root,'displayName')||attr(root,'name');
    const range=rangeOf(attr(root,'ref'));
    const style=child(root,'tableStyleInfo'),filter=child(root,'autoFilter');
    const table={name,range,header:attr(root,'headerRowCount')!=='0',
      totals:+attr(root,'totalsRowCount')>0,style:attr(style,'name'),
      stripes:flag(style,'showRowStripes'),bandColumns:flag(style,'showColumnStripes'),
      first:flag(style,'showFirstColumn'),last:flag(style,'showLastColumn'),
      filterButtons:!!filter,columns:[]};
    if((range[2]-range[0]+1)*(range[3]-range[1]+1)>blockLimit){
      warnings.add('tables exceeding the local range limit');continue;
    }
    readSortState(table,root,filter,formats,warnings);
    if(filter)table.filters=readFilterRules(filter,range,warnings,formats);
    for(const field of childrenNamed(child(root,'tableColumns'),'tableColumn')){
      const c={name:readExcelString(attr(field,'name'))};
      const calc=child(field,'calculatedColumnFormula'),agg=child(field,'totalsRowFormula');
      const total=attr(field,'totalsRowFunction');
      if(calc?.textContent)c.formula=decodeFormula(calc.textContent.replace(/^=/,''));
      if(agg?.textContent)c.totalFormula=decodeFormula(agg.textContent.replace(/^=/,''));
      else if(total&&total!=='none'&&tableTotals.some(([id])=>id===total))c.total=total;
      else if(field.hasAttribute('totalsRowLabel'))c.label=readExcelString(attr(field,'totalsRowLabel'));
      if(field.hasAttribute('dataDxfId')&&formats[+attr(field,'dataDxfId')]?.checkbox)c.checkbox=true;
      table.columns.push(c);
    }
    checkTableRange(s,range);
    if(table.columns.length!==range[2]-range[0]+1)throw Error('Excel table '+name+' has inconsistent columns.');
    (s.tables??=[]).push(table);
    if(attr(root,'tableType')==='queryTable')queryTableParts.set(table,rel.target);
    ids?.set(attr(root,'id'),{table,fields:new Map(childrenNamed(child(root,'tableColumns'),'tableColumn').map((c,i)=>[attr(c,'id'),table.columns[i].name]))});
    // Some producers omit repeated formula elements. Never replace an
    // authored value or an explicit per-row exception with the template.
    const [l,top,,d]=tableBody(table);
    for(const [j,c] of table.columns.entries()){
      const x=l+j,cell=y=>s.rows[y]?.[x];
      if(c.checkbox)for(let y=top;y<=d;y++)editCellStyle(s,x,y).checkbox=true;
      if(table.header&&!cell(range[1]))put(s,x,range[1],excelLiteral(c.name));
      if(c.formula&&top<=d&&!cell(top)){
        let materialized=false;
        for(let y=top;y<=d;y++)if(cell(y)||empty?.has(y*maxCols+x)){materialized=true;break}
        if(!materialized)for(let y=top;y<=d;y++)put(s,x,y,translated(c.formula,0,y-top));
      }
      // Recover the short row spelling only when the qualified source
      // matches the template exactly. Preserve all authored exceptions.
      function restore(y,template){
        const source=cell(y);
        if(source!==template&&source===qualifyTableCells(template,table))put(s,x,y,template);
      }
      if(c.formula?.includes('['))for(let y=top;y<=d;y++){
        if(cell(y)?.includes(table.name+'['))restore(y,translated(c.formula,0,y-top));
      }
      if(table.totals){
        const text=tableTotalText(c);
        if(!cell(range[3]))put(s,x,range[3],text);
        else if(text.startsWith('='))restore(range[3],text);
      }
    }
  }
  if(activeFilters(s).length)importedVisibility.add(s);
}
function writeExcelTables(ctx,valuesOnly,power){
  const {files,xml,s,types}=ctx;
  const extra=power?.extras.get(s),tables=extra?[...s.tables||[],extra]:s.tables;
  if(!tables?.length)return 0;
  const parts=sheetTag(xml,'tableParts',{count:tables.length});
  for(const [j,t] of tables.entries()){
    const id=ctx.firstTableId+j,filename='table'+id+'.xml',path='xl/tables/'+filename;
    const doc=newDocument('table'),root=doc.documentElement;
    for(const [key,value] of Object.entries({
      id,name:t.name,displayName:t.name,ref:selectionAddress(t.range),headerRowCount:t.header===false?0:1,
      totalsRowCount:t.totals?1:0,totalsRowShown:t.totals?1:0
    }))root.setAttribute(key,String(value));
    if(t.header!==false&&(t.filterButtons!==false||t.filters?.length)){
      const range=t.range.slice();if(t.totals)range[3]--;
      const filter=xmlChild(root,'autoFilter',{ref:selectionAddress(range)});
      writeFilterColumns(filter,range,t.filters||[],ctx.styles);
    }
    writeSortState(t,root,child(root,'autoFilter'),ctx.styles);
    const columns=xmlChild(root,'tableColumns',{count:t.columns.length});
    for(const [i,c] of t.columns.entries()){
      const field=xmlChild(columns,'tableColumn',{id:i+1,name:escapeExcelText(c.name),
        dataDxfId:tableChecks(s,t,i)?ctx.styles.differential({checkbox:true}):null,
        totalsRowLabel:t.totals&&c.label!=null?escapeExcelText(c.label):null,
        totalsRowFunction:!valuesOnly&&t.totals?(c.totalFormula?'custom':c.total||null):null});
      if(!valuesOnly&&c.formula)xmlChild(field,'calculatedColumnFormula',{},encodeFormula(c.formula.slice(1)));
      if(!valuesOnly&&t.totals&&c.totalFormula)xmlChild(field,'totalsRowFormula',{},encodeFormula(c.totalFormula.slice(1)));
    }
    xmlChild(root,'tableStyleInfo',{name:t.style||null,showRowStripes:+!!t.stripes,
      showColumnStripes:+!!t.bandColumns,showFirstColumn:+!!t.first,showLastColumn:+!!t.last});
    const record=power?.tables.get(t);
    if(record)writePowerQueryTable(ctx,root,path,record);
    savePart(files,path,doc);
    contentType(types,path,'spreadsheetml.table');
    xmlChild(parts,'tablePart',{'r:id':addRelationship(ctx,'table','../tables/'+filename)});
  }
  return tables.length;
}

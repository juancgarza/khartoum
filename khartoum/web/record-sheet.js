"use strict";
// Generate ordinary, editable worksheet formulas. A table resize adjusts
// the card spill and each display column through the anchor reference.
function rowCardFormula(table,label){
  const rows=table.name+'[#Entities]';
  if(!label)return '='+rows;
  return '='+rows+'.SetEntityText('+table.name+'['+escapeHeading(table.columns[label].name)+'])';
}
function rowCardSheet(table,label,extras){
  const formula=rowCardFormula(table,label);
  const headers=[label,...extras].map(i=>{
    const title=table.columns[i].name;
    return table.header===false?excelLiteral(title):'='+table.name+'[[#Headers],['+escapeHeading(title)+']]';
  });
  const fields=extras.map(i=>'=$A$2#.'+fieldSelector(table.columns[i].name));
  const dest=sheet(uniqueName(table.name+' cards'),[headers,[formula,...fields]]);
  dest.freezeRows=1;dest.freezeCols=1;
  dest.widths={};dest.heights={0:37};
  dest.notes={A1:'Open a box icon or press Ctrl+Shift+F5 on a card to inspect its fields.'};
  const [l,t,,bottom]=tableBody(table);
  for(const [x,source] of [label,...extras].entries()){
    const title=table.columns[source].name;
    let width=Math.max(x?124:202,title.length*8+36);
    for(let y=t;y<=Math.min(t+40,bottom);y++)
      width=Math.max(width,valueAt(l+source,y).length*8+(x?28:52));
    dest.widths[x]=Math.min(width,330);
    dest.styles[ref(x,0)]={bg:x?'#521426':'#b61435',color:'#fffaf7',bold:true,align:'left'};
  }
  return dest;
}
function rowCardPanel(table){
  const [l,first,,last]=tableBody(table),count=last-first+1;
  if(count<=0)throw Error('Add a row of data first.');
  const fields=table.columns;
  const label=selectInput('Card title',fields.map((c,i)=>[i,c.name]));
  const list=element('div','card-columns'),expression=element('code','summary-expression');
  const preview=element('div','card-preview');
  const checks=fields.map((c,i)=>{
    const check=checkBox(c.name,i>0&&i<=2);
    list.append(check.row);
    return check;
  });
  const p=panel('Row cards','Create sheet',()=>{
    const extras=checks.flatMap(({el},i)=>el.checked&&i!==+label.value?[i]:[]);
    if((extras.length+1)*count>blockLimit)throw Error('Select fewer fields for this report.');
    const output=rowCardSheet(table,+label.value,extras);
    add(output);select(0,1);
    notice('Open a box icon to inspect a card or insert another field.');
  });
  p.dialog.classList.add('record-builder');
  const description=element('small','',table.name+' · '+count.toLocaleString()+(count===1?' row':' rows')+' · '+fields.length+(fields.length===1?' field':' fields'));
  function update(){
    for(const [i,c] of checks.entries())c.row.hidden=i===+label.value;
    expression.textContent=rowCardFormula(table,+label.value);
    preview.replaceChildren();
    for(let y=first;y<=Math.min(first+2,last);y++){
      const entry=element('span','',valueAt(l+(+label.value),y)||'—');
      const badge=element('i');badge.innerHTML=icon('Box');
      entry.prepend(badge);preview.append(entry);
    }
  }
  label.onchange=update;
  p.content.append(description,labelled('Card title',[label]),preview);
  if(fields.length>1)p.content.append(labelled('Show beside each card',[list]));
  p.content.append(expression,element('small','','Each card includes every field. Its values follow the source table.'));
  update();p.open(label);
}

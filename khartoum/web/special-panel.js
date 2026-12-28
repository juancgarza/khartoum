"use strict";
function goToDialog(){
  const box=textInput('Reference',$('address').value||displayedAddress());
  const panelView=panel('Go To','Go',()=>{goToInput(box.value)});
  panelView.dialog.classList.add('go-dialog');
  const places=[];
  for(const name of visibleNames()){
    try{
      const addr=nameDestination(name.name);
      if(addr)places.push([name.name,addr]);
    }catch{}
  }
  for(const sheet of book.sheets)if(!sheet.hidden)for(const table of sheet.tables||[])
    places.push([table.name,sheetPrefix(sheet.name)+displayedAddress(table.range)]);
  if(places.length){
    const named=selectInput('Named ranges and tables',places.sort(([a],[b])=>a.localeCompare(b)).map(([name,addr])=>[name,name+'    ·    '+addr]));
    named.size=Math.min(7,Math.max(2,places.length));named.selectedIndex=-1;
    named.onchange=()=>box.value=named.value;
    named.ondblclick=()=>panelView.form.requestSubmit();
    panelView.content.append(labelled('Named ranges and tables',[named]));
  }
  panelView.content.append(labelled('Reference',[box]),
    element('small','',book.r1c1?'Enter R2C1, a relative offset like R[2]C, a named range or several areas separated by commas.':'Select a cell, a named range or several areas on one sheet. For example, A2:A7,C2:C7.'));
  panelView.footer.prepend(action('Special…',()=>{panelView.dialog.close();specialDialog()},'outline'));
  panelView.open(box);
}
const specialChoices=[
  ['constants','Constants'],['formulas','Formulas'],['blanks','Blanks'],['visible','Visible cells only'],
  ['notes','Notes'],['comments','Comments'],['validation','Data validation'],['conditions','Conditional formats'],
  ['row','Row differences'],['column','Column differences'],['precedents','Precedents'],['dependents','Dependents'],
  ['region','Current region'],['array','Current array'],['unlocked','Unlocked cells'],['last','Last cell'],
  ['links','Hyperlinks'],['pictures','Pictures in cells']
];
function specialDialog(){
  const active=ref(a.x,a.y),mask=activeAreas(),single=!mask&&!activeBlock()&&a.x===b.x&&a.y===b.y;
  const scope=selectInput('Look in',[['selection',mask?mask.ids.length.toLocaleString('en-US')+' selected cells':'Selection · '+selectionAddress()],
    ['sheet','Entire sheet · '+current().name]],single?'sheet':'selection');
  const box=element('div','special-options'),controls=element('div','special-controls');
  const checks=[[1,'Numbers'],[2,'Text'],[4,'Logicals'],[16,'Errors']].map(([id,name])=>({id,...checkBox(name,true)}));
  const types=group(...checks.map(c=>c.row)),related=selectInput('Trace level',[['direct','Direct only'],['all','All levels']]);
  const similar=selectInput('Rules',[['all','All'],['same','Same as '+active]]);
  const level=labelled('Trace level',[related]),rules=labelled('Rules',[similar]);
  const preview=element('div','special-count'),description=element('small');
  preview.setAttribute('role','status');
  const mode=()=>box.querySelector('input:checked').value;
  const settings=()=>({sheet:scope.value==='sheet',types:checks.filter(c=>c.el.checked).map(c=>c.id),
    indirect:related.value==='all',same:similar.value==='same'});
  const ui=panel('Go To Special','Select',()=>{selectSpecial(mode(),settings())});
  ui.dialog.classList.add('special-dialog');
  box.setAttribute('role','radiogroup');box.setAttribute('aria-label','Select cells');
  let focus;
  for(const [id,text] of specialChoices){
    const row=element('label','check'),radio=document.createElement('input');
    radio.type='radio';radio.name='special-mode';radio.value=id;
    if(id==='blanks'){radio.checked=true;focus=radio}
    row.append(radio,text);box.append(row);
  }
  let timer;
  function update(){
    const kind=mode(),labels={
      formulas:'Choose the result types to include. Hidden formulas are excluded.',
      constants:'Choose the types of entered values to include.',
      blanks:'Find empty cells. Formulas returning empty text and array results stay untouched.',
      visible:'Skip filtered rows and hidden rows or columns.',
      row:'Compare each row with its value or relative formula in column '+col(a.x)+'.',
      column:'Compare each column with its value or relative formula in row '+(a.y+1)+'.',
      region:'Expand around '+active+' to the nearest empty rows and columns.',
      array:'Select the full array containing '+active+'.',
      last:'Jump to the last used row and column.',
      precedents:'Find cells on this worksheet that supply values to '+active+'.',
      dependents:'Find formulas on this worksheet that refer to '+active+'.',
      unlocked:'Find cells marked as unlocked in their protection settings.'
    };
    types.hidden=!['constants','formulas'].includes(kind);
    level.hidden=!['precedents','dependents'].includes(kind);
    rules.hidden=!['conditions','validation'].includes(kind);
    scope.disabled=!level.hidden||['array','region','last'].includes(kind);
    description.textContent=labels[kind]||'Choose matches from the current selection or the entire worksheet.';
    preview.textContent='';ui.message.textContent='';clearTimeout(timer);
    const [l,t,r,d]=scope.value==='sheet'?usedCellRange():rect();
    if(!level.hidden||Math.max(mask?.ids.length||0,(r-l+1)*(d-t+1))>16000)return;
    timer=setTimeout(()=>{
      if(!ui.dialog.open)return;
      try{
        const {cells,range}=specialCells(kind,settings());
        const n=cells?.size??(range[2]-range[0]+1)*(range[3]-range[1]+1);
        preview.textContent=n.toLocaleString('en-US')+(n===1?' match':' matches')+(range?' · '+selectionAddress(range):'');
      }catch(e){preview.textContent=e.message}
    },75);
  }
  controls.append(types,level,rules,description,preview);
  ui.content.append(labelled('Look in',[scope]),box,controls);
  ui.content.oninput=update;
  ui.open(focus);update();
}

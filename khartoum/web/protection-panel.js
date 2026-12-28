"use strict";
function cellProtectionPanel(){
  const s=current(),area=activeAreas()?undefined:rect();
  requireUnprotected(s);if(area&&!activeBand())safeArea(...area);
  function mixed(name,key,defaultValue){
    const item=checkBox(name);
    let first;
    const include=value=>{
      value??=defaultValue;
      if(first===undefined){first=value;item.el.checked=value}
      else if(value!==first)item.el.indeterminate=true;
    };
    const held=activeBand();
    if(held){
      const [l,t,r,d]=held.limits;
      const columns=held.axis!=='y',lo=columns?l:t,hi=columns?r:d;
      const list=columns?s.columnStyles:s.rowStyles;
      if(hi-lo>=50000)throw Error('Select at most 50,000 rows or columns.');
      for(let i=lo;i<=hi;i++)include(list?.[i]?.[key]);
      for(const st of Object.values(columns?s.rowStyles||{}:s.columnStyles||{}))if(st[key]!=null)include(st[key]);
      for(const addr of Object.keys(s.styles)){
        const [x,y]=position(addr);
        if(selectedCell(x,y))include(lockSetting(s,x,y,key));
      }
    }else visibleArea((x,y)=>include(lockSetting(s,x,y,key)),area);
    return item;
  }
  const locked=mixed('Locked','locked',true),conceal=mixed('Hide formula','hideFormula',false);
  const p=panel('Cell protection','Apply',()=>change(()=>updateSelectionStyles(style=>{
    if(!locked.el.indeterminate)style.locked=locked.el.checked;
    if(!conceal.el.indeterminate)style.hideFormula=conceal.el.checked;
  })));
  p.content.append(element('p','',s.name+' · '+selectedSummary()),locked.row,conceal.row,
    element('small','','These settings take effect when you protect the sheet. Unlock cells where you want people to enter data.'));
  p.open(locked.el);
}
function setSheetProtection(s,blocked,unlock){
  requireUnprotected(s);
  if(protectedPassword(s))throw Error('Use Excel to change the password settings on this sheet.');
  change(()=>{
    if(unlock&&activeBand())updateSelectionStyles(style=>{style.locked=false});
    else if(unlock)visibleArea((x,y)=>{editCellStyle(s,x,y).locked=false},unlock===true?undefined:unlock);
    s.protection={...s.protection,sheet:true,objects:true,scenarios:true,...blocked};
  });
}
function unprotectSheet(s){
  if(protectedPassword(s))throw Error('Open this workbook in Excel to unlock the sheet with its password.');
  change(()=>{delete s.protection},false,s);
}
function protectionPanel(){
  const s=current();
  if(sheetProtected(s)){
    if(!protectedPassword(s))return unprotectSheet(s);
    const panelUI=panel('Protected sheet',null);
    panelUI.content.append(element('p','',s.name+' has password protection. You can edit unlocked cells. Open the workbook in Excel to enter its password and change the protection.'));
    panelUI.footer.lastChild.textContent='Close';panelUI.open();return;
  }
  const area=activeAreas()?true:rect(),permissions={};
  const options=element('div','sheet-permissions');
  const unlock=checkBox('Unlock '+selectedSummary()+' for data entry');
  const unlocked=Object.values(s.styles).filter(st=>st.locked===false).length;
  for(const [key,label] of [['selectLockedCells','Select locked cells'],['selectUnlockedCells','Select unlocked cells'],
    ['formatCells','Format cells'],['formatColumns','Format columns'],['formatRows','Format rows'],
    ['sort','Sort unlocked ranges'],['autoFilter','Use existing filters'],['insertHyperlinks','Insert links'],
    ['objects','Edit objects and notes'],['scenarios','Edit scenarios']]){
    const item=checkBox(label,key.startsWith('select'));
    options.append(item.row);permissions[key]=item.el;
  }
  const p=panel('Protect sheet','Protect',()=>{
    const flags=Object.fromEntries(Object.entries(permissions).map(([k,v])=>[k,!v.checked]));
    setSheetProtection(s,flags,unlock.el.checked?area:null);
    notice('Protected '+s.name+' · Use Tab to move between inputs');
  });
  p.content.append(element('p','',s.name+' · '+unlocked+' explicitly unlocked cells'),unlock.row,
    labelled('Allow people to',[options]),
    element('small','','This password-free setting guards against accidental changes. Anyone with the workbook can unprotect this sheet. It does not encrypt the file.'));
  p.open();
}
function structurePanel(){
  const active=book.structure?.lockStructure;
  if(active&&workbookKeys.some(k=>book.structure[k])){
    const p=panel('Protected workbook',null);
    p.content.append(element('p','','Open the workbook in Excel to unlock its structure with the existing password.'));p.open();return;
  }
  const p=panel('Workbook structure',active?'Unprotect':'Protect',()=>change(()=>{
    if(active){
      delete book.structure.lockStructure;
      if(!Object.keys(book.structure).length)delete book.structure;
    }else (book.structure??={}).lockStructure=true;
  }));
  p.content.append(element('p','',active?'Allow worksheets to be added, moved, renamed, hidden and deleted again.':
    'Prevent accidental changes to sheet names, visibility and order. Adding or removing worksheets will also be disabled.'),
    element('small','','Workbook structure protection leaves cell edits unchanged. It does not require a password.'));
  p.open();
}
function protectionItems(){
  const s=current();
  return [[sheetProtected(s)?protectedPassword(s)?'Protected sheet…':'Unprotect sheet':'Protect sheet…',protectionPanel,'Lock'],
    [book.structure?.lockStructure?'Protected workbook…':'Protect workbook structure…',structurePanel,'LockKeyhole']];
}

'use strict';
// A named style links six groups independently. Keep each cell's resolved
// format as the existing sheet and Blood interfaces expect. An edit to a
// definition propagates through the sparse style maps, never an entire grid.
const cellStyleParts={
  NumberFormat:['format','numFmt','decimals'],
  Alignment:['align','vertical','indent','wrap','shrink','rotation','direction'],
  Font:['font','size','bold','italic','strike','underline','color'],
  Border:['edges','border'],
  Fill:['bg','fillPattern','patternColor'],
  Protection:['locked','hideFormula']
};
const cellStyleKeys=Object.keys(cellStyleParts);
const stylePartLabel=key=>key==='NumberFormat'?'Number':key;
const styleKey=name=>name.trim().toUpperCase();
function stylePart(target,source,group){
  for(const key of cellStyleParts[group]){
    if(source[key]!==undefined)target[key]=typeof source[key]==='object'?structuredClone(source[key]):source[key];
    else delete target[key];
  }
}
function selectStyleParts(source,parts=cellStyleKeys){
  const out={};
  for(const key of parts)stylePart(out,source,key);
  return out;
}
function styleDiffers(st,base,key){
  if(st.styleOverrides?.includes(key))return true;
  if(key==='NumberFormat')return decimalFormat(st)!==decimalFormat(base);
  if(key==='Protection')return (st.locked!==false)!==(base.locked!==false)||!!st.hideFormula!==!!base.hideFormula;
  return cellStyleParts[key].some(k=>{
    const a=st[k]||null,b=base[k]||null;
    return a!==b&&(k!=='edges'||JSON.stringify(a)!==JSON.stringify(b));
  });
}
function normalDefinition(source=book){
  return source.cellStyles?.[0]||{name:'Normal',builtinId:0,groups:cellStyleKeys,format:{}};
}
function defaultCellFormat(s){
  const st=book?.cellStyles?.[0]?.format;
  return st&&Object.keys(st).length&&book.sheets.includes(s)?st:EMPTY_STYLE;
}
function builtinCellStyles(){
  const base=normalDefinition(),ink='#1f497d',muted='#707070',gray='#a5a5a5';
  const line=(style='thin',color=gray)=>({style,color});
  const stroke=(color=gray)=>({edges:Object.fromEntries(['left','top','right','bottom'].map(k=>[k,line('thin',color)]))});
  const categories=new Map(),storedByName=new Map(),storedById=new Map();
  for(const st of book.cellStyles||[]){
    storedByName.set(styleKey(st.name),st);
    if(st.builtinId!=null)storedById.set(st.builtinId,st);
  }
  function add(section,builtinId,name,format,groups){
    if(!categories.has(section))categories.set(section,[]);
    const stored=storedById.get(builtinId);
    if(stored?.hidden||book.removedStyles?.includes(builtinId))return;
    if(!stored&&storedByName.has(styleKey(name)))return;
    categories.get(section).push(stored||{name,builtinId,format,groups});
  }
  const state='Good, bad and neutral',models='Data and model',head='Titles and headings';
  add(state,0,base.name,base.format,cellStyleKeys);
  for(const [id,name,color,bg] of [[26,'Good','#006100','#c6efce'],[27,'Bad','#9c0006','#ffc7ce'],[28,'Neutral','#865600','#ffeb9c']])
    add(state,id,name,{color,bg},['Font','Fill']);
  for(const [id,name,format] of [
    [20,'Input',{...stroke(),color:'#3f3f76',bg:'#ffcc99'}],
    [21,'Output',{...stroke('#3f3f3f'),color:'#3f3f3f',bg:'#f2f2f2',bold:true}],
    [22,'Calculation',{...stroke(),color:'#9f450e',bg:'#f2f2f2',bold:true}],
    [23,'Check Cell',{...stroke(),color:'#ffffff',bg:'#666970',bold:true}],
    [24,'Linked Cell',{color:'#7030a0',edges:{bottom:line('double','#7030a0')}}],
    [10,'Note',{...stroke('#b2b2b2'),color:'#242424',bg:'#ffffcc'}],
    [11,'Warning Text',{color:'#c81928'}],[53,'Explanatory Text',{color:muted,italic:true}],
    [8,'Hyperlink',{color:'#0563c1',underline:true}],[9,'Followed Hyperlink',{color:'#954f72',underline:true}]
  ])add(models,id,name,format,['Font',...(format.edges?['Border']:[]),...(format.bg?['Fill']:[])]);
  add(head,15,'Title',{size:18,bold:true,color:ink},['Font']);
  for(let i=0;i<4;i++)add(head,i+16,'Heading '+(i+1),{size:[15,13,12,11][i],bold:true,color:ink,
    ...(i<3?{edges:{bottom:line(i?'thin':'medium',i===2?'#b4c6e7':'#4472c4')}}:{})},['Font','Border']);
  add(head,25,'Total',{bold:true,edges:{top:line('thin','#4472c4'),bottom:line('double','#4472c4')}},['Font','Border']);
  for(const [id,name,code] of [[3,'Comma','#,##0.00'],[4,'Currency','"$"#,##0.00'],[5,'Percent','0%'],
    [6,'Comma [0]','#,##0'],[7,'Currency [0]','"$"#,##0']])
    add('Number formats',id,name,publicNumberFormat(code),['NumberFormat']);
  const accents=book.styleAccents||['#4472c4','#ed7d31','#a5a5a5','#ffc000','#5b9bd5','#70ad47'];
  for(const [i,amount] of [100,20,40,60].entries())for(const [k,color] of accents.entries()){
    const bg='#'+color.slice(1).match(/../g).map(hex=>Math.round(255+(parseInt(hex,16)-255)*amount/100).toString(16).padStart(2,'0')).join('');
    add('Themed cell styles',29+k*4+i,(i?amount+'% - ':'')+'Accent'+(k+1),{bg,color:displayColor('',bg)},['Font','Fill']);
  }
  const used=new Set([...categories.values()].flat().map(item=>item.builtinId));
  const custom=(book.cellStyles||[]).filter(st=>!st.hidden&&!used.has(st.builtinId));
  if(custom.length)return new Map([['Custom',custom],...categories]);
  return categories;
}
function validateStyleCatalog(source){
  const list=source.cellStyles||[],seen=new Set(),parsed=new WeakMap();
  if(!Array.isArray(list)||list.length>65490)throw Error('Invalid list of cell styles.');
  if(source.indexedColors!=null&&(!Array.isArray(source.indexedColors)||source.indexedColors.length>64||
    !source.indexedColors.every(c=>typeof c==='string'&&/^[\da-f]{6}$/i.test(c))))throw Error('Invalid indexed color palette.');
  if(source.styleAccents!=null&&(!Array.isArray(source.styleAccents)||source.styleAccents.length!==6||
    !source.styleAccents.every(c=>/^#[\da-f]{6}$/i.test(c))))throw Error('Invalid cell style colors.');
  if(source.removedStyles!=null&&(!Array.isArray(source.removedStyles)||!source.removedStyles.every(n=>Number.isInteger(n)&&n>0&&n<256)))
    throw Error('Invalid removed styles.');
  for(const [i,item] of list.entries()){
    if(!item||typeof item.name!=='string'||!item.name.trim()||item.name.length>255||/[\x00-\x1f]/.test(item.name)||
       (i===0)!==(item.builtinId===0)||item.builtinId!=null&&(!Number.isInteger(item.builtinId)||item.builtinId<0||item.builtinId>255)||
       !Array.isArray(item.groups)||item.groups.length>6||!item.groups.every(v=>cellStyleKeys.includes(v))||
       !item.format||typeof item.format!=='object'||Array.isArray(item.format))throw Error('Invalid cell style definition.');
    const id=styleKey(item.name);
    if(seen.has(id))throw Error('A cell style with that name already exists.');
    seen.add(id);
    if(!parsed.has(item.format)){
      const clean=selectStyleParts(item.format);validateCellFormat(clean);parsed.set(item.format,clean);
    }
    item.format=parsed.get(item.format);
  }
}
function registerStyle(definition){
  const list=book.cellStyles??=[];
  if(!list.length)list.push(structuredClone(normalDefinition()));
  if(list.some(item=>styleKey(item.name)===styleKey(definition.name)))return;
  if(list.length>=65490)throw Error('There are too many cell styles for this workbook.');
  list.push(structuredClone(definition));
}
function setNamedFormat(st,definition){
  if(definition.builtinId===0){
    for(const key of cellStyleKeys)stylePart(st,definition.format,key);
    delete st.styleName;
  }else{
    for(const key of definition.groups)stylePart(st,definition.format,key);
    st.styleName=definition.name;
  }
  delete st.styleOverrides;
}
function applyCellStyle(definition){
  const useFont=definition.groups.includes('Font');
  changeSheets(()=>{
    const s=current();requireAction(s,'formatCells');
    registerStyle(definition);
    updateSelectionStyles(st=>setNamedFormat(st,definition),
      {runs:useFont?(x,y)=>changeRunDefaults(x,y,Object.fromEntries(cellStyleParts.Font.map(k=>[k,null]))):null});
  },true);
}
// Apply one or many edits in a single pass. A workbook with copied styles
// can contain tens of thousands of names and only a few active links.
function changeStyleDefinitions(operations){
  const root=normalDefinition(),edits=new Map(),items=new Map();
  for(const item of book.cellStyles?.length?book.cellStyles:[root])items.set(styleKey(item.name),item);
  for(const {old,item} of operations){
    if(old){
      const key=styleKey(old.name);
      if(old.builtinId===0){
        if(!item)throw Error('Normal cannot be deleted.');
        for(const s of book.sheets)requireUnprotected(s);
      }
      edits.set(key,{old,item});
      if(!item||styleKey(item.name)!==key)items.delete(key);
      if(!item&&old.builtinId!=null)(book.removedStyles??=[]).push(old.builtinId);
    }
    if(item){
      const key=styleKey(item.name);
      if(items.has(key)&&(!old||key!==styleKey(old.name)))throw Error('A cell style with that name already exists.');
      items.set(key,item);
    }
  }
  if(items.size>65490)throw Error('There are too many cell styles for this workbook.');
  if(edits.size)for(const s of book.sheets)for(const map of [s.styles,s.rowStyles,s.columnStyles])if(map){
    for(const [addr,st] of Object.entries(map)){
      const op=edits.get(styleKey(st.styleName||root.name));if(!op)continue;
      const {old,item}=op,out={...st};
      for(const group of cellStyleKeys){
        const before=old.groups.includes(group)?old.format:root.format;
        if(styleDiffers(st,before,group))continue;
        if(item?.groups.includes(group))stylePart(out,item.format,group);
        else if(old.groups.includes(group))stylePart(out,root.format,group);
      }
      if(!item||old.builtinId===0){
        delete out.styleName;delete out.styleOverrides;
      }else out.styleName=item.name;
      map[addr]=out;
    }
  }
  book.cellStyles=Array.from(items.values());
}
function saveCellStyle(draft,old=null){
  const next=structuredClone(draft);
  next.name=next.name.trim();
  if(!next.name||next.name.length>255||/[\x00-\x1f]/.test(next.name))throw Error('Enter a style name of 1–255 characters.');
  if(!next.groups.length)throw Error('Choose at least one format to include.');
  const id=styleKey(next.name);
  if((!old||styleKey(old.name)!==id)&&[...(book.cellStyles||[]),...[...builtinCellStyles().values()].flat()].some(d=>styleKey(d.name)===id))
    throw Error('A cell style with that name already exists.');
  if(old?.builtinId!=null&&old.name!==next.name)throw Error('Duplicate a built-in style to give it a different name.');
  if(old?.builtinId!=null)next.customBuiltin=true;
  if(next.builtinId===0)next.groups=[...cellStyleKeys];
  validateCellFormat(next.format);
  change(()=>changeStyleDefinitions([{old,item:next}]),true);
  return next;
}

"use strict";
// Excel 2010 worksheet extension. Use namespaced children because <xm:f>
// is an address and must never be decoded as a worksheet formula.
const nsExcel14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const nsExcelFormula='http://schemas.microsoft.com/office/excel/2006/main';
function excelExtension(xml,uri){
  const list=child(xml.documentElement,'extLst')||sheetTag(xml,'extLst');
  const ext=xmlChild(list,'ext',{uri});
  ext.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:x14',nsExcel14);
  return ext;
}
function excel14Child(parent,tag,attrs={},text){
  const node=parent.ownerDocument.createElementNS(tag.startsWith('xm:')?nsExcelFormula:nsExcel14,tag.includes(':')?tag:'x14:'+tag);
  for(const [name,value] of Object.entries(attrs))if(value!=null)node.setAttribute(name,value);
  if(text!=null)node.textContent=text;
  parent.append(node);return node;
}
function excel14Root(xml,uri,tag){
  const root=excel14Child(excelExtension(xml,uri),tag);
  root.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:xm',nsExcelFormula);
  return root;
}
function readExcelSparks(s,xml,theme,warnings){
  const used=new Set();
  let total=0;
  for(const el of xml.getElementsByTagNameNS(nsExcel14,'sparklineGroup')){
    try{
      const group=sparkGroup({kind:attr(el,'type')||'line',weight:el.hasAttribute('lineWeight')?+attr(el,'lineWeight'):.75,
        blanks:attr(el,'displayEmptyCellsAs')||'zero',series:[]});
      for(const key of sparkFlags)if(flag(el,key))group[key]=true;
      for(const axis of ['min','max']){
        const mode=axis+'AxisType',num='manual'+initialCap(axis);
        if(attr(el,mode))group[mode]=attr(el,mode);
        if(group[mode]==='custom')group[num]=Number(attr(el,num));
      }
      for(const key of Object.keys(sparkColors)){
        const color=excelRuleColor(child(el,'color'+initialCap(key)),theme);
        if(color)group.colors[key]=color.toLowerCase();
      }
      if(flag(el,'dateAxis'))group.dates=child(el,'f')?.textContent.trim();
      for(const item of childrenNamed(child(el,'sparklines'),'sparkline')){
        const address=child(item,'sqref')?.textContent.trim().toUpperCase().replaceAll('$','');
        const data=child(item,'f')?.textContent.trim();
        group.series.push({address,data});
      }
      const count=checkSparkGroup(group,s.name);
      if(group.series.some(x=>used.has(x.address))||total+count>sparkPointLimit)throw Error();
      for(const {address} of group.series)used.add(address);
      total+=count;
      (s.sparklines??=[]).push(group);
    }catch{warnings.add('some sparklines with unsupported sources or settings')}
  }
}
function writeExcelSparks({s,xml}){
  if(!s.sparklines?.length)return;
  const root=excel14Root(xml,'{05C60535-1F16-4fd2-B633-F4F36F0B64E0}','sparklineGroups');
  const address=text=>text.includes('!')?text:quoteSheet(s.name)+'!'+text;
  for(const g of s.sparklines){
    const attrs={type:g.kind,lineWeight:g.weight,displayEmptyCellsAs:g.blanks,dateAxis:g.dates?1:null,
      minAxisType:g.minAxisType,maxAxisType:g.maxAxisType,
      manualMin:g.minAxisType==='custom'?g.manualMin:null,manualMax:g.maxAxisType==='custom'?g.manualMax:null};
    for(const flag of sparkFlags)if(g[flag])attrs[flag]=1;
    const el=excel14Child(root,'sparklineGroup',attrs);
    for(const key of Object.keys(sparkColors))excel14Child(el,'color'+initialCap(key),{rgb:excelRGB(g.colors[key])});
    if(g.dates)excel14Child(el,'xm:f',{},address(g.dates));
    const list=excel14Child(el,'sparklines');
    for(const item of g.series){
      const node=excel14Child(list,'sparkline');
      excel14Child(node,'xm:f',{},address(item.data));
      excel14Child(node,'xm:sqref',{},item.address);
    }
  }
}

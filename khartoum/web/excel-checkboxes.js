"use strict";
// MS-XLSX XFComplement, XFControls and Checkbox. Complement indexes refer
// to a mapper array. Its entries point into the workbook's property bags.
const nsFeatureBags='http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag';
function checkboxFormats(files,rels,warnings){
  const result={xf:new Set(),dxf:new Set()};
  const rel=[...rels.values()].find(r=>!r.external&&r.type.toLowerCase()==='featurepropertybag');
  if(!rel)return result;
  try{
    const doc=xmlPart(files,rel.target),root=doc.documentElement;
    if(root.namespaceURI!==nsFeatureBags)throw Error();
    const bags=childrenNamed(root,'bag');
    const resolve=el=>/^\d+$/.test(el?.textContent||'')?bags[+el.textContent]:null;
    const find=(bag,tag,key)=>childrenNamed(bag,tag).find(item=>attr(item,'k')===key);
    for(const [kind,key] of [['XF','xf'],['DXF','dxf']]){
      const mapper=bags.find(b=>attr(b,'type')===kind+'Complements');
      const refs=find(mapper,'a','MappedFeaturePropertyBags');
      for(const [i,id] of childrenNamed(refs,'bagId').entries()){
        const complement=resolve(id);
        if(!['XFComplement','DXFComplement'].includes(attr(complement,'type')))continue;
        const controls=resolve(find(complement,'bagId','XFControls'));
        if(attr(controls,'type')!=='XFControls')continue;
        const control=resolve(find(controls,'bagId','CellControl'));
        if(attr(control,'type')==='Checkbox')result[key].add(i);
        else warnings.add('some cell controls');
      }
    }
  }catch{warnings.add('unreadable Excel cell controls')}
  return result;
}
function hasCheckStyle(el,ids,tag){
  if(!ids?.size)return false;
  for(const xf of el.getElementsByTagNameNS(nsFeatureBags,tag)){
    const i=attr(xf,'i');
    if(/^\d+$/.test(i)&&ids.has(+i))return true;
  }
  return false;
}
function writeCheckStyle(node,differential=false){
  const uri=differential?'{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}':'{C7286773-470A-42A8-94C5-96B5CB345126}';
  const ext=xmlChild(child(node,'extLst')||xmlChild(node,'extLst'),'ext',{uri});
  ext.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:xfpb',nsFeatureBags);
  const item=node.ownerDocument.createElementNS(nsFeatureBags,differential?'xfpb:DXFComplement':'xfpb:xfComplement');
  item.setAttribute('i','0');ext.append(item);
}
function writeCheckParts(files,types,rels,styles){
  const dxf=!!firstTag(styles,'DXFComplement');
  if(!dxf&&!firstTag(styles,'xfComplement'))return;
  const doc=newDocument('FeaturePropertyBags',nsFeatureBags),root=doc.documentElement;
  xmlChild(root,'bag',{type:'Checkbox'});
  xmlChild(xmlChild(root,'bag',{type:'XFControls'}),'bagId',{k:'CellControl'},0);
  xmlChild(xmlChild(root,'bag',{type:'XFComplement'}),'bagId',{k:'XFControls'},1);
  for(const type of dxf?['XFComplements','DXFComplements']:['XFComplements']){
    const mapper=xmlChild(root,'bag',{type,extRef:type+'MapperExtRef'});
    xmlChild(xmlChild(mapper,'a',{k:'MappedFeaturePropertyBags'}),'bagId',{},2);
  }
  const path='xl/featurePropertyBag/featurePropertyBag.xml';
  const list=rels.documentElement;
  xmlChild(list,'Relationship',{Id:'kh'+(list.childElementCount+1),
    Type:'http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag',Target:path.slice(3)});
  xmlChild(types.documentElement,'Override',{PartName:'/'+path,ContentType:'application/vnd.ms-excel.featurepropertybag+xml'});
  savePart(files,path,doc);
}

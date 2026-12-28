'use strict';
// In cellStyleXfs applyFont etc. opt out of a group. In cellXfs they
// indicate local overrides that survive later edits to the parent style.
// MS-OI29500 §18.8.45. Some producers omit the flags but store resolved
// values in both records. Preserve differences even for those workbooks.
function readStyleCatalog(doc,parse,warnings){
  const nodes=childrenNamed(firstTag(doc,'cellStyleXfs'),'xf'),byIndex=new Map(),names=new Set(),items=[];
  const styles=childrenNamed(firstTag(doc,'cellStyles'),'cellStyle'),definitions=new Map();
  let serializer;
  for(const node of styles){
    const index=+attr(node,'xfId'),xf=nodes[index],name=readExcelString(attr(node,'name')).trim();
    const key=styleKey(name);
    if(!xf||!name||name.length>255||/[\x00-\x1f]/.test(name)||names.has(key)||items.length>=65489){
      warnings.add('unavailable cell styles');continue;
    }
    // Copied workbooks can have tens of thousands of distinct style names
    // backed by only a few dozen different formats. Share immutable values.
    // xmldom in the CLI and batch worker has no outerHTML. An undefined
    // key would merge every style with Normal, including hidden formulas
    // and unlocked inputs. Include child elements such as protection.
    const signature=xf.outerHTML??(serializer??=new XMLSerializer()).serializeToString(xf);
    if(!definitions.has(signature))definitions.set(signature,{format:selectStyleParts(parse(xf)),
      groups:cellStyleKeys.filter(k=>!['0','false'].includes(attr(xf,'apply'+k)))});
    const item={name,...definitions.get(signature)};
    const id=+attr(node,'builtinId');
    if(node.hasAttribute('builtinId')&&Number.isInteger(id)&&id>=0&&id<=255)item.builtinId=id;
    if(!index&&key==='NORMAL')item.builtinId=0;
    if(flag(node,'hidden'))item.hidden=true;
    if(flag(node,'customBuiltin'))item.customBuiltin=true;
    if(node.hasAttribute('iLevel')&&+attr(node,'iLevel')>=0&&+attr(node,'iLevel')<8)item.level=+attr(node,'iLevel');
    if(item.builtinId===0){
      if(items[0]?.builtinId===0)continue;
      items.unshift(item);
    }else items.push(item);
    if(!byIndex.has(index))byIndex.set(index,item);
    names.add(key);
  }
  if(items.length&&items[0].builtinId!==0){
    const name=names.has('NORMAL')?'Normal (default)':'Normal';
    items.unshift({name,builtinId:0,format:nodes[0]?selectStyleParts(parse(nodes[0])):{},groups:[...cellStyleKeys]});
  }
  return {items,byIndex};
}
function readStyleReferences(doc,parse,warnings){
  const {items,byIndex}=readStyleCatalog(doc,parse,warnings);
  const formats=childrenNamed(firstTag(doc,'cellXfs'),'xf').map(xf=>{
    const st=parse(xf),parent=byIndex.get(+attr(xf,'xfId'));
    if(!parent||parent.builtinId===0)return st;
    st.styleName=parent.name;
    // A cell XF normally contains the resolved values. Some minimal files
    // leave individual groups entirely to their named style.
    for(const k of parent.groups){
      const attrName={Font:'fontId',Fill:'fillId',NumberFormat:'numFmtId',Border:'borderId'}[k];
      if(flag(xf,'apply'+k)){
        if(!styleDiffers(st,parent.format,k))(st.styleOverrides??=[]).push(k);
      }else if(attrName?!xf.hasAttribute(attrName):!child(xf,k.toLowerCase())){
        stylePart(st,parent.format,k);
      }
    }
    return st;
  });
  return {items,formats};
}
function styleAttributes(st,definition,base){
  const attrs={};
  for(const k of cellStyleKeys){
    if(base){
      if(!definition.groups.includes(k))attrs['apply'+k]=0;
    }else if(styleDiffers(st,definition.format,k))attrs['apply'+k]=1;
  }
  return attrs;
}

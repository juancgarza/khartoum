"use strict";
const defaultIndexedColors=('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '+
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '+
  '800000 008000 000080 808000 800080 008080 C0C0C0 808080 '+
  '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF '+
  '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF '+
  '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 '+
  '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 '+
  '003366 339966 003300 333300 993300 993366 333399 333333').split(' ');
function readRunStyle(node,theme){
  const result={};
  if(!node)return result;
  for(const [key,name] of Object.entries(runBooleans)){
    const el=child(node,name);
    if(el)result[key]=!['false','0','off'].includes(attr(el,'val'));
  }
  const val=name=>attr(child(node,name),'val');
  if(child(node,'u')){
    const u=val('u')||'single';
    result.underline=runUnderline.includes(u)?u:false;
  }
  if(runScripts.includes(val('vertAlign')))result.script=val('vertAlign');
  if(['major','minor','none'].includes(val('scheme')))result.scheme=val('scheme');
  for(const [key,tag] of [['font','rFont'],['size','sz'],['family','family'],['charset','charset']]){
    const v=val(tag);
    if(!v)continue;
    const value=key==='font'?v:+v;
    if(validRunStyle({[key]:value}))result[key]=value;
  }
  const c=child(node,'color');
  if(c){
    let color=excelRuleColor(c,theme);
    if(!color&&c.hasAttribute('indexed')){
      const idx=+attr(c,'indexed');
      color=colorValue(theme,'#'+(theme.indexed?.[idx]||defaultIndexedColors[idx]||''));
    }
    if(color)result.color=color.toLowerCase();
  }
  return result;
}
function richString(node,warnings,theme){
  if(!node||!child(node,'r'))return annotatedText(node,warnings);
  let text='';
  const runs=[];
  for(const part of node.children){
    if(part.localName!=='r'&&part.localName!=='t')continue;
    const t=part.localName==='r'?child(part,'t'):part;
    const v=readExcelString(t?.textContent||'');
    if(!v)continue;
    text+=v;
    pushTextRun(runs,text.length,readRunStyle(child(part,'rPr'),theme));
  }
  const data=annotatedText(node,warnings,text);
  if(!runs.some(r=>Object.keys(r.style).length))return data;
  if(!validTextRuns(text,runs)){warnings.add('invalid rich text');return data}
  return typeof data==='string'?{text,runs}:{...data,runs};
}
function writeRunStyle(part,style){
  if(!Object.keys(style).length)return;
  const p=xmlChild(part,'rPr');
  const field=(k,v)=>{if(v!=null)xmlChild(p,k,{val:v})};
  field('rFont',style.font);field('charset',style.charset);field('family',style.family);
  for(const [k,tag] of Object.entries(runBooleans))if(style[k]!=null)field(tag,+style[k]);
  if(style.color)xmlChild(p,'color',{rgb:'FF'+style.color.slice(1).toUpperCase()});
  field('sz',style.size);
  if(style.underline!=null)field('u',style.underline===true?'single':style.underline||'none');
  field('vertAlign',style.script);field('scheme',style.scheme);
}
function writeTextContent(parent,text,runs){
  function literal(el,value){
    const node=xmlChild(el,'t',{},escapeExcelText(value));
    if(value.trim()!==value)node.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
  }
  if(!runs||!validTextRuns(text,runs)){literal(parent,text);return}
  let start=0;
  for(const {end,style} of runs){
    const run=xmlChild(parent,'r');
    writeRunStyle(run,style);
    literal(run,text.slice(start,end));start=end;
  }
}

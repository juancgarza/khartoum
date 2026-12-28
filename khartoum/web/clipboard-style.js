"use strict";
// Only copy properties understood by the worksheet. Neither this CSS nor
// the original DOM ever becomes part of the document displaying the grid.
const clipboardSides=['top','right','bottom','left'];
const clipboardProps=new Set(['font-weight','font-style','font-size','font-family',
  'color','background','background-color','text-decoration','text-decoration-line',
  'vertical-align','text-align','white-space','direction','display','visibility',
  'mso-number-format','mso-rotate','width','border',...clipboardSides.map(side=>'border-'+side)]);
function clipboardCSS(input){
  const css=Object.create(null);
  if(!input||input.length>16384)return css;
  let from=0,quote='';
  for(let i=0;i<=input.length;i++){
    const c=input[i];
    if(c==='\\'){i++;continue}
    if(quote){if(c===quote)quote='';continue}
    if(c==='"'||c==="'"){quote=c;continue}
    if(c!==';'&&i<input.length)continue;
    const item=input.slice(from,i),colon=item.indexOf(':');
    from=i+1;
    if(colon<=0)continue;
    const key=item.slice(0,colon).trim().toLowerCase();
    if(!clipboardProps.has(key))continue;
    const value=item.slice(colon+1).replace(/\s*!important\s*$/i,'').trim();
    if(value&&value.length<=2048)css[key]=value;
  }
  return css;
}
function clipboardRulesCSS(root){
  const rules=new Map();
  let size=0;
  for(const node of root.querySelectorAll('style')){
    const css=node.textContent;
    if((size+=css.length)>512*1024)break;
    // Excel assigns a class per style. Match simple tag and class selectors
    // only. Do not interpret selectors, imports, or linked stylesheets.
    for(const block of css.split('}')){
      const at=block.lastIndexOf('{');
      if(at<1)continue;
      const fields=clipboardCSS(block.slice(at+1));
      for(const name of block.slice(block.lastIndexOf(';',at)+1,at).replace(/<!--|-->|\/\*[\s\S]*?\*\//g,'').split(',')){
        const key=name.trim().toLowerCase();
        if(!/^(?:td|th|tr|table|col|span|font|b|i)?(?:\.[\w-]{1,96})?$/.test(key)||!key)continue;
        if(rules.size>=4096)break;
        rules.set(key,{...rules.get(key),...fields});
      }
    }
  }
  return el=>{
    const tag=el.localName,props={...rules.get(tag)};
    for(const name of (el.getAttribute('class')||'').toLowerCase().split(/\s+/,16)){
      if(name)Object.assign(props,rules.get('.'+name),rules.get(tag+'.'+name));
    }
    return Object.assign(props,clipboardCSS(el.getAttribute('style')));
  };
}
function clipboardColor(value){
  if(!value||typeof value!=='string')return;
  const v=value.trim().toLowerCase();
  if(/^#[\da-f]{6}$/.test(v))return v;
  if(/^#[\da-f]{3}$/.test(v))return '#'+v.slice(1).replace(/./g,'$&$&');
  const rgb=/^rgba?\(\s*(\d{1,3})[, ]+\s*(\d{1,3})[, ]+\s*(\d{1,3})(?:\s*[,/]\s*1(?:\.0+)?)?\s*\)$/.exec(v);
  if(rgb&&rgb.slice(1).every(n=>+n<=255))return '#'+rgb.slice(1).map(n=>(+n).toString(16).padStart(2,'0')).join('');
  if(/^[a-z]{3,24}$/.test(v)&&!['transparent','currentcolor','inherit','unset','revert','initial'].includes(v)&&CSS.supports('color',v)){
    const hex=colorRGB(v);
    if(/^#[\da-f]{6}$/i.test(hex))return hex;
  }
}
function clipboardFont(value){
  if(typeof value!=='string')return;
  const font=value.split(',')[0]?.trim().replace(/^["']|["']$/g,'');
  if(font&&/^[\p{L}\p{N} ._-]{1,128}$/u.test(font))return font;
}
function clipboardPixels(value){
  const m=/^(\d+(?:\.\d+)?|\.\d+)(px|pt|in|cm|mm)?$/i.exec(value||'');
  if(m)return +m[1]*({pt:4/3,in:96,cm:96/2.54,mm:96/25.4}[m[2]?.toLowerCase()]||1);
}
function clipboardBorder(value){
  if(!value||/\b(none|hidden)\b/i.test(value))return;
  const type=value.match(/\b(solid|double|dashed|dotted)\b/i)?.[1].toLowerCase();
  if(!type)return;
  const width=clipboardPixels(value.match(/(?:^|\s)([\d.]+(?:pt|px)?)(?:\s|$)/i)?.[1]);
  if(width===0)return;
  const color=clipboardColor(value.match(/#(?:[\da-f]{6}|[\da-f]{3})\b|rgba?\([^)]*\)/i)?.[0])||'#000000';
  const style=type==='solid'?width>2.6?'thick':width>1.4?'medium':'thin':type;
  return {style,color};
}
function clipboardTextStyle(el,css){
  const tag=el.localName,style={},attr=k=>el.getAttribute(k);
  const weight=css['font-weight'],decoration=css['text-decoration-line']||css['text-decoration'];
  if(weight)style.bold=/bold/i.test(weight)||+weight>=600;
  else if(['th','strong','b'].includes(tag))style.bold=true;
  if(css['font-style'])style.italic=/italic|oblique/i.test(css['font-style']);
  else if(tag==='i'||tag==='em')style.italic=true;
  if(decoration){
    style.underline=/underline/i.test(decoration);style.strike=/line-through/i.test(decoration);
  }else if(tag==='u')style.underline=true;
  else if(['s','del','strike'].includes(tag))style.strike=true;
  if(['sup','sub'].includes(tag))style.script=tag==='sup'?'superscript':'subscript';
  if(['super','sub'].includes(css['vertical-align']))style.script=css['vertical-align']==='super'?'superscript':'subscript';
  const font=clipboardFont(css['font-family']||attr('face')),color=clipboardColor(css.color||attr('color'));
  const size=css['font-size'],px=clipboardPixels(size);
  const points=px?Math.round(px*75)/100:tag==='font'?[0,8,10,12,14,18,24,36][+attr('size')]:0;
  if(points>=1&&points<=409)style.size=points;
  if(color)style.color=color;
  if(font)style.font=font;
  return style;
}
function clipboardCellStyle(el,css){
  const st=clipboardTextStyle(el,css),attr=k=>el.getAttribute(k);
  const align=(css['text-align']||attr('align')||'').toLowerCase();
  const vertical=(css['vertical-align']||attr('valign')||'').toLowerCase();
  if(['left','center','right','justify'].includes(align))st.align=align;
  if(['top','middle','bottom','center'].includes(vertical))st.vertical=vertical==='middle'?'center':vertical;
  if(['rtl','ltr'].includes(css.direction))st.direction=css.direction;
  if(['normal','pre-wrap','pre-line','break-spaces'].includes(css['white-space']))st.wrap=true;
  const bg=clipboardColor(css['background-color']||css.background||attr('bgcolor'));
  if(bg)st.bg=bg;
  const rotation=Number(css['mso-rotate']);
  if(Number.isInteger(rotation)&&Math.abs(rotation)<=90&&rotation)st.rotation=rotation;
  for(const side of clipboardSides){
    const edge=clipboardBorder(css['border-'+side]||css.border);
    if(edge)(st.edges??={})[side]=edge;
  }
  return st;
}
function clipboardFormat(code){
  if(typeof code!=='string'||!code||code.length>512||/[\0-\x1f]/.test(code))return '';
  if(/^(?:general|boolean|standard date)$/i.test(code))return '';
  try{
    worksheetNumber(code,1234.5,false);
    return code;
  }catch{return ''}
}
function clipboardMsoFormat(code){
  if(!code)return '';
  const raw=code.replace(/^(["'])(.*)\1$/,'$2')
    .replace(/\\([a-f\d]{4})\s?|\\(.)/gi,(_,hex,c)=>hex?String.fromCharCode(parseInt(hex,16)):c);
  const known={'short date':'m/d/yyyy','long date':'dddd, mmmm d, yyyy','general date':'m/d/yyyy h:mm AM/PM',
    'medium date':'d-mmm-yy','short time':'hh:mm','medium time':'h:mm AM/PM','long time':'h:mm:ss AM/PM',
    percent:'0.00%',currency:'"$"#,##0.00',standard:'#,##0.00',fixed:'0.00',scientific:'0.00E+00',text:'@'};
  const key=raw.toLowerCase();
  return clipboardFormat(Object.hasOwn(known,key)?known[key]:raw);
}

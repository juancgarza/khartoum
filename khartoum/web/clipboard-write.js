"use strict";
// HTML and TSV are public clipboard formats. Export results, never formula
// sources, hyperlink targets, notes, workbook IDs, or embedded documents.
const clipboardHTMLLimit=12*1024*1024;
function clipboardMarkup(text){
  return String(text).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
    .replaceAll('"','&quot;').replaceAll("'",'&#39;');
}
function clipboardCalendar(mask){
  return !!mask&&Codec.SSF.is_date(mask)&&/[yd]|m{3}/i.test(mask.replace(/"[^"]*"|\[[^\]]*\]|\\./g,''));
}
function clipboardAppearance(st,format){
  const props=[],font=clipboardFont(st.font),color=clipboardColor(st.color),bg=clipboardColor(st.bg);
  if(font)props.push('font-family:"'+font+'"');
  if(st.size>=1&&st.size<=409)props.push('font-size:'+Number(st.size)+'pt');
  if(st.bold)props.push('font-weight:bold');
  if(st.italic)props.push('font-style:italic');
  if(st.underline||st.strike)props.push('text-decoration:'+[st.underline&&'underline',st.strike&&'line-through'].filter(Boolean).join(' '));
  if(color)props.push('color:'+color);
  if(bg)props.push('background-color:'+bg);
  if(['left','right','center','justify'].includes(st.align))props.push('text-align:'+st.align);
  if(['top','bottom','center'].includes(st.vertical))props.push('vertical-align:'+(st.vertical==='center'?'middle':st.vertical));
  if(['superscript','subscript'].includes(st.script))props.push('vertical-align:'+(st.script==='superscript'?'super':'sub'));
  if(st.wrap)props.push('white-space:pre-wrap');
  if(st.direction==='rtl')props.push('direction:rtl');
  if(Number.isInteger(st.rotation)&&Math.abs(st.rotation)<=90&&st.rotation)props.push('mso-rotate:'+st.rotation);
  for(const side of clipboardSides){
    const edge=st.edges?.[side]||st.border&&{};
    if(!edge)continue;
    const line=['double','dashed','dotted'].includes(edge.style)?edge.style:'solid';
    const width=edge.style==='medium'?2:['double','thick'].includes(edge.style)?3:1;
    props.push('border-'+side+':'+width+'px '+line+' '+(clipboardColor(edge.color)||'#000000'));
  }
  if(format){
    const mask=format.replace(/["\\<>\x00-\x1f]/g,c=>'\\'+c.charCodeAt(0).toString(16).padStart(4,'0')+' ');
    props.push('mso-number-format:"'+mask+'"');
  }
  return props.length?' style="'+clipboardMarkup(props.join(';'))+'"':'';
}
function clipboardContent(text,runs){
  const write=s=>clipboardMarkup(s).replaceAll('\n','<br>');
  if(!runs?.length||!validTextRuns(text,runs))return write(text);
  let from=0;
  return runs.map(({end,style})=>{
    const part='<span'+clipboardAppearance(style)+'>'+write(text.slice(from,end))+'</span>';
    from=end;return part;
  }).join('');
}
function clipboardLegacyText(content,st){
  // Calc's StarCalc HTML reader still uses the HTML font and emphasis
  // elements. Modern readers receive the same appearance through CSS.
  const font=clipboardFont(st.font),color=clipboardColor(st.color);
  if(color||font)content='<font'+(color?' color="'+color+'"':'')+(font?' face="'+clipboardMarkup(font)+'"':'')+'>'+content+'</font>';
  for(const [field,tag] of [['bold','b'],['italic','i'],['strike','s'],['underline','u']])
    if(st[field])content='<'+tag+'>'+content+'</'+tag+'>';
  return content;
}
function clipboardTD(c,epoch){
  const st=c.style,attrs=[];
  let format=decimalFormat(st),text=c.display,typed;
  const attr=(name,value)=>attrs.push(' '+name+'="'+clipboardMarkup(value)+'"');
  if(c.span){
    if(c.span[0]>1)attr('colspan',c.span[0]);
    if(c.span[1]>1)attr('rowspan',c.span[1]);
  }
  if(c.type===1&&Number.isFinite(c.number)){
    text=renderedValue(text,c.number,st,epoch);
    if(!format&&/^\d{4}-\d\d-\d\d$/.test(text))format='yyyy-mm-dd';
    const n=c.number+(epoch&&clipboardCalendar(format)?excelOffset(true):0);
    typed={1:3,3:n};attr('x:num',n);attr('sdval',n);
    attr('sdnum','1033;0;'+(format||'General'));
  }else if(c.type===4){
    const n=text==='TRUE'?1:0;
    typed={1:4,4:n};attr('x:bool',n);attr('sdval',n);attr('sdnum','1033;0;BOOLEAN');
  }else if(text||c.type===2){
    typed={1:2,2:text};attr('x:str','');
    if(!format&&excelLiteral(text)!==text)format='@';
  }
  const bg=clipboardColor(st.bg);
  if(bg)attr('bgcolor',bg);
  if(['center','left','right','justify'].includes(st.align))attr('align',st.align);
  if(['center','top','bottom'].includes(st.vertical))attr('valign',st.vertical==='center'?'middle':st.vertical);
  if(typed)attr('data-sheets-value',JSON.stringify(typed));
  if(format&&c.type!==4)attr('data-sheets-numberformat',JSON.stringify({1:2,2:format,3:1}));
  return '<td'+attrs.join('')+clipboardAppearance(st,format)+'>'+clipboardLegacyText(clipboardContent(text,c.runs),st)+'</td>';
}
function clipboardTable(clip){
  // A fresh per-copy nonce also identifies menu copies on browsers which
  // strip private MIME types. It has no relationship to the workbook ID.
  let html='<table xmlns:x="urn:schemas-microsoft-com:office:excel" data-khartoum-copy="'+clip.token+'" style="border-collapse:collapse"><colgroup>';
  for(const w of clip.widths)html+='<col width="'+Math.round(w)+'">';
  html+='</colgroup><tbody>';
  for(const row of clip.cells){
    html+='<tr>';
    for(const c of row){
      if(!c.covered)html+=clipboardTD(c,clip.epoch);
      if(html.length>clipboardHTMLLimit)return '';
    }
    html+='</tr>';
  }
  return html+'</tbody></table>';
}
async function writeSystemRange(clip){
  const api=navigator.clipboard;
  if(api?.write&&typeof ClipboardItem!=='undefined'){
    try{
      const html=clipboardTable(clip);
      if(html){
        const bytes={'text/plain':new Blob([clip.text],{type:'text/plain'}),'text/html':new Blob([html],{type:'text/html'})};
        await api.write([new ClipboardItem(bytes)]);
        return;
      }
    }catch{/* Some browsers allow only the plain text clipboard. */}
  }
  try{await api.writeText(clip.text)}
  catch{notice('Copied within Khartoum. Use the keyboard shortcut to copy to another app.')}
}

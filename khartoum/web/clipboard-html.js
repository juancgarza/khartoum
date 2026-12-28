"use strict";
// Treat the clipboard as untrusted data. Never mount or style its nodes,
// evaluate formulas on paste or resolve a URL from it.
function clipboardJSON(value){
  if(!value||value.length>131072)return;
  try{
    const data=JSON.parse(value);
    if(data&&typeof data==='object'&&!Array.isArray(data))return data;
  }catch{/* Broken optional metadata still leaves a readable cell. */}
}
function clipboardCellText(cell,properties,css){
  let text='',meta=cell;
  const runs=[],preserve=/^(pre|break-spaces)/.test(css['white-space']);
  function add(s,style){
    if(!s)return;
    text+=s;
    if(text.length>131072)throw Error('A pasted cell is too long.');
    pushTextRun(runs,text.length,style);
  }
  function visit(node,style,depth){
    if(node.nodeType===3){
      let s=node.data;
      if(!preserve&&/[\r\n\t]/.test(s)){
        if(!s.trim())return;
        s=s.replace(/^\s*[\r\n\t]\s*|\s*[\r\n\t]\s*$/g,'').replace(/\s*[\r\n\t]\s*/g,' ');
      }
      add(s,style);return;
    }
    if(node.nodeType!==1||node.hasAttribute('hidden'))return;
    const tag=node.localName;
    if(['script','style','img','link','meta','iframe','object','svg','math','table','template','noscript','comment','button','input','select','textarea','audio','video'].includes(tag))return;
    if(depth>64)throw Error('The pasted table is too deeply nested.');
    const props=properties(node);
    if(props.display==='none'||props.visibility==='hidden')return;
    if(tag==='br'){add('\n',style);return}
    if(node.hasAttribute('data-sheets-value')&&!cell.hasAttribute('data-sheets-value'))meta=node;
    if(['p','div','li'].includes(tag)&&text&&!text.endsWith('\n'))add('\n',style);
    const next={...style,...clipboardTextStyle(node,props)};
    for(const child of node.childNodes)visit(child,next,depth+1);
  }
  for(const child of cell.childNodes)visit(child,{},1);
  if(text==='\n'||text==='\u00a0'&&!meta.hasAttribute('data-sheets-value'))text='';
  return {text,runs,meta};
}
function clipboardNumber(value){
  if(typeof value==='number')return Number.isFinite(value)?value:null;
  return typeof value==='string'&&/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(value.trim())&&Number.isFinite(+value)?+value:null;
}
function clipboardVisibleNumber(text,st,explicit){
  let value=text.trim();
  if(!value||value.length>100)return null;
  if(/^\d{4}-\d\d?-\d\d?$/.test(value)||/^\d\d?\/\d\d?\/\d{4}$/.test(value)&&clipboardCalendar(st.numFmt)){
    const n=excelDate(value,false);
    if(Number.isFinite(n)){
      if(!st.numFmt)publicNumberFormat('yyyy-mm-dd',st);
      return n;
    }
  }
  const negative=/^\(.*\)$/.test(value);
  if(negative)value=value.slice(1,-1);
  const currency=/^\$/.test(value),percent=value.endsWith('%');
  if(currency)value=value.slice(1);
  if(percent)value=value.slice(0,-1);
  const grouped=/^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(value);
  if(grouped)value=value.replaceAll(',','');
  // Preserve long identifiers and leading zeroes in ordinary web tables.
  if(!explicit&&(/^[-+]?0\d/.test(value)||/^\d{16,}$/.test(value)||negative&&!currency&&!st.numFmt))return null;
  const n=clipboardNumber(value);
  if(n==null)return null;
  if(!st.numFmt){
    const decimals=Math.min(14,value.split('.')[1]?.length||0);
    const places=decimals?'.'+'0'.repeat(decimals):'';
    if(percent||currency||grouped)publicNumberFormat((currency?'"$"':'')+(percent?'0':'#,##0')+places+(percent?'%':''),st);
  }
  return (negative?-n:n)/(percent?100:1);
}
function clipboardReadCell(el,x,y,properties,css){
  const st=clipboardCellStyle(el,css);
  const {text,runs,meta}=clipboardCellText(el,properties,css);
  const get=k=>el.getAttribute(k)??meta.getAttribute(k);
  const sheets=clipboardJSON(get('data-sheets-value')),kind=+sheets?.[1];
  const numberFormat=clipboardJSON(get('data-sheets-numberformat'));
  const sd=get('sdnum')?.replace(/^[^;]*;[^;]*;/,'');
  const format=clipboardFormat(sd)||clipboardFormat(+numberFormat?.[1]===2&&numberFormat[2])||clipboardMsoFormat(css['mso-number-format']);
  if(format)publicNumberFormat(format,st);
  // Calc's sdval is full precision. Some producers round the parallel
  // Sheets JSON to a whole number (including percentages below one).
  const bool=kind===4||get('x:bool')!=null||/^boolean$/i.test(sd);
  const string=kind===2||get('x:str')!=null||st.numFmt==='@'&&kind!==3&&get('x:num')==null;
  if(runs.length===1&&!runs[0].style.script)Object.assign(st,runs[0].style);
  let literal,number=null,rich;
  if(bool){
    const raw=get('x:bool')||get('sdval')||(sheets?.[4]??text);
    literal=/^(true|1)$/i.test(String(raw).trim())?'TRUE':'FALSE';
  }else{
    if(!string){
      number=clipboardNumber(get('sdval'))??clipboardNumber(get('x:num'))??clipboardNumber(kind===3&&sheets?.[3])??
        clipboardVisibleNumber(text,st,kind===3||get('x:num')!=null);
    }
    if(number!=null){
      if(book.date1904&&clipboardCalendar(st.numFmt))number-=excelOffset(true);
      literal=String(number);
    }else if(!string&&/^(true|false)$/i.test(text.trim()))literal=text.trim().toUpperCase();
    else{
      const value=kind===2&&typeof sheets[2]==='string'?sheets[2].replace(/\r\n?/g,'\n'):text;
      if(value.length>32767)throw Error('A pasted cell exceeds 32,767 characters.');
      literal=excelLiteral(value);
      if(value.includes('\n'))st.wrap=true;
      if(text===value&&validTextRuns(text,runs)){
        if((runs.length>1||runs[0]?.style.script)&&runs.some(run=>Object.keys(run.style).length))rich=runs;
      }
    }
  }
  let formula=get('data-sheets-formula')||get('x:fmla');
  if(!formula||!/^=./.test(formula)||formula.length>8192||/[\0-\x08\x0b-\x1f\u202a-\u202e\u2066-\u2069]/.test(formula)||
    bool&&/^=(TRUE|FALSE)\(\)$/i.test(formula))formula=undefined;
  return {x,y,literal,v:literal,number,blank:literal==='',style:st,runs:rich,formula};
}
function clipboardSpan(el,key,max){
  const value=el.getAttribute(key);
  if(!value)return 1;
  if(!/^\d+$/.test(value)||+value<1||+value>max)throw Error('Invalid cell span in the copied table.');
  return +value;
}
function readClipboardTable(html,text=''){
  if(!html||!/<table(?:\s|>)/i.test(html))return;
  if(html.length>clipboardHTMLLimit)throw Error('Paste a smaller table or paste plain text.');
  const template=document.implementation.createHTMLDocument('').createElement('template');
  template.innerHTML=html;
  const root=template.content,tables=root.querySelectorAll('table');
  if(!tables.length)return;
  if(tables.length>1)throw Error('Copy just one table at a time or paste plain text.');
  const table=tables[0],properties=clipboardRulesCSS(root),base=properties(table);
  const cells=[],widths=[],cols=[];
  let width=0,count=0,merges=0;
  function column(el){
    const css=properties(el),span=clipboardSpan(el,'span',maxCols);
    const size=clipboardPixels(css.width)||clipboardPixels(el.getAttribute('width'));
    if(cols.length+span>maxCols)throw Error('Too many columns in the copied table.');
    for(let i=0;i<span;i++){
      cols.push(css);widths.push(size&&Number.isFinite(size)?Math.max(24,Math.min(1200,Math.round(size))):null);
    }
  }
  for(const group of table.children){
    if(group.localName==='colgroup'){
      if(!group.children.length)column(group);
      else for(const col of group.children)if(col.localName==='col')column(col);
    }
  }
  const blank=(x,y,style={},covered=false)=>({x,y,v:'',literal:'',number:null,blank:true,style,covered});
  let y=0;
  for(const row of table.rows){
    const rowStyle=properties(row);
    const line=cells[y]??=[];
    let x=0;
    for(const el of row.cells){
      while(line[x])x++;
      const w=clipboardSpan(el,'colspan',maxCols),h=clipboardSpan(el,'rowspan',maxRows);
      width=Math.max(width,x+w);
      safeArea(0,0,width-1,Math.max(y+h,cells.length)-1);
      const css={...base,...cols[x],...rowStyle,...properties(el)};
      const cell=clipboardReadCell(el,x,y,properties,css);
      if(cell.formula)count++;
      if(w*h>1){
        if(++merges>4096)throw Error('Copy fewer merged cells at a time.');
        cell.span=[w,h];
      }
      if(!widths[x]&&w===1){
        const size=clipboardPixels(css.width)||clipboardPixels(el.getAttribute('width'));
        if(size&&Number.isFinite(size))widths[x]=Math.max(24,Math.min(1200,Math.round(size)));
      }
      for(let j=y;j<y+h;j++){
        const target=cells[j]??=[];
        for(let i=x;i<x+w;i++){
          if(target[i])throw Error('Overlapping cells in the copied table.');
          target[i]=x===i&&y===j?cell:blank(i,j,cell.style,true);
        }
      }
      x+=w;
    }
    if(++y>blockLimit)throw Error('Copy fewer rows at a time.');
  }
  if(!width)return;
  safeArea(0,0,width-1,cells.length-1);
  cells.forEach((row,y)=>{for(let x=0;x<width;x++)row[x]??=blank(x,y)});
  return {external:true,cells,widths,merges,count,text,bounds:[0,0,width-1,cells.length-1],source:{name:'Clipboard'}};
}

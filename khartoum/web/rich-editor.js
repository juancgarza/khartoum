"use strict";
// Use a plain-text editing host. Only validated toolbar commands can add
// formatting, never HTML from the clipboard. Offsets refer to text nodes.
function textEditorRange(host){
  const sel=window.getSelection();
  if(!sel.rangeCount||!host.contains(sel.anchorNode)||!host.contains(sel.focusNode))return;
  const r=sel.getRangeAt(0),prefix=document.createRange();
  prefix.selectNodeContents(host);prefix.setEnd(r.startContainer,r.startOffset);
  const start=prefix.toString().length;
  return [start,start+r.toString().length];
}
function restoreTextEditorRange(host,start,end){
  const r=document.createRange(),sel=window.getSelection();
  const tree=document.createTreeWalker(host,NodeFilter.SHOW_TEXT);
  let offset=0,anchored=false;
  for(let node=tree.nextNode();node;node=tree.nextNode()){
    const last=offset+node.length;
    if(!anchored&&start<=last){r.setStart(node,start-offset);anchored=true}
    if(end<=last){r.setEnd(node,end-offset);break}
    offset=last;
  }
  if(!anchored){r.selectNodeContents(host);r.collapse(false)}
  sel.removeAllRanges();sel.addRange(r);
}
function richEditor(selection,initialPatch){
  const {x,y}=a,s=current(),id=ref(x,y),source=raw(x,y),base=styleAt(x,y);
  requireWritable(s,x,y);requireAction(s,'formatCells');
  const original=model.getCell(book.index,y+1,x+1);
  if((source&&inputText(source).startsWith('='))||original&&original.type!==2||original?.array||s.pictures?.[id]||concealedCell(s,x,y))
    throw Error('Choose a plain text cell or a blank cell.');
  const host=element('div','rich-surface');
  host.contentEditable='plaintext-only';host.spellcheck=false;
  host.setAttribute('role','textbox');host.setAttribute('aria-label','Cell text');
  host.setAttribute('aria-multiline','true');
  let text=original?.text||'',runs=s.runs?.[id]||spliceTextRuns('',text,[]),typing=null;
  let [start,end]=selection||[0,text.length];
  let composing=false,writing=false,priorRange;
  const before=[],after=[],controls=new Map();
  const p=panel('Rich text · '+id,'Apply',()=>{
    if(text.length>32767)throw Error('Use up to 32,767 characters.');
    if(text&& !validTextRuns(text,runs))throw Error('Recheck the character selection.');
    const next=text===original?.text?source:excelLiteral(text);
    if(book.sheets[book.index]!==s||raw(x,y)!==source)throw Error('This cell changed while the editor was open.');
    change(()=>{
      if(source!==next)set(x,y,next);
      setTextRuns(x,y,runs);
    },source===next);
  });
  p.dialog.classList.add('rich-editor');
  const fonts=[...new Set(['',...Array.from($('font').options,o=>o.value),base.font,...runs.map(r=>r.style.font)].filter(v=>v!=null))];
  const font=selectInput('Selection font',fonts.map(f=>[f,f||'Cell font']),'');
  const size=textInput('Selection size','','number');size.min=1;size.max=409;size.step='0.5';
  const color=textInput('Selection color','#ff4258','color');
  const details=element('small','rich-status');
  const bar=group(),values=group(font,size,color);
  function snapshot(){return {text,runs,start,end,typing}}
  function remember(){
    before.push(snapshot());after.length=0;
    if(before.length>80)before.shift();
  }
  function restore(stack,to){
    if(!stack.length)return;
    to.push(snapshot());
    ({text,runs,start,end,typing}=stack.pop());draw();
  }
  const back=button('Undo text edit','Undo2',()=>restore(before,after)),forward=button('Redo text edit','Redo2',()=>restore(after,before));
  function styleHere(){
    const position=start===end&&start?start-1:start;
    return typing||runs.find(r=>r.end>position)?.style||{};
  }
  function reflect(){
    const style={...base,...styleHere()};
    for(const [key,btn] of controls){
      const active=key==='superscript'||key==='subscript'?style.script===key:!!style[key];
      btn.setAttribute('aria-pressed',String(active));btn.classList.toggle('on',active);
    }
    color.value=/^#[a-f0-9]{6}$/i.test(style.color)?style.color:'#ff4258';
    font.value=styleHere().font||'';
    if(document.activeElement!==size)size.value=style.size||13;
    details.textContent=(end>start?(end-start)+' selected':'Insertion point '+(start+1))+' · '+text.length.toLocaleString()+' / 32,767';
    back.disabled=!before.length;forward.disabled=!after.length;
  }
  function draw(){
    writing=true;
    paintTextRuns(host,text,runs,base);
    // Keep the caret on the empty line after a terminal line break. A BR
    // has no textContent and does not add a character to the saved value.
    if(text.endsWith('\n'))host.append(element('br'));
    host.focus({preventScroll:true});
    restoreTextEditorRange(host,start,end);reflect();writing=false;
  }
  function select(){
    if(writing||composing)return;
    const pair=textEditorRange(host);
    if(!pair||pair[1]>text.length)return;
    if(pair[0]===start&&pair[1]===end)return;
    [start,end]=pair;typing=null;reflect();
  }
  function patch(change){
    select();
    if(!runBoundary(text,start)||!runBoundary(text,end))throw Error('Select whole characters.');
    remember();
    if(start===end){
      typing=change?{...styleHere(),...change}:{};
      for(const k in typing)if(typing[k]==null)delete typing[k];
    }
    else runs=patchTextRuns(runs,start,end,change);
    draw();
  }
  function toggle(key){
    select();
    const style={...base,...styleHere()};
    if(key==='superscript'||key==='subscript')patch({script:style.script===key?'baseline':key});
    else patch({[key]:!style[key]});
  }
  function replace(value){
    if(text.length+value.length-(end-start)>32767){p.message.textContent='Use up to 32,767 characters.';draw();return}
    remember();
    const parts=sliceTextRuns(runs,0,start);
    const pos=start+value.length;
    if(value)pushTextRun(parts,pos,styleHere());
    runs=sliceTextRuns(runs,end,text.length,parts,pos);
    text=text.slice(0,start)+value+text.slice(end);
    start=end=pos;draw();p.message.textContent='';
  }
  function acceptInput(){
    if(composing)return;
    const value=host.textContent;
    if(value===text)return;
    const pair=textEditorRange(host);
    const range=priorRange||[start,end];
    priorRange=null;
    if(value.length>32767){draw();p.message.textContent='Use up to 32,767 characters.';return}
    const [l,r]=range,added=value.length-text.length+(r-l);
    if(added>=0&&value.startsWith(text.slice(0,l))&&value.endsWith(text.slice(r))){
      start=l;end=r;replace(value.slice(l,l+added));return;
    }
    remember();runs=spliceTextRuns(text,value,runs,typing);text=value;
    [start,end]=pair||[value.length,value.length];draw();
  }
  host.style.fontFamily=base.font||'var(--mono)';host.style.fontSize=(base.size||13)+'px';
  if(base.bold)host.style.fontWeight='bold';
  if(base.italic)host.style.fontStyle='italic';
  if(base.bg)host.style.background=base.bg;
  if(base.color||base.bg)host.style.color=displayColor(base.color,base.bg);
  for(const [key,label,img] of [['bold','Bold','Bold'],['italic','Italic','Italic'],['underline','Underline','Underline'],
      ['strike','Strikethrough','Strikethrough'],['superscript','Superscript'],['subscript','Subscript']]){
    const btn=button(label,img,()=>toggle(key));
    if(!img)btn.textContent=key==='superscript'?'x²':'x₂';
    bar.append(btn);controls.set(key,btn);
  }
  const clear=action('Clear',()=>patch(null),'');
  clear.title='Remove formatting from the selection';
  bar.append(clear,flexSpace(),back,forward);
  values.append(action('Cell color',()=>patch({color:null}),'outline'));
  font.onchange=()=>attempt(()=>patch({font:font.value||null,family:null,scheme:null,charset:null}));
  size.onchange=()=>{if(size.reportValidity())attempt(()=>patch({size:size.valueAsNumber||null}))};
  color.onchange=()=>attempt(()=>patch({color:color.value}));
  for(const btn of [...bar.querySelectorAll('button'),...values.querySelectorAll('button')]){
    btn.type='button';btn.onmousedown=e=>e.preventDefault();
  }
  host.onbeforeinput=e=>{
    if(composing)return;
    select();priorRange=[start,end];
    if(e.inputType==='insertText'&&e.data!=null&&e.cancelable){e.preventDefault();replace(e.data);return}
    if(['insertParagraph','insertLineBreak'].includes(e.inputType)){e.preventDefault();replace('\n')}
    if(['historyUndo','historyRedo'].includes(e.inputType)){e.preventDefault();(e.inputType==='historyUndo'?back:forward).click()}
  };
  host.oninput=acceptInput;
  host.oncompositionstart=()=>{composing=true;priorRange=[start,end]};
  host.oncompositionend=()=>{composing=false;acceptInput()};
  host.onpaste=e=>{e.preventDefault();select();replace(e.clipboardData.getData('text/plain').replace(/\r\n?/g,'\n'))};
  host.ondrop=e=>e.preventDefault();
  host.onkeydown=e=>{
    if(e.isComposing)return;
    if(e.key==='Enter'){
      e.preventDefault();select();
      if(cmdKey(e))p.form.requestSubmit();else replace('\n');
      return;
    }
    if(!cmdKey(e))return;
    const key=e.key.toLowerCase(),style=({b:'bold',i:'italic',u:'underline'})[key];
    if(style){e.preventDefault();attempt(()=>toggle(style))}
    if(key==='z'||key==='y'){e.preventDefault();(key==='y'||e.shiftKey?forward:back).click()}
  };
  p.content.append(values,bar,host,group(details,flexSpace(),action('Select all',()=>{start=0;end=text.length;typing=null;draw()},'')),
    element('small','','Select text to format it. Enter starts a new line. Ctrl or ⌘ + Enter applies your changes.'));
  document.addEventListener('selectionchange',select);
  p.dialog.addEventListener('close',()=>document.removeEventListener('selectionchange',select),{once:true});
  p.open();draw();
  if(initialPatch)toggle(initialPatch);
}
function formatEditorSelection(e,input){
  if(!cmdKey(e)||e.isComposing||e.altKey||e.shiftKey)return false;
  const key=({b:'bold',i:'italic',u:'underline'})[e.key.toLowerCase()];
  if(!key||input.selectionStart===input.selectionEnd||inputText(input.value).startsWith('='))return false;
  const skip=+input.value.startsWith("'");
  const range=[Math.max(0,input.selectionStart-skip),input.selectionEnd-skip];
  e.preventDefault();e.stopPropagation();
  if(commit())attempt(()=>richEditor(range,key));
  return true;
}

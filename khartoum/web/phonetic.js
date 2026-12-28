"use strict";
// Offsets are half-open UTF-16 positions, shared by SpreadsheetML and
// selectionStart / selectionEnd. A range must never split a surrogate pair.
const guideTypes=[
  ['noConversion','As entered'],['fullwidthKatakana','Katakana · カタカナ'],
  ['Hiragana','Hiragana · ひらがな'],['halfwidthKatakana','Half-width · ｶﾀｶﾅ']
];
function validReading(text,reading){
  if(!text||!guideTypes.some(([type])=>type===reading?.type)||!Array.isArray(reading.runs)||
    !reading.runs.length||reading.runs.length>32767)return false;
  const boundary=i=>Number.isInteger(i)&&i>=0&&i<=text.length&&i<=65534&&
    !(text.charCodeAt(i)>=0xdc00&&text.charCodeAt(i)<=0xdfff);
  let last=0,units=0;
  for(const run of reading.runs){
    if(!run||!boundary(run.start)||!boundary(run.end)||run.start<last||run.end<=run.start||
      typeof run.text!=='string'||!run.text||(units+=run.text.length)>65534)return false;
    last=run.end;
  }
  return true;
}
function validateReadings(s){
  if(s.readings==null)return;
  if(typeof s.readings!=='object'||Array.isArray(s.readings))throw Error('Invalid phonetic guides.');
  for(const [id,reading] of Object.entries(s.readings)){
    const [x,y]=position(id),input=inputText(s.rows[y]?.[x]||'');
    if(x>=maxCols||y>=maxRows||id!==ref(x,y)||input.startsWith('=')||!validReading(input.replace(/^'/,''),reading))
      throw Error('Invalid phonetic guide at '+id+'.');
  }
}
function annotatedText(node,warnings,text=readExcelString(sharedText(node))){
  if(!text||node.childElementCount===1||!child(node,'rPh'))return text;
  const type=attr(child(node,'phoneticPr'),'type')||'fullwidthKatakana';
  const offset=(n,key)=>/^\d+$/.test(attr(n,key))?+attr(n,key):NaN;
  const runs=childrenNamed(node,'rPh').map(n=>({
    start:offset(n,'sb'),end:offset(n,'eb'),text:readExcelString(child(n,'t')?.textContent||'')
  }));
  const reading={type,runs};
  if(validReading(text,reading))return {text,reading};
  warnings.add('invalid phonetic guides');
  return text;
}
function writeReadings(parent,text,reading){
  if(!reading||!validReading(text,reading))return;
  for(const run of reading.runs){
    const r=xmlChild(parent,'rPh',{sb:run.start,eb:run.end});
    const t=xmlChild(r,'t',{},escapeExcelText(run.text));
    if(run.text.trim()!==run.text)t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
  }
  xmlChild(parent,'phoneticPr',{fontId:0,type:reading.type});
}
function setReading(x,y,reading){
  const s=current(),id=ref(x,y);
  if(reading)(s.readings??={})[id]=structuredClone(reading);
  else if(s.readings)delete s.readings[id];
}
function phoneticPanel(){
  const {x,y}=a,id=ref(x,y),cell=model.getCell(book.index,y+1,x+1);
  if(cell?.type!==2||!cell.text||!raw(x,y)||inputText(raw(x,y)).startsWith('='))
    throw Error('Choose a cell containing plain text to add a phonetic guide.');
  const text=cell.text,original=current().readings?.[id];
  const type=selectInput('Script',guideTypes,original?.type||'noConversion');
  const source=textInput('Base text',text,'textarea');
  source.readOnly=true;source.rows=2;
  const runs=structuredClone(original?.runs||[]);
  const guide=textInput('Reading'),list=element('div','guide-list');
  const preview=element('div','guide-preview');
  let start=0,end=text.length;
  const save=()=>{
    const value=guide.value;
    if(!value)return runs.filter(r=>r.start!==start||r.end!==end);
    const next=runs.filter(r=>r.end<=start||r.start>=end);
    next.push({start,end,text:value});
    next.sort((a,b)=>a.start-b.start);
    return next;
  };
  const p=panel('Phonetic guide','Save',()=>{
    const reading={type:type.value,runs:save()};
    if(reading.runs.length&&!validReading(text,reading))throw Error('Choose a valid text span and a shorter reading.');
    change(()=>setReading(x,y,reading.runs.length?reading:null));
  });
  p.dialog.classList.add('guide-editor');
  const show=()=>{
    preview.replaceChildren();
    let pos=0;
    for(const run of save()){
      const ruby=element('ruby','',text.slice(run.start,run.end));
      ruby.append(element('rt','',run.text));
      preview.append(text.slice(pos,run.start),ruby);
      pos=run.end;
    }
    preview.append(text.slice(pos));
  };
  function choose(l,r){
    start=l;end=r;
    guide.value=runs.find(run=>run.start===l&&run.end===r)?.text||'';
    guideLabel.textContent='Reading for “'+text.slice(l,r)+'”';
    show();
  }
  function refresh(){
    list.replaceChildren();
    for(const run of runs){
      const edit=action(text.slice(run.start,run.end)+' · '+run.text,()=>{
        choose(run.start,run.end);guide.focus();guide.select();
      });
      edit.title='Edit reading';list.append(edit);
    }
  }
  function apply(){
    const next=save();
    runs.splice(0,runs.length,...next);
    refresh();
  }
  const guideLabel=element('label','caption'),editor=element('div','field');
  const add=action('Set reading',()=>{apply();source.focus()});
  editor.append(guideLabel,group(guide,add));
  source.onselect=()=>{
    if(source.selectionStart===source.selectionEnd)return;
    apply();
    choose(source.selectionStart,source.selectionEnd);
  };
  guide.oninput=show;
  p.content.append(labelled(id+' · Select the characters to annotate',[source]),editor,list,
    labelled('Preview as entered',[preview]),labelled('Script for =PHONETIC('+id+')',[type]));
  p.footer.prepend(action('Clear all',()=>{runs.length=0;choose(0,text.length);refresh()}));
  // Opening an existing multi-part guide must leave every span untouched.
  choose(runs[0]?.start??0,runs[0]?.end??text.length);
  refresh();
  p.open(guide);
}

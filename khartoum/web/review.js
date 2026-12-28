"use strict";
// Keep the person with the message, including when a range is copied. The
// Excel package collects only the people still used by the exported sheets.
const reviewGuid=/^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i;
function reviewId(){
  const id=newDocumentId().replaceAll('-','').toUpperCase();
  return '{'+[id.slice(0,8),id.slice(8,12),id.slice(12,16),id.slice(16,20),id.slice(20)].join('-')+'}';
}
let reviewName=(()=>{try{return localStorage.getItem('khartoum.reviewer')||'Khartoum'}catch{return 'Khartoum'}})();
function identifyReviewer(name){
  reviewName=name.trim();
  try{localStorage.setItem('khartoum.reviewer',reviewName)}catch{}
}
function commentAuthor(name){
  for(const s of book.sheets)for(const thread of Object.values(s.threads||{}))
    for(const {author} of thread.messages)if(author.providerId==='None'&&author.displayName===name)return author;
  return {id:reviewId(),displayName:name,userId:name,providerId:'None'};
}
function validateReview(book){
  const seen=new Set();
  const bad=()=>{throw Error('Invalid workbook comments or notes.')};
  function person(p){
    if(!p||!reviewGuid.test(p.id)||typeof p.displayName!=='string'||
      ['userId','providerId'].some(k=>p[k]!=null&&typeof p[k]!=='string'))bad();
  }
  function check(id){if(!reviewGuid.test(id)||seen.has(id))bad();seen.add(id)}
  function address(id){
    const [x,y]=position(id);
    if(x>=maxCols||y>=maxRows||ref(x,y)!==id)bad();
  }
  for(const s of book.sheets){
    for(const key of ['threads','notes','noteDetails'])if(s[key]!=null&&(typeof s[key]!=='object'||Array.isArray(s[key])))bad();
    for(const [id,text] of Object.entries(s.notes||{})){address(id);if(typeof text!=='string')bad()}
    for(const [id,m] of Object.entries(s.noteDetails||{})){
      address(id);
      if(!m||typeof s.notes?.[id]!=='string'||typeof m.author!=='string'||m.uid!=null&&!reviewGuid.test(m.uid)||m.runs&&!validTextRuns(s.notes[id],m.runs))bad();
    }
    for(const [id,thread] of Object.entries(s.threads||{})){
      address(id);
      if(s.notes?.[id]!=null||!Array.isArray(thread?.messages)||!thread.messages.length||typeof thread.resolved!=='boolean')bad();
      const parents=new Set();
      for(const m of thread.messages){
        if(!m||typeof m.text!=='string'||m.time!=null&&(typeof m.time!=='string'||!Number.isFinite(Date.parse(m.time))))bad();
        if(parents.size?!parents.has(m.parentId):m.parentId!=null)bad();
        check(m.id);parents.add(m.id);person(m.author);
        if(m.mentions!=null&&!Array.isArray(m.mentions))bad();
        let last=0;
        for(const tag of m.mentions||[]){
          if(!tag||!runBoundary(m.text,tag.start)||tag.start<last||!runBoundary(m.text,tag.end)||tag.end<=tag.start)bad();
          check(tag.id);person(tag.person);last=tag.end;
        }
      }
      if(thread.activity!=null){
        if(!Array.isArray(thread.activity))bad();
        for(const e of thread.activity)if(!e||typeof e.by!=='string'||typeof e.resolved!=='boolean'||!Number.isFinite(Date.parse(e.time)))bad();
      }
    }
  }
}
function copyThread(thread){
  const result=structuredClone(thread),ids=new Map();
  for(const m of result.messages){
    const id=reviewId();ids.set(m.id,id);m.id=id;
    if(m.parentId)m.parentId=ids.get(m.parentId);
    for(const tag of m.mentions||[])tag.id=reviewId();
  }
  return result;
}
function setAnnotations(x,y,item,copy=false){
  const s=current(),key=ref(x,y);
  if(s.threads)delete s.threads[key];
  if(s.noteDetails)delete s.noteDetails[key];
  setNote(x,y,item?.note);
  if(item?.noteDetails){
    const info=structuredClone(item.noteDetails);
    if(copy&&info.uid)info.uid=reviewId();
    (s.noteDetails??={})[key]=info;
  }
  if(item?.thread)(s.threads??={})[key]=copy?copyThread(item.thread):structuredClone(item.thread);
}
function editNoteDetails(x,y,value){
  const s=current(),addr=ref(x,y),details=s.noteDetails?.[addr],old=s.notes?.[addr];
  if(value&&s.threads?.[addr])throw Error('This cell has a comment thread. Reply to the comment or convert it to a note.');
  if(value){
    (s.notes??={})[addr]=String(value);
    const next={author:details?.author||reviewName};if(details?.uid)next.uid=details.uid;
    if(details?.runs)next.runs=spliceTextRuns(old,String(value),details.runs);
    (s.noteDetails??={})[addr]=next;
  }else{
    if(s.notes)delete s.notes[addr];
    if(s.noteDetails)delete s.noteDetails[addr];
  }
}
function reviewSummary(thread){
  const last=thread.messages.at(-1),count=thread.messages.length;
  return (thread.resolved?'Resolved · ':'')+last.author.displayName+' · '+last.text+
    (count>1?'\n'+count+' comments':'')+'\nCtrl or ⌘ + Shift + F2 to open';
}
function markThread(td,x,y,printing){
  const thread=current().threads?.[ref(x,y)];
  if(!thread||printing)return;
  const corner=element('i','thread-marker'+(thread.resolved?' resolved':''));
  corner.setAttribute('aria-hidden','true');
  td.append(corner);
  td.title=reviewSummary(thread);
  td.classList.add('threaded');
}
function setThreadResolved(s,addr,status){
  requireAction(s,'objects');
  change(()=>{
    const thread=s.threads[addr];thread.resolved=status;
    (thread.activity??=[]).push({time:new Date().toISOString(),resolved:status,by:reviewName});
  },true);
}
function convertNote(s,addr){
  requireAction(s,'objects');
  change(()=>{
    const text=s.notes[addr],details=s.noteDetails?.[addr];
    const author=commentAuthor(details?.author||reviewName);
    (s.threads??={})[addr]={resolved:false,messages:[{id:reviewId(),author,text}]};
    delete s.notes[addr];if(s.noteDetails)delete s.noteDetails[addr];
  },true);
}
function flattenThread(thread){
  return thread.messages.map(m=>m.author.displayName+'\n'+m.text).join('\n\n');
}
function convertThread(s,addr){
  requireAction(s,'objects');
  change(()=>{
    const thread=s.threads[addr];
    (s.notes??={})[addr]=flattenThread(thread);
    (s.noteDetails??={})[addr]={author:thread.messages[0].author.displayName};
    delete s.threads[addr];
  },true);
}

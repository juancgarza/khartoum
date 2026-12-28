"use strict";
const nsComments='http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const nsCommentRel='http://schemas.microsoft.com/office/2017/10/relationships/';
const nsReviewId='http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
function reviewPart(files,rels,kind){
  for(const {type,target,external} of rels.values())
    if(!external&&type===kind)return xmlPart(files,target,false);
}
function readExcelPeople(files,rels,warnings){
  const people=new Map();
  for(const el of descendants(reviewPart(files,rels,'person'),'person')){
    const id=attr(el,'id').toUpperCase();
    if(!reviewGuid.test(id)){warnings.add('invalid comment author IDs');continue}
    const person={id,displayName:readExcelString(attr(el,'displayName'))};
    for(const key of ['providerId','userId'])if(el.hasAttribute(key))person[key]=readExcelString(attr(el,key));
    people.set(id,person);
  }
  return {people,ids:new Set()};
}
function readExcelComments(files,rels,s,theme,state,warnings){
  const {people,ids}=state,roots=new Map(),replies=[];
  const at=el=>{
    const id=attr(el,'ref').replaceAll('$','').toUpperCase();
    try{const [x,y]=position(id);if(x<maxCols&&y<maxRows)return id}catch{}
    warnings.add('invalid annotation addresses');
  };
  function message(el){
    const id=attr(el,'id').toUpperCase(),author=people.get(attr(el,'personId').toUpperCase());
    if(!reviewGuid.test(id)||ids.has(id)||!author){
      warnings.add('incomplete comment records');return;
    }
    ids.add(id);
    const m={id,author,text:readExcelString(child(el,'text')?.textContent||'')};
    const stamp=attr(el,'dT');
    if(stamp&&Number.isFinite(Date.parse(stamp)))m.time=stamp;
    if(attr(el,'parentId'))m.parentId=attr(el,'parentId').toUpperCase();
    for(const tag of childrenNamed(child(el,'mentions'),'mention')){
      const key=attr(tag,'mentionId').toUpperCase(),person=people.get(attr(tag,'mentionpersonId').toUpperCase());
      const start=+attr(tag,'startIndex'),end=start+Number(attr(tag,'length'));
      if(person&&reviewGuid.test(key)&&!ids.has(key)&&start>=0&&end>start&&runBoundary(m.text,start)&&
          runBoundary(m.text,end)&&start>=(m.mentions?.at(-1).end||0)){
        (m.mentions??=[]).push({id:key,person,start,end});ids.add(key);
      }else warnings.add('invalid comment mentions');
    }
    return m;
  }
  const threaded=reviewPart(files,rels,'threadedComment');
  for(const el of descendants(threaded,'threadedComment')){
    const m=message(el);if(!m)continue;
    if(m.parentId){replies.push(m);continue}
    const addr=at(el);if(!addr)continue;
    if(s.threads?.[addr]){warnings.add('duplicate comment anchors');continue}
    const thread={messages:[m],resolved:flag(el,'done')};
    (s.threads??={})[addr]=thread;roots.set(m.id,thread);
  }
  // Excel normally points replies at the root. Resolve nested replies too,
  // even when the XML lists a child before its parent.
  const children=new Map();
  for(const m of replies){
    if(!children.has(m.parentId))children.set(m.parentId,[]);
    children.get(m.parentId).push(m);
  }
  let left=replies.length;
  for(const [root,thread] of roots){
    for(const parent of thread.messages)for(const m of children.get(parent.id)||[]){
      thread.messages.push(m);left--;
    }
  }
  if(left)warnings.add('orphaned comment replies');
  const comments=reviewPart(files,rels,'comments');
  const authors=descendants(comments,'author').map(e=>readExcelString(e.textContent||''));
  for(const el of descendants(comments,'comment')){
    const addr=at(el);if(!addr)continue;
    const author=authors[+attr(el,'authorId')]??'Khartoum';
    // A compatibility placeholder for older readers is not a second note.
    if(s.threads?.[addr])continue;
    const data=richString(child(el,'text'),warnings,theme);
    const text=typeof data==='string'?data:data.text;
    if(!text)continue;
    (s.notes??={})[addr]=text;
    const detail={author};
    if(data.runs)detail.runs=data.runs;
    const uid=el.getAttributeNS(nsReviewId,'uid');
    if(uid&&reviewGuid.test(uid))detail.uid=uid;
    (s.noteDetails??={})[addr]=detail;
  }
}
function writeReviewPart(ctx,path,relType,content,doc,relative){
  const root=ctx.rels.documentElement;
  xmlChild(root,'Relationship',{Id:'kh'+(root.childElementCount+1),Type:nsCommentRel+relType,Target:relative});
  xmlChild(ctx.types.documentElement,'Override',{PartName:'/'+path,ContentType:'application/vnd.ms-excel.'+content+'+xml'});
  savePart(ctx.files,path,doc);
}
function writeExcelPeople(ctx){
  if(!ctx.people.size)return;
  const xml=newDocument('personList',nsComments);
  for(const {id,displayName,userId,providerId} of ctx.people.values()){
    const person={id,displayName:escapeExcelText(displayName)};
    if(userId!=null)person.userId=escapeExcelText(userId);
    if(providerId!=null)person.providerId=escapeExcelText(providerId);
    xmlChild(xml.documentElement,'person',person);
  }
  writeReviewPart(ctx,'xl/persons/person.xml','person','person',xml,'persons/person.xml');
}
function legacyComments(ctx){
  const {s,i,people}=ctx;
  const list=Object.entries(s.notes||{}).map(([addr,text])=>({addr,text,author:'Khartoum',...s.noteDetails?.[addr]}));
  if(!s.threads||!Object.keys(s.threads).length)return list;
  const doc=newDocument('ThreadedComments',nsComments);
  const path='xl/threadedComments/threadedComment'+(i+1)+'.xml';
  for(const [addr,thread] of Object.entries(s.threads)){
    for(const m of thread.messages){
      people.set(m.author.id,m.author);
      const node=xmlChild(doc.documentElement,'threadedComment',{ref:addr,id:m.id,personId:m.author.id,
        dT:m.time,parentId:m.parentId,done:!m.parentId&&thread.resolved?1:null});
      xmlChild(node,'text',{},escapeExcelText(m.text));
      if(m.mentions?.length){
        const mentions=xmlChild(node,'mentions');
        for(const tag of m.mentions){
          people.set(tag.person.id,tag.person);
          xmlChild(mentions,'mention',{mentionpersonId:tag.person.id,mentionId:tag.id,startIndex:tag.start,length:tag.end-tag.start});
        }
      }
    }
    const uid=thread.messages[0].id;
    let text='[Threaded comment]\n\n'+flattenThread(thread);
    if(text.length>32767)text=text.slice(0,runBoundary(text,32766)?32766:32765)+'…';
    list.push({addr,uid,author:'tc='+uid,text});
  }
  writeReviewPart(ctx,path,'threadedComment','threadedcomments',doc,'../'+path.slice(3));
  return list;
}

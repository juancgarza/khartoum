"use strict";
function moveMentions(old,text,tags){
  let l=0;
  while(l<old.length&&old[l]===text[l])l++;
  let r=old.length,end=text.length;
  while(r>l&&end>l&&old[r-1]===text[end-1]){r--;end--}
  return tags.flatMap(tag=>{
    if(tag.end<=l)return [tag];
    if(tag.start<r)return [];
    const shift=end-r;
    return [{...tag,start:tag.start+shift,end:tag.end+shift}];
  });
}
function reviewMessage(m){
  const body=element('p','review-text');
  let start=0;
  for(const tag of m.mentions||[]){
    const mark=element('mark','',m.text.slice(tag.start,tag.end));
    mark.title=tag.person.displayName;
    body.append(m.text.slice(start,tag.start),mark);
    start=tag.end;
  }
  body.append(m.text.slice(start));return body;
}
function commentEditor(id=auditId(),messageId){
  const {x,y,s,addr}=auditPoint(id),thread=s.threads?.[addr];
  if(s.notes?.[addr]!=null){reviewWindow(id);return}
  if(thread?.resolved){reviewWindow(id);return}
  requireAction(s,'objects');
  const original=thread?.messages.find(m=>m.id===messageId);
  const name=textInput('Display name',original?.author.displayName||reviewName);
  name.disabled=!!original;name.maxLength=255;
  const label=original?'Edit comment':thread?'Reply':'New comment';
  const field=textInput('Comment text',original?.text||'','textarea');
  field.rows=5;field.maxLength=32767;field.placeholder=thread?'Add to the conversation…':'Write a comment…';
  let previous=field.value,tags=structuredClone(original?.mentions||[]);
  function refresh(){
    tags=moveMentions(previous,field.value,tags);previous=field.value;
    preview.hidden=!tags.length;
    preview.replaceChildren(reviewMessage({text:previous,mentions:tags}));
  }
  const preview=element('div','comment-mentions');
  const p=panel(label+' · '+s.name+'!'+addr,original?'Save changes':thread?'Add reply':'Add comment',()=>{
    const authorName=name.value.trim(),text=field.value;
    if(!authorName||!text.trim())throw Error('Enter a name and a comment.');
    if(text.length>32767)throw Error('Use up to 32,767 characters.');
    if(!book.sheets.includes(s)||s.threads?.[addr]!==thread)throw Error('This thread changed. Open the latest version.');
    refresh();
    change(()=>{
      if(original){
        original.text=text;
        if(tags.length)original.mentions=tags;else delete original.mentions;
      }else{
        const m={text,author:commentAuthor(authorName),id:reviewId(),time:new Date().toISOString()};
        if(tags.length)m.mentions=tags;
        if(thread){m.parentId=thread.messages[0].id;thread.messages.push(m)}
        else (s.threads??={})[addr]={resolved:false,messages:[m]};
      }
    },true);
    if(!original)identifyReviewer(authorName);
    reviewWindow(id);
  });
  p.dialog.classList.add('comment-editor');
  if(thread&&!original){
    const last=thread.messages.at(-1);
    const context=element('div','comment-parent');
    context.append(element('strong','',last.author.displayName),reviewMessage(last));p.content.append(context);
  }
  const mentionName=textInput('Person to mention'),email=textInput('Contact email','','email');
  mentionName.maxLength=255;email.maxLength=320;
  const add=action('Insert mention',()=>{
    const displayName=mentionName.value.trim(),userId=email.value.trim();
    if(!displayName||!userId||!email.checkValidity()){p.message.textContent='Enter a display name and email for the workbook.';return}
    const label='@'+displayName,at=field.selectionStart;
    const person={displayName,userId,providerId:'PeoplePicker',id:reviewId()};
    field.setRangeText(label+' ',at,field.selectionEnd,'end');refresh();
    tags.push({start:at,end:at+label.length,id:reviewId(),person});tags.sort((a,b)=>a.start-b.start);
    refresh();contact.hidden=true;mentionName.value=email.value=p.message.textContent='';field.focus();
  },'outline');
  const contact=element('div','mention-entry');contact.hidden=true;
  contact.append(group(labelled('Person to mention',[mentionName]),labelled('Contact email',[email])),add);
  const mention=action('@ Mention',()=>{contact.hidden=!contact.hidden;if(!contact.hidden)mentionName.focus()},'outline');
  field.oninput=refresh;
  field.onkeydown=e=>{if(cmdKey(e)&&e.key==='Enter'&&!e.isComposing){e.preventDefault();p.form.requestSubmit()}};
  p.content.append(labelled('Display name',[name]),labelled('Comment',[field]),preview,contact,
    element('small','','Names, comments and mentions are saved in this workbook. No notifications are sent.'));
  p.footer.prepend(mention);
  refresh();p.open(field);
}
function removeComment(s,addr,index){
  requireAction(s,'objects');
  change(()=>{
    const thread=s.threads[addr];
    if(!index){delete s.threads[addr];return}
    const [removed]=thread.messages.splice(index,1);
    for(const m of thread.messages)if(m.parentId===removed.id)m.parentId=thread.messages[0].id;
  },true);
  notice((index?'Reply':'Thread')+' removed · Undo to restore');
}
function setReviewName(){
  ask('Display name',reviewName,value=>{
    if(!value.trim()||value.trim().length>255)throw Error('Enter a name of 1–255 characters.');
    identifyReviewer(value);
    notice('New comments will use '+reviewName);
  },'Saved on this device for new notes, comments and replies.');
}

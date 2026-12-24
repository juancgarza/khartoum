"use strict";
async function getObjectTags(host,bucket,key="",version){
  try{
    const doc=await s3Call(host,"GET",objectPath(bucket,key),{tagging:"",versionId:version});
    return s3Rows(doc,"Tag").map(node=>[s3Text(node,"Key"),s3Text(node,"Value")]);
  }catch(e){if(!key&&e.s3Code==="NoSuchTagSet")return [];throw e}
}
function tagsXML(entries){
  const doc=document.implementation.createDocument("http://s3.amazonaws.com/doc/2006-03-01/","Tagging");
  function add(parent,name,value){
    const node=doc.createElementNS(doc.documentElement.namespaceURI,name);
    if(value!=null)node.textContent=value;
    parent.append(node);
    return node;
  }
  const set=add(doc.documentElement,"TagSet");
  for(const [key,value] of entries){
    const tag=add(set,"Tag");add(tag,"Key",key);add(tag,"Value",value);
  }
  return new XMLSerializer().serializeToString(doc);
}
async function editObjectTags(host,bucket,key,version,done){
  const entries=await getObjectTags(host,bucket,key,version);
  if(!host.active())return;
  const limit=key?10:50,ui=studioDialog(key?"Object tags":"Bucket tags");
  const fields=element("div","tag-fields");
  const create=action("Add tag",()=>row("","").focus(),"","CirclePlus");
  const label=bucket+(key?"/"+key:"")+(version?" · version "+version:"");
  ui.content.append(element("p","",label),fields,group(create,flexSpace(),element("p","","Up to "+limit+" tags")));
  function row(name,value){
    const k=textInput("Tag name",name),v=textInput("Tag value",value);
    const remove=button("Remove tag","Trash2",()=>{line.remove();create.disabled=false});
    remove.type="button";
    const line=group(k,v,remove);
    fields.append(line);
    create.disabled=fields.children.length>=limit;
    return k;
  }
  for(const entry of entries)row(...entry);
  if(!entries.length)row("","");
  ui.open("Save tags",async()=>{
    const source=Array.from(fields.children,line=>[line.children[0].value,line.children[1].value]).filter(([k,v])=>k||v);
    if(source.some(([k])=>!k))throw Error("Enter a name for every tag.");
    if(new Set(source.map(pair=>pair[0])).size<source.length)throw Error("Tag names must be unique.");
    if(!source.length&&!entries.length)return;
    const path=objectPath(bucket,key),query={tagging:"",versionId:version};
    if(source.length)await s3Call(host,"PUT",path,query,tagsXML(source),{"Content-Type":"application/xml"});
    else await s3Call(host,"DELETE",path,query);
    await done(source.length);
  },fields.querySelector("input"));
}

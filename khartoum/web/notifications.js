"use strict";
const streamArn="arn:aws:sqs:local:000000000000:";
function newBucketStream(bucket){return bucket.replaceAll(".","-")}
async function initializeStream(host,bucket){
  const tree=asXml('<NotificationConfiguration xmlns="http://s3.amazonaws.com/doc/2006-03-01/"/>');
  const rule=xmlChild(tree.documentElement,"QueueConfiguration");
  xmlChild(rule,"Id",{},"khartoum");
  xmlChild(rule,"Queue",{},streamArn+newBucketStream(bucket));
  xmlChild(rule,"Event",{},"s3:ObjectCreated:*");
  xmlChild(rule,"Event",{},"s3:ObjectRemoved:*");
  await s3Call(host,"PUT",objectPath(bucket),{notification:""},new XMLSerializer().serializeToString(tree),{"Content-Type":"application/xml"});
}
async function notificationSettings(host,bucket){
  const path=objectPath(bucket),query={notification:""};
  const doc=await s3Call(host,"GET",path,query);
  if(!host.active())return;
  const root=doc.documentElement;
  const rules=s3Rows(doc,"QueueConfiguration");
  const rule=rules.find(r=>s3Text(r,"Id")==="khartoum");
  const current=rule?s3Text(rule,"Queue").slice(streamArn.length):newBucketStream(bucket);
  const events=rule?s3Rows(rule,"Event").map(el=>el.textContent):["s3:ObjectCreated:*","s3:ObjectRemoved:*"];
  const filters=rule?s3Rows(rule,"FilterRule"):[];
  function filter(name){
    const entry=filters.find(el=>s3Text(el,"Name")===name);
    return entry?decodeURIComponent(s3Text(entry,"Value").replaceAll("+"," ")):"";
  }
  const ui=studioDialog("Stream bucket events");
  const queue=textInput("Stream name",current),prefix=textInput("Key starts with",filter("prefix")),suffix=textInput("Key ends with",filter("suffix"));
  const preview=element("code","parameter-code");
  const draw=()=>{preview.textContent="Redis  /  s3:"+queue.value};
  queue.oninput=draw;draw();
  const choices=[["ObjectCreated","Uploads and copies"],["ObjectRemoved","Deletes and delete markers"],["ObjectTagging","Object tag changes"]]
    .map(([kind,label])=>({...checkBox(label,events.some(e=>e.startsWith("s3:"+kind+":"))),event:"s3:"+kind+":*"}));
  ui.content.append(element("p","",bucket+" · Each matching change writes one event to a local Redis stream. Existing objects are skipped."),
    labelled("Stream name",[queue]),preview,group(labelled("Prefix",[prefix]),labelled("Suffix",[suffix])),...choices.map(c=>c.row));
  if(rules.length>Number(!!rule))ui.content.append(element("p","","Other notification rules on this bucket will stay in place."));
  if(rule&&events.some(e=>!e.endsWith(":*")))ui.content.append(element("p","","Saving replaces the event filters of the khartoum rule with the groups above."));
  if(rule){
    const stop=checkBox("Stop this feed and keep the existing stream");
    ui.content.append(stop.row);
    stop.el.onchange=()=>{
      for(const input of [queue,prefix,suffix,...choices.map(c=>c.el)])input.disabled=stop.el.checked;
      ui.ok.textContent=stop.el.checked?"Stop feed":"Save feed";
    };
  }
  function child(parent,tag,value){
    const node=doc.createElementNS(root.namespaceURI,tag);
    if(value!==undefined)node.textContent=value;
    parent.append(node);return node;
  }
  ui.open(rule?"Save feed":"Start feed",async()=>{
    const enabled=!queue.disabled;
    if(enabled){
      if(!/^[A-Za-z0-9_.-]{1,80}$/.test(queue.value))throw Error("Use up to 80 letters, digits, dots, underscores or hyphens.");
      if(!choices.some(c=>c.el.checked))throw Error("Pick at least one event group.");
    }
    // Build a fresh tree for each submission so failed requests are retryable.
    const tree=root.cloneNode(true);
    for(const config of s3Rows(tree,"QueueConfiguration"))if(s3Text(config,"Id")==="khartoum")config.remove();
    if(enabled){
      const dest=child(tree,"QueueConfiguration");
      child(dest,"Id","khartoum");
      child(dest,"Queue",streamArn+queue.value);
      for(const c of choices)if(c.el.checked)child(dest,"Event",c.event);
      if(prefix.value||suffix.value){
        const key=child(child(dest,"Filter"),"S3Key");
        for(const [name,input] of [["prefix",prefix],["suffix",suffix]])if(input.value){
          const pair=child(key,"FilterRule");
          child(pair,"Name",name);child(pair,"Value",awsEncode(input.value));
        }
      }
    }
    await s3Call(host,"PUT",path,query,new XMLSerializer().serializeToString(tree),{"Content-Type":"application/xml"});
    host.report(enabled?"Streaming new events to s3:"+queue.value+" · Inspect the feed in Redis":"Stopped the feed for "+bucket);
  },queue);
}

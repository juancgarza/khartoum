"use strict";
// The same RESP2 bytes travel over the loopback socket and the browser API.
// Decode bulk values separately so a NUL byte or invalid UTF-8 is lossless.
function parseReply(data){
  let at=0;
  const decoder=new TextDecoder();
  function line(){
    const i=data.indexOf(13,at);
    if(i<0||data[i+1]!==10)throw Error("Invalid Redis response.");
    const s=decoder.decode(data.subarray(at,i));at=i+2;return s;
  }
  function next(){
    const kind=String.fromCharCode(data[at++]),head=line();
    if(kind==="-")throw Error(head);
    if(kind==="+")return head;
    if(kind===":")return Number.isSafeInteger(+head)?+head:head;
    if(head==="-1")return null;
    if(kind==="*")return Array.from({length:+head},next);
    if(kind==="$"){
      const bytes=data.slice(at,at+Number(head));
      at+=bytes.length+2;return bytes;
    }
    throw Error("Unsupported Redis response.");
  }
  return next();
}
function keyDisplay(value){
  if(value==null)return "(nil)";
  if(Array.isArray(value))return value.map((v,i)=>(i+1)+") "+keyDisplay(v)).join("\n")||"(empty array)";
  if(value instanceof Uint8Array){
    try{
      const s=new TextDecoder("utf-8",{fatal:true}).decode(value);
      return s.includes("\0")?"base64:"+toBase64(value):s;
    }catch{return "base64:"+toBase64(value)}
  }
  return String(value);
}
function redisArgs(line){
  const args=[],pattern=/\s*(?:"((?:[^"\\]|\\.)*)"|'((?:[^'\\]|\\.)*)'|([^\s"']+))/gy;
  const text=line.trim();
  while(pattern.lastIndex<text.length){
    const hit=pattern.exec(text);
    if(!hit)throw Error("Check the quotes in this command.");
    if(hit[1]!=null)args.push(JSON.parse('"'+hit[1]+'"'));
    else if(hit[2]!=null)args.push(hit[2].replace(/\\(['\\])/g,"$1"));
    else args.push(hit[3])
  }
  if(!args.length)throw Error("Enter a Redis command.");
  return args;
}
function redisStudio(host){
  const {rail,area}=host.layout(),list=element("div","studio-rail-list");
  const filter=textInput("Filter keys"),detail=element("div","key-detail");
  const add=action("New key",()=>editKey(),"outline","Plus");
  const terminal=element("div","key-terminal"),log=element("pre","key-log"),form=element("form","row");
  const command=textInput("Redis command","");
  command.spellcheck=false;
  command.placeholder='Try HSET horse:1 name "Khartoum" age 4';
  const run=element("button","primary","Run");form.append(iconSpan("Terminal"),command,run);
  const memory=host.session.redis;
  command.value=memory.draft;
  command.oninput=()=>{memory.draft=command.value};
  log.setAttribute("role","log");log.textContent=memory.log||"Vault  /  RESP2     Type a single command and press Enter.";
  terminal.append(log,form);area.append(detail,terminal);
  const refresh=button("Refresh keys","RefreshCw",()=>host.run(()=>reload()));
  const railTop=group(element("h2","studio-label","Keys"),flexSpace(),refresh);
  const actions=element("div","studio-rail-actions");actions.append(add,action("Query keys in SQL",()=>host.go("sql",{source:"catalog",table:"kv"}),"","Database"));
  rail.append(railTop,filter,list,actions);
  const redis=async(...args)=>parseReply(await vaultAPI("redis",{args},host.signal));
  const history=memory.lines;
  let rows=[],active=memory.key,index=history.length,generation=0;
  log.scrollTop=log.scrollHeight;
  function draw(){
    list.replaceChildren();
    const filtered=rows.filter(([key])=>key.toLowerCase().includes(filter.value.toLowerCase()));
    for(const [key,type] of filtered.slice(0,250)){
      const img={string:"KeyRound",list:"ListOrdered",hash:"Braces",set:"Layers3",zset:"ChartColumn",stream:"Radio"}[type]||"KeyRound";
      list.append(studioItem(key,img,type,key===active,()=>host.run(()=>inspect(key))));
    }
    if(!filtered.length)list.append(element("p","studio-hint",rows.length?"No matching keys":"No keys yet"));
    if(filtered.length>250)list.append(element("p","studio-hint","Showing the first 250 matches. Refine your filter."));
  }
  filter.oninput=draw;
  async function reload(key=active){
    const data=await vaultAPI("catalog",{sql:"SELECT key,kind,expires_ms FROM kv ORDER BY key",limit:50000},host.signal);
    if(!host.active())return;
    rows=data.rows;active=rows.some(([k])=>k===key)?key:rows[0]?.[0]||"";
    draw();
    host.report([rows.length+" keys",rows.filter(r=>r[2]).length+" expiring",data.truncated?"Limited to 50,000 keys":"Shared with Redis and HTTP"].join("   ·   "));
    if(active)return inspect(active);
    detail.replaceChildren(studioEmpty("Create a Redis key","Use the command line below for counters, lists, sets, hashes, sorted sets and streams.",
      action("Create key",()=>editKey(),"primary","KeyRound")));
  }
  function editKey(previous="",bytes){
    const existing=!!previous,ui=studioDialog(existing?"Edit value":"New string key");
    const key=textInput("Key",previous),value=textInput("Value",bytes?keyDisplay(bytes):"","textarea");
    key.disabled=existing;
    const ttl=textInput("Seconds","", "number");ttl.placeholder=existing?"Keep current expiry":"No expiry";ttl.min=1;
    const asBytes=checkBox("Base64 binary value",false);
    if(bytes&&value.value.startsWith("base64:")){asBytes.el.checked=true;value.value=toBase64(bytes)}
    ui.content.append(group(labelled("Key",[key]),labelled("Expires in seconds",[ttl])),
      labelled("Value",[value]),asBytes.row);
    ui.open(existing?"Save value":"Create key",async()=>{
      if(!key.value)throw Error("Enter a key.");
      const expiry=ttl.value?["EX",ttl.value]:existing?["KEEPTTL"]:[];
      const data=asBytes.el.checked?{base64:value.value.trim()}:value.value;
      const reply=await redis("SET",key.value,data,existing?"XX":"NX",...expiry);
      if(reply==null)throw Error(existing?"This key expired or was removed.":"This key already exists.");
      filter.value="";await reload(key.value);
    },existing?value:key)
  }
  async function inspect(key){
    const id=++generation;
    active=key;draw();
    const entry=rows.find(([k])=>k===key);
    if(!entry)return;
    const [,kind,expires]=entry;
    const commands={stream:["XREVRANGE",key,"+","-","COUNT","500"],string:["GET",key],list:["LRANGE",key,"0","499"],hash:["HGETALL",key],set:["SMEMBERS",key],zset:["ZRANGE",key,"0","499","WITHSCORES"]};
    const val=await redis(...commands[kind]);
    if(!host.active()||id!==generation)return;
    memory.key=key;
    const del=button("Delete key","Trash2",()=>studioConfirm("Delete key?",key+" and its values will be permanently removed.","Delete",async()=>{await redis("DEL",key);await reload("")},true));
    const top=studioTitle(key,del);
    top.classList.add("studio-object-top");
    const expiresMsg=expires?dateTime(Number(expires)):"Never";
    const summary=group(studioStat("Type",kind),studioStat("Expires",expiresMsg),flexSpace());
    const changeTTL=button("Change expiration","Clock3",()=>{
      const ui=studioDialog("Change expiration"),seconds=textInput("Seconds","","number");
      seconds.min=1;ui.content.append(labelled("Seconds from now",[seconds]),element("p","","Leave empty to make the key persistent."));
      ui.open("Save",async()=>{if(seconds.value)await redis("EXPIRE",key,seconds.value);else await redis("PERSIST",key);await reload()},seconds)
    });
    summary.append(changeTTL);
    detail.replaceChildren(top,summary);
    if(kind==="stream"){
      const groups=action("Consumer groups",()=>streamGroups(host,key,redis),"outline manage-workers","ListChecks");
      summary.insertBefore(groups,changeTTL);
      renderStream(host,detail,key,val);return
    }
    if(kind==="string"){
      if(val==null){detail.append(studioEmpty("Key expired","Refresh the key list."));return}
      const text=keyDisplay(val),box=element("pre","object-preview",text.slice(0,65536)+(text.length>65536?"\n…":""));
      detail.append(box);
      const controls=group(action("Edit value",()=>editKey(key,val),"outline","Pencil"),button("Download value","Download",()=>download(fileLabel(key),val,"application/octet-stream")),flexSpace(),element("small","",readableSize(val.length)));
      if(/^-?(?:0|[1-9]\d*)$/.test(text))controls.insertBefore(action("Increment",()=>host.run(async()=>{await redis("INCR",key);await reload()}),"outline","Plus"),controls.children[1]);
      detail.append(controls);
    }else{
      const pairs=kind==="hash"||kind==="zset";
      const result={columns:kind==="hash"?["Field","Value"]:kind==="zset"?["Member","Score"]:["Index","Value"],rows:[]};
      for(let i=0;i<val.length;i+=pairs?2:1){
        result.rows.push(pairs?[keyDisplay(val[i]),keyDisplay(val[i+1])]:[i,keyDisplay(val[i])])
      }
      detail.append(resultTable(result));
      const extra=group(action("Add values to sheet",()=>{addQuerySheet(result,null,key);host.close()},"outline","Sheet"));
      if((kind==="list"||kind==="zset")&&result.rows.length===500)extra.append(element("small","","First 500 entries"));
      detail.append(extra);
    }
  }
  function append(text){memory.log=log.textContent=(log.textContent+"\n"+text).slice(-12000);log.scrollTop=log.scrollHeight}
  form.onsubmit=async e=>{
    e.preventDefault();const line=command.value.trim();if(!line||run.disabled)return;
    if(history.length>=60)history.shift();history.push(line);index=history.length;memory.draft="";run.disabled=true;command.value="";
    append("› "+line);
    try{
      const args=redisArgs(line);const reply=await redis(...args);
      const op=args[0].toUpperCase(),first=op==="XREADGROUP"?4:1;
      const i=args.findIndex((a,i)=>i>=first&&a.toUpperCase()==="STREAMS");
      const key=args[op==="XGROUP"||op==="XINFO"?2:(op==="XREAD"||op==="XREADGROUP")&&i>=0?i+1:1];
      append(keyDisplay(reply).slice(0,6000));await reload(key||active);
    }catch(e){append("Error · "+e.message)}
    finally{run.disabled=false;command.focus()}
  };
  command.onkeydown=e=>{
    if(e.key==="ArrowUp"||e.key==="ArrowDown"){
      e.preventDefault();index=Math.min(history.length,Math.max(0,index+(e.key==="ArrowUp"?-1:1)));
      memory.draft=command.value=history[index]||"";
    }
  };
  return reload();
}

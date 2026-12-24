"use strict";

// Stream entries and deliveries have different lifetimes. Inspect entries
// with XRANGE so opening the dialog never changes a consumer's idle time.
function streamGroupRecords(data){
  return data.map(row=>{
    const pairs=[];
    for(let i=0;i<row.length;i+=2)pairs.push([keyDisplay(row[i]),keyDisplay(row[i+1])]);
    return Object.fromEntries(pairs);
  });
}
function streamGroups(host,key,redis){
  const meta=async(...args)=>streamGroupRecords(await redis("XINFO",...args));
  const sqlFrom="\nFROM stream_work AS w";
  // S3 notifications store the unencoded object name as the third field.
  // Inspect that one field without loading potentially large event bodies.
  const s3=key.startsWith("s3:");
  const join=s3?"\nLEFT JOIN stream_entries AS e ON e.key = w.key AND e.sort_id = w.sort_id"+
    "\nLEFT JOIN stream_fields AS f ON f.entry = e.id AND f.ordinal = 2 AND f.field = x'6B6579'":"";
  const keyField=s3?", CASE WHEN length(f.value) <= 1024 THEN CAST(f.value AS TEXT) END AS object_key":"";
  const from=sqlFrom+join+"\nWHERE w.key = ";
  const client={
    active:host.active,
    groups:()=>meta("GROUPS",key),
    consumers:name=>meta("CONSUMERS",key,name),
    create:(name,start)=>redis("XGROUP","CREATE",key,name,start),
    async deliveries(name,owner,before,limit){
      const params=[key,name];
      let sql="SELECT w.entry_id,owner,delivered_ms,deliveries,missing,w.sort_id"+keyField+from+"? AND group_name = ?";
      if(owner){sql+=" AND owner = ?";params.push(owner)}
      if(before){sql+=" AND w.sort_id < ?";params.push(before)}
      const response=await vaultAPI("catalog",{sql:sql+" ORDER BY w.sort_id DESC",params,limit},host.signal);
      return response.rows;
    },
    query(name,owner){
      const literal=s=>"'"+s.replaceAll("'","''")+"'";
      const sql="SELECT w.entry_id, owner, deliveries, delivered_ms, missing"+keyField+from+
        literal(key)+" AND group_name = "+literal(name)+(owner?"\n  AND owner = "+literal(owner):"")+
        "\nORDER BY w.sort_id DESC LIMIT 500";
      host.go("sql",{source:"catalog",saved:{name:"Pending · "+name.slice(0,36),source:"catalog",sql}});
    },
    async read({name,owner,size}){
      const data=await redis("XREADGROUP","GROUP",name,owner,"COUNT",size,"STREAMS",key,">");
      return (data?.[0]?.[1]||[]).map(([id])=>keyDisplay(id));
    },
    async claim({name,owner,size},ms,next){
      const [position,entries,removed]=await redis("XAUTOCLAIM",key,name,owner,String(ms),next,"COUNT",size);
      return {cursor:keyDisplay(position),ids:entries.map(([id])=>keyDisplay(id)),removed:removed.length};
    },
    async ack({name,owner},ids){
      const args=["XACK",key,name,...ids];
      return parseReply(await vaultAPI("redis",{args,expectedConsumer:owner},host.signal));
    },
    async inspect(id){
      const result=await redis("XRANGE",key,id,id,"COUNT","1");
      return result?.[0]?.[1]?.map(keyDisplay);
    }
  };
  consumerDialog(key,host.session.redis,client);
}

function streamIdle(ms){
  const s=Math.max(0,Math.floor(ms/1000));
  return s<60?s+"s":s<3600?Math.floor(s/60)+"m":s<86400?Math.floor(s/3600)+"h":Math.floor(s/86400)+"d";
}
function consumerDialog(key,memory,client,dialog=studioDialog){
  memory.groups??=new Map();
  if(!memory.groups.has(key))memory.groups.set(key,{name:"",owner:"studio",size:"10"});
  const state=memory.groups.get(key);
  const ui=dialog("Consumer groups");
  ui.dialog.classList.add("stream-groups");
  ui.dialog.setAttribute("aria-label","Consumer groups");
  const reload=button("Refresh deliveries","RefreshCw",()=>work(()=>load()));
  reload.type="button";
  const heading=group(iconSpan("Radio"),element("code","stream-group-key",key),flexSpace(),reload);
  const area=element("div","stream-work");
  const notice=element("p","work-notice");
  notice.setAttribute("role","status");
  const query=action("Query pending",openSQL,"","SquareTerminal");
  ui.footer.prepend(query);ui.cancel.hidden=query.hidden=true;
  ui.content.append(heading,area,notice);
  let busy=false,groups=[],page=[],hasOlder=false,mine=false,claim=null;
  let selected=new Set(),recent=new Set(),stats;
  const pages=[""];
  const pageSize=50;
  const isHere=()=>ui.dialog.open&&client.active();
  function reset(){
    pages.length=1;recent.clear();selected.clear();
  }
  function changeState(changes){
    Object.assign(state,changes);
    reset();claim=null;mine=false;
  }
  async function work(job){
    if(busy||!isHere())return;
    busy=true;
    ui.content.inert=ui.footer.inert=true;
    ui.err.textContent=notice.textContent="";
    area.setAttribute("aria-busy","true");
    try{await job()}
    catch(e){ui.err.textContent=e.message||String(e)}
    finally{
      area.removeAttribute("aria-busy");
      busy=ui.content.inert=ui.footer.inert=false;
    }
  }
  function openSQL(){
    ui.dialog.close();
    client.query(state.name,mine?state.owner:"");
  }
  async function load(msg="",newIds=[]){
    groups=await client.groups();
    if(!isHere())return;
    if(!groups.some(g=>g.name===state.name)){
      const prior=state.name;
      changeState({name:groups[0]?.name||""});
      if(prior)msg="The previous group no longer exists.";
    }
    notice.textContent=msg;
    recent=new Set(newIds);selected.clear();
    stats=groups.find(g=>g.name===state.name);
    query.hidden=!stats;
    if(!stats){
      area.replaceChildren(studioEmpty("Share work across consumers",
        "Create a group to distribute stream entries, inspect deliveries and recover work left by another consumer.",
        action("New group",newGroup,"primary","Plus")));
      return;
    }
    const rows=await client.deliveries(state.name,mine?state.owner:"",pages.at(-1),pageSize+1);
    if(!isHere())return;
    page=rows.slice(0,pageSize);
    hasOlder=rows.length>pageSize;
    draw();
  }
  function newGroup(){
    const add=dialog("Create consumer group");
    const name=textInput("Group name","budget");
    const from=selectInput("Start reading",[["0-0","All available entries"],["$","New entries only"]],"0-0");
    add.content.append(labelled("Group name",[name]),labelled("Start reading",[from]),
      element("p","","Each group has its own position. Reading an entry in one group leaves it available to other groups."));
    add.open("Create group",async()=>{
      const value=name.value.trim();
      if(!value)throw Error("Enter a group name.");
      await client.create(value,from.value);
      changeState({name:value});
      await work(()=>load("Group created. Read a batch to start working."));
    },name);
  }
  async function switchConsumer(){
    const workers=await client.consumers(state.name);
    if(!isHere())return;
    const set=dialog("Switch consumer");
    const name=textInput("Consumer name",state.owner);
    set.content.append(labelled("Consumer name",[name]),
      element("p","","Enter the name this tab will use to read and claim entries. Only deliveries assigned to that name can be acknowledged here."));
    if(workers.length){
      const list=element("div","consumer-list");
      for(const worker of workers){
        const choose=action(worker.name,()=>{name.value=worker.name;name.focus()});
        const label=element("b","",worker.name);
        choose.replaceChildren(label,flexSpace(),element("small","",worker.pending+" pending · idle "+streamIdle(+worker.idle)));
        list.append(choose);
      }
      set.content.append(list);
    }
    set.open("Use consumer",async()=>{
      if(!name.value.trim())throw Error("Enter a consumer name.");
      if(name.value===state.owner)return;
      if(new TextEncoder().encode(name.value).length>1024||name.value.includes("\0"))throw Error("Use a consumer name of up to 1,024 bytes without NUL characters.");
      changeState({owner:name.value});
      await work(()=>load());
    },name);
  }
  async function read(){
    const ids=await client.read(state);
    reset();
    await load(ids.length?"Read "+ids.length+(ids.length===1?" entry.":" entries."):"No unread entries in this group.",ids);
  }
  function claimIdle(){
    const form=dialog("Claim idle work");
    const seconds=textInput("Idle seconds",claim?.seconds||"60","number");
    seconds.min="0";seconds.max="315360000";seconds.required=true;
    const resume=checkBox("Continue the previous scan",!!claim);
    form.content.append(element("p","","Move up to "+state.size+" pending entries to "+state.owner+". A zero threshold can take work from active consumers. Deleted entries are cleared from the pending list."),
      labelled("Minimum idle time in seconds",[seconds]));
    if(claim)form.content.append(resume.row);
    form.open("Claim entries",async()=>{
      const next=claim&&resume.el.checked?claim.cursor:"0-0";
      const {cursor,ids,removed}=await client.claim(state,Number(seconds.value)*1000,next);
      claim=cursor==="0-0"?null:{cursor,seconds:seconds.value};
      reset();
      await work(()=>load("Claimed "+ids.length+"."+(removed?" Cleared "+removed+" missing.":"")+(claim?" More to scan.":""),ids));
    },seconds);
  }
  async function acknowledge(){
    const ids=[...selected];
    if(!ids.length)return;
    const n=await client.ack(state,ids);
    reset();
    await load("Acknowledged "+n+" of "+ids.length+"."+(n===ids.length?"":" The other assignments changed. Refresh to review."));
  }
  async function inspect(id){
    const pairs=await client.inspect(id);
    if(!isHere())return;
    const event=dialog("Stream entry");
    const fields=element("dl","delivery-fields");
    event.content.append(element("code","",id));
    if(!pairs)event.content.append(element("p","","This entry has been trimmed or deleted. A pending delivery may still exist."));
    else{
      for(let i=0;i<pairs.length;i+=2)fields.append(element("dt","",pairs[i]),element("dd","",pairs[i+1]));
      event.content.append(fields);
    }
    event.cancel.hidden=true;event.open("Done",()=>{});
  }
  function draw(){
    const picker=selectInput("Consumer group",groups.map(g=>g.name),state.name);
    picker.onchange=()=>work(async()=>{changeState({name:picker.value});await load()});
    const add=button("New group","Plus",newGroup);add.type="button";add.className="outline";
    const consumer=action(state.owner,()=>work(switchConsumer),"outline consumer-name");
    consumer.setAttribute("aria-label","Switch consumer");
    consumer.title="Switch consumer · "+state.owner;
    consumer.replaceChildren(element("span","",state.owner),flexSpace(),iconSpan("ChevronDown"));
    const size=selectInput("Batch size",["1","5","10","25","50"],state.size);
    size.onchange=()=>{state.size=size.value};
    const controls=element("div","consumer-controls");
    const next=action("Read next",()=>work(read),"primary","ArrowDownToLine");
    controls.append(labelled("Group",[group(picker,add)]),labelled("Consumer",[consumer]),
      labelled("Batch",[size]),next);
    const numbers=group(studioStat("Unread",stats.lag),studioStat("Pending",stats.pending),studioStat("Consumers",stats.consumers),
      flexSpace(),studioStat("Last delivered",stats["last-delivered-id"]));
    numbers.classList.add("consumer-stats");
    const ack=action("Acknowledge",()=>work(acknowledge),"outline","CheckCheck");
    const claimButton=action("Claim idle",claimIdle,"outline","Clock3");
    const only=checkBox("Mine only",mine);
    only.el.onchange=()=>work(async()=>{mine=only.el.checked;reset();await load()});
    const bar=group(element("h3","","Pending"),only.row,flexSpace(),claimButton,ack);
    bar.classList.add("pending-bar");
    const records=element("div","deliveries");
    const all=checkBox("").el;
    all.setAttribute("aria-label","Select my visible entries");
    const top=element("div","delivery delivery-head");
    top.append(all,...[page.some(row=>row[6])?"Object / entry ID":"Entry ID","Consumer","Deliveries","Idle"].map(text=>element("span","",text)));
    const checks=new Map();
    function sync(){
      ack.disabled=!selected.size;
      ack.lastChild.textContent=selected.size?"Acknowledge ("+selected.size+")":"Acknowledge";
      all.disabled=!checks.size;
      all.indeterminate=selected.size>0&&selected.size<checks.size;
      all.checked=selected.size>0&&selected.size===checks.size;
    }
    all.onchange=()=>{
      selected.clear();
      for(const [id,el] of checks){
        el.checked=all.checked;
        if(el.checked)selected.add(id);
      }
      sync();
    };
    if(page.length)records.append(top);
    else records.append(studioEmpty(mine?"Nothing assigned to you":"No pending deliveries",
      mine?"Clear Mine only to see the rest of the group.":Number(stats.lag)>0?"Read the next batch to assign entries to "+state.owner+".":"New events will appear here after a consumer reads them."));
    for(const [id,owner,delivered,deliveries,missing,,file] of page){
      const row=element("div","delivery");
      const input=checkBox("").el;
      input.setAttribute("aria-label","Select "+id);
      input.disabled=state.owner!==owner;
      input.title=input.disabled?"Assigned to "+owner:"Select for acknowledgement";
      if(!input.disabled)checks.set(id,input);
      input.onchange=()=>{if(input.checked)selected.add(id);else selected.delete(id);sync()};
      const open=action(id,()=>work(()=>inspect(id)),"inspect-delivery");
      open.title=file?file+" · "+id:"View entry "+id;
      open.replaceChildren(element("span","",id));
      if(file){
        open.classList.add("delivery-file");
        open.prepend(element("b","",file));
        open.setAttribute("aria-label",open.title);
      }
      if(missing)open.append(element("small","","Missing"));
      if(recent.has(id))row.classList.add("just-read");
      const name=element("span","",owner);name.title=owner;
      if(owner===state.owner)name.classList.add("is-mine");
      const idle=element("span","",streamIdle(Date.now()-delivered));
      idle.title="Last delivered "+new Date(Number(delivered)).toLocaleString();
      row.append(input,open,name,element("span","",deliveries),idle);
      records.append(row);
    }
    sync();
    area.replaceChildren(controls,numbers,bar,records);
    if(hasOlder||pages.length>1){
      const prev=button("Newer deliveries","ChevronLeft",()=>work(async()=>{pages.pop();await load()}));
      const more=button("Older deliveries","ChevronRight",()=>work(async()=>{pages.push(page.at(-1)[5]);await load()}));
      prev.type=more.type="button";prev.disabled=pages.length===1;more.disabled=!hasOlder;
      area.append(group(flexSpace(),prev,element("small","","Page "+pages.length),more));
    }
    if(!notice.textContent&&page.length)notice.textContent="Open an entry to inspect its fields. Acknowledge only work you have finished.";
  }
  ui.open("Done",()=>!busy);
  work(()=>load());
}

// In-memory counterpart of the local Vault client. This sandbox has no
// network, no credentials and resets all groups when the sample is reset.
let workerState;
function resetGroups(){
  workerState={sets:new Map(),groups:new Map()};
}
function reviewDialog(title){
  const ui=studioDialog(title);
  const form=ui.ok.form;
  // The board disallows form submission, including forms without an action.
  ui.ok.onclick=e=>{
    e.preventDefault();
    if(form.reportValidity())form.onsubmit(e);
  };
  return ui;
}
function reviewGroups(){
  const sets=workerState.sets;
  function read(name){return sets.get(name)}
  function rows(name,owner){
    return [...read(name).pending.values()].filter(r=>!owner||r.owner===owner)
      .sort((a,b)=>b.order-a.order);
  }
  function deliver(group,owner,id,count,order){
    const last=Date.now();
    group.workers.set(owner,last);
    group.pending.set(id,{id,owner,count,last,order});
  }
  function record(id){return log.find(e=>e.id===id)}
  const client={
    active:()=>mode==="redis",
    groups:()=>[...sets].map(([name,g])=>({
      name,"last-delivered-id":g.at?log[log.length-g.at].id:"0-0",lag:log.length-g.at,
      pending:g.pending.size,consumers:g.workers.size
    })),
    create(name,start){
      if(sets.has(name))throw Error("This group already exists.");
      sets.set(name,{at:start==="$"?log.length:0,pending:new Map(),workers:new Map()});
    },
    deliveries(name,owner,before,limit){
      return rows(name,owner).filter(r=>!before||r.order<before).slice(0,limit)
        .map(r=>[r.id,r.owner,r.last,r.count,0,r.order,record(r.id).key]);
    },
    consumers(name){
      return [...read(name).workers].map(([worker,time])=>({
        name:worker,pending:rows(name,worker).length,idle:Date.now()-time
      }));
    },
    read({name,owner,size}){
      const group=read(name),ids=[];
      group.workers.set(owner,Date.now());
      while(group.at<log.length&&ids.length<Number(size)){
        const {id}=log[log.length-1-group.at];
        deliver(group,owner,id,1,++group.at);
        ids.push(id);
      }
      return ids;
    },
    claim({name,owner,size},minimum,position){
      const start=position==="0-0"?0:+position;
      const group=read(name),ids=[];
      let cursor="0-0";
      for(const row of rows(name).reverse()){
        if(row.order<start)continue;
        if(ids.length>=+size){cursor=String(row.order);break}
        if(Date.now()-row.last<minimum)continue;
        deliver(group,owner,row.id,row.count+1,row.order);ids.push(row.id);
      }
      return {cursor,ids,removed:0};
    },
    ack({name,owner},ids){
      const pending=read(name).pending;
      return ids.filter(id=>pending.get(id)?.owner===owner&&pending.delete(id)).length;
    },
    inspect:id=>Object.entries(record(id)).flat(),
    query(name,owner){
      const payload=[["entry_id","owner","deliveries","object_key","group_name"],
        ...rows(name,owner).map(r=>[r.id,r.owner,r.count,record(r.id).key,name])];
      openQuery("stream_work",{name:"stream_work",payload});
    }
  };
  consumerDialog(stream,workerState,client,reviewDialog);
}

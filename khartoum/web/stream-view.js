"use strict";
// A Redis entry is an ordered list of field/value pairs. Keep the raw
// records intact in Redis and build a tabular projection for the worksheet.
function streamProjection(key,values){
  const fields=[],byName=new Map(),records=[];
  let flat=false;
  const rows=[];
  for(const [xid,data] of values){
    const id=keyDisplay(xid),record=[id];
    records.push(record);
    const used=new Set();
    for(let i=0;i<data.length;i+=2){
      const field=keyDisplay(data[i]),value=keyDisplay(data[i+1]);
      rows.push([id,i/2,field,value]);
      if(used.has(field)||field.startsWith("base64:")||!field||field.length>160)flat=true;
      used.add(field);
      let col=byName.get(field);
      if(!col){
        col={name:field,index:fields.length+1,numeric:true};
        fields.push(col);byName.set(field,col);
        if(fields.length>36)flat=true;
      }
      const raw=fileNumber(value);
      if(typeof raw!=="number")col.numeric=false;
      record[col.index]=raw;
    }
  }
  const literal=text=>"'"+text.replaceAll("'","''")+"'";
  const source="FROM streams\nWHERE key = "+literal(key);
  if(flat||!fields.length){
    const sql="SELECT entry_id, ordinal, field, value\n"+source+"\nORDER BY sort_id DESC, ordinal LIMIT 2000";
    return {sql,columns:["entry_id","ordinal","field","value"],rows,flat:true};
  }
  const columns=columnLabels(["_id",...fields.map(col=>col.name)]);
  const parts=fields.map(({name,numeric,index})=>{
    const expr="MAX(CASE WHEN field = "+literal(name)+" THEN value END)";
    return (numeric?"CAST("+expr+" AS REAL)":expr)+" AS "+sqlName(columns[index]);
  });
  const sql="SELECT entry_id AS _id,\n       "+parts.join(",\n       ")+"\n"+source+
    "\nGROUP BY sort_id, entry_id ORDER BY sort_id DESC LIMIT 500";
  return {sql,columns,rows:records.map(record=>columns.map((_,i)=>record[i]??null))};
}
function streamCards(projection){
  const keyIndex=projection.columns.indexOf("key"),eventIndex=projection.columns.indexOf("event");
  if(keyIndex<1||eventIndex<1)return null;
  const cards=element("div","stream-compact");
  for(const record of projection.rows){
    const node=element("details"),top=element("summary"),list=element("dl");
    top.append(element("b","",record[keyIndex]),element("small","",record[eventIndex]));
    for(const [i,label] of projection.columns.entries())list.append(element("dt","",label),element("dd","",sqlDisplay(record[i])));
    node.append(top,list);cards.append(node);
  }
  return cards;
}
function renderStream(host,detail,key,values){
  const projection=streamProjection(key,values);
  const streamName=key.slice(0,28);
  const view=resultTable(projection);
  const cards=key.startsWith("s3:")&&streamCards(projection);
  if(cards){
    // Pin the useful part of an event on compact screens. Full records
    // remain available in the table and the generated SQL projection.
    view.classList.add("stream-wide");
    detail.append(cards);
  }
  const open=action("Query stream",()=>{
    host.go("sql",{source:"catalog",saved:{name:streamName,source:"catalog",sql:projection.sql}});
  },"outline","SquareTerminal");
  const link=action("Link to sheet",()=>host.run(async()=>{
    const query={source:"catalog",sql:projection.sql};
    const data=await host.locked("Reading stream…",()=>databaseCall("catalog","query",sqlRequest(query.sql),host.signal));
    if(!host.active())return;
    addQuerySheet(data,query,streamName);
    host.close();
  }),"primary","Sheet");
  const extra=group(open,link,flexSpace(),element("small","","Latest "+values.length+(values.length===1?" entry":" entries")+(projection.flat?" · one row per field":"")));
  extra.classList.add("object-actions");
  detail.append(view,extra);
}

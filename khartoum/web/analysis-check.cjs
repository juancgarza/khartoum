'use strict';
// Compare Blood against independently grouped raw records. Include ties
// crossing pages, sparse values, negative results and unequal group sizes.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.analyze_data};
const analyze=request=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify(request),0));
let seed=14473,cases=0,groups=0,items=0;
function random(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
function reduce(list,op){
  const numbers=list.map(r=>r.value).filter(Number.isFinite).sort((a,b)=>a-b);
  if(op==='rows')return list.length;
  const n=numbers.length;
  if(!n)return null;
  if(op==='min')return numbers[0];
  if(op==='max')return numbers.at(-1);
  if(op==='median')return (numbers[Math.floor((n-1)/2)]+numbers[Math.floor(n/2)])/2;
  return numbers.reduce((a,b)=>a+b,0)/(op==='average'?n:1);
}
function near(raw,value){
  if(value===null)return assert.equal(raw,'');
  assert(raw.startsWith('n')&&Math.abs(+raw.slice(1)-value)<1e-10*Math.max(1,Math.abs(value)),[raw,value]);
}
function check(list,op,order,filter,offset,limit){
  const input={frame:{columns:['Venue','Quantity','Room'],cells:list.flatMap(r=>[
    r.key==null?'':'s'+r.key,r.value==null?'':'n'+r.value,'n'+r.room
  ])},order,offset,limit,aggregate:op,by:'Venue',field:op==='rows'?'':'Quantity'};
  if(filter!==null){input.filter_field='Room';input.filter_value='n'+filter}
  const result=analyze(input);
  const all=list.filter(r=>filter===null||r.room===filter),buckets=new Map();
  const used=rows=>op==='rows'?rows.length:rows.filter(r=>r.value!==null).length;
  for(const row of all){
    const id=row.key?.normalize('NFC').toUpperCase();
    if(!buckets.has(id))buckets.set(id,[]);
    buckets.get(id).push(row);
  }
  const rows=[...buckets.values()].map(set=>({
    label:set[0].key?'s'+set[0].key:'',members:set.map(r=>r.id),value:reduce(set,op),used:used(set)
  }));
  const ranked=order==='asc'||order==='desc';
  if(ranked)rows.sort((a,b)=>{
    if(a.value===null||b.value===null)return Number(a.value===null)-Number(b.value===null);
    return (a.value-b.value)*(order==='asc'?1:-1);
  });
  assert.equal(result.matched,all.length);assert.equal(result.groups,rows.length);assert.equal(result.used,used(all));
  const total=reduce(all,op);
  near(result.total,total);
  const shares=rows.length>1&&total>0&&(op==='rows'||op==='sum'&&all.every(r=>r.value==null||r.value>=0));
  const sorted=rows.map(r=>r.value).filter(Number.isFinite).sort((a,b)=>a-b);
  const quartile=k=>{
    const t=k*(sorted.length-1)/4,left=Math.floor(t);
    return sorted[left]*(1-(t-left))+sorted[Math.ceil(t)]*(t-left);
  };
  let unusual=()=> '';
  if(sorted.length>=8){
    const a=quartile(1),b=quartile(3),w=1.5*(b-a);
    near(result.q1,a);near(result.q3,b);
    unusual=v=>v==null?'':v<a-w?'low':v>b+w?'high':'';
    assert.equal(result.outliers,sorted.filter(unusual).length);
  }else assert.equal(result.q1,'');
  const page=rows.slice(offset,offset+limit);
  assert.equal(result.items.length,page.length);
  for(const [i,item] of result.items.entries()){
    const row=page[i];
    assert.equal(item.label,row.label);near(item.value,row.value);assert.equal(item.used,row.used);
    near(item.share,shares&&row.value!=null?row.value/total:null);
    assert.equal(item.outlier,unusual(row.value));
    assert.deepEqual(item.members,row.members);
    assert.equal(item.rank,ranked&&row.value!==null?1+rows.findIndex(r=>r.value===row.value):0);
    assert.equal(item.tied,ranked&&row.value!==null?rows.filter(r=>r.value===row.value).length:0);
  }
  cases++;groups+=rows.length;items+=list.length;
}
for(let round=0;round<11;round++){
  const list=Array.from({length:random(186)+10},(_,i)=>({
    id:i+1,key:[null,'Café','CAFE\u0301','South','SOUTH','East','North','=NA()','Blue','Red','Green'][random(11)],
    value:random(5)?random(251)-125:null,room:random(4)
  }));
  for(const op of ['rows','sum','average','median','max','min'])
    for(const order of ['asc','desc','source'])for(const filter of [null,random(6)])
      check(list,op,order,filter,random(3),1+random(10));
}
for(const amounts of [[2,3,4,5,6,7,8,65],[0,-50,0,1,2,3,5,1000,1],[0,0,0,0,0,0,0,1],[5,6,6,7,8,8,9,10]]){
  const rows=amounts.map((value,i)=>({id:i+1,key:'c'+i,value,room:1}));
  for(const op of ['sum','average','rows'])for(const order of ['source','asc','desc'])check(rows,op,order,null,0,rows.length);
}
const cells=[];
for(let i=0;i<50000;i++)cells.push('n'+i,'n'+(i%101));
const large=analyze({frame:{columns:['ID','Amount'],cells},by:'ID',field:'Amount',limit:5,offset:100});
assert.equal(large.matched,50000);assert.equal(large.groups,50000);
assert.deepEqual(large.items.map(r=>r.rank),[1,1,1,1,1]);
assert.equal(large.items[0].tied,Math.floor(50000/101));
assert.equal(large.items[0].value,'n100');assert.equal(large.items[0].members[0],10201);
console.log('Analyze Data matched',cases,'grouping checks,',groups,'groups over',items,'rows and the 50,000-group stress case.');

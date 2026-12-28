'use strict';
// Independent reference for the typed full outer comparison. Money fixtures
// are exact decimal strings. Round them with BigInt before any addition.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.reconcile_tables};
const scan=q=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify(q),0));
let seed=10417,checks=0,records=0,groups=0;
function random(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
const one=a=>a[random(a.length)];
const labels=['matched','invalid_key','invalid_amount','duplicate','left_only','right_only','difference'];
function decimal(text,places){
  const [whole,fraction='']=text.replace(/^-/,'').split('.');
  const digits=fraction.padEnd(places+1,'0');
  const magnitude=BigInt(whole+digits.slice(0,places))+(digits[places]>='5'?1n:0n);
  return text.startsWith('-')?-magnitude:magnitude;
}
function reference(q){
  const seen=new Map(),items=[];
  for(const side of ['left','right']){
    const {keys,frame:{columns,cells}}=q[side],w=columns.length;
    const indexes=keys.map(field=>columns.indexOf(field));
    for(let n=0;n<cells.length/w;n++){
      const parts=indexes.map(i=>{
        const raw=cells[n*w+i],tag=raw[0],value=raw.slice(1);
        if(!raw||tag==='e'||tag==='s'&&!value.trim())return null;
        if(tag==='s'){
          if(q.text==='exact')return raw;
          return 's'+(q.text==='clean'?value.trim():value).normalize('NFD').toUpperCase();
        }
        return tag+Number(value);
      });
      const bad=parts.indexOf(null)+1;
      const key=bad?Symbol():JSON.stringify(parts);
      if(!seen.has(key)){
        const item={left:[],right:[],bad_key:bad};
        seen.set(key,item);items.push(item);
      }
      seen.get(key)[side].push(n+1);
    }
  }
  const out=Object.fromEntries(labels.map(label=>[label,0]));
  out.repeated=0;out.groups=items;
  const scale=10**Number(q.decimals||0);
  const num=n=>'n'+(Number(n)/scale);
  for(const item of items){
    const sums={};
    for(const side of ['left','right']){
      const {amount,frame:{columns,cells}}=q[side];
      const idx=columns.indexOf(amount);
      const field='bad_'+side,sub=side+'_total';
      item[field]=[];item[sub]='';
      if(!amount||!item[side].length)continue;
      let total=0n;
      for(const n of item[side]){
        const raw=cells[(n-1)*columns.length+idx];
        if(raw[0]!=='n'){item[field].push(n);continue}
        total+=decimal(raw.slice(1),+q.decimals);
      }
      if(!item[field].length){item[sub]=num(total);sums[side]=total}
    }
    const delta=sums.left==null||sums.right==null?null:sums.left-sums.right;
    item.delta=delta==null?'':num(delta);
    const repeat=item.left.length>1||item.right.length>1;
    if(repeat)out.repeated++;
    const status=item.bad_key?'invalid_key':item.bad_left.length||item.bad_right.length?'invalid_amount':
      repeat&&q.duplicates==='review'?'duplicate':!item.right.length?'left_only':!item.left.length?'right_only':
      delta!=null&&Math.abs(Number(delta)/scale)>+(q.tolerance||0)?'difference':'matched';
    item.status=status;out[status]++;
  }
  return out;
}
function check(q){
  const expected=reference(q),actual=scan(q);
  assert.equal(actual.groups.length,expected.groups.length);
  for(const key of [...labels,'repeated'])assert.equal(actual[key],expected[key],key+' on pair '+checks);
  for(const [i,value] of expected.groups.entries())assert.deepEqual(actual.groups[i],value,'pair '+checks+' group '+i);
  checks++;records+=q.left.frame.cells.length/q.left.frame.columns.length+q.right.frame.cells.length/q.right.frame.columns.length;
  groups+=expected.groups.length;
}
const ids=['','s','s  ','e#VALUE!','n0','n-0','b0','b1','s1','n1.00','n1','d1','t1','sA','sa','s a ','sa b','sÉ','sé',
  'sJosé','sJOSÉ','sß','sSS','s3:sab','s:a','sa','sc:','s:b','s日','s==☀','sA\u0000B','sA\nB'];
const values=['','s0','b1','d10','e#DIV/0!','n-0.005','n0.005','n10.055','n1.005','n-9.995','n0','n10'];
for(let trial=0;trial<320;trial++){
  const width=1+random(4),amounts=trial%3!==0;
  const keys=Array.from({length:width},(_,j)=>'K'+j);
  const source=side=>{
    const columns=[...keys,'Value'],cells=[];
    if(side)columns.reverse();
    const n=1+random(155);
    for(let j=0;j<n;j++)for(const name of columns){
      if(name==='Value')cells.push(random(3)?'n'+((random(200000)-100000)/1000).toFixed(3):one(values));
      else cells.push(one(ids));
    }
    return {frame:{columns,cells},keys,...(amounts?{amount:'Value'}:{})};
  };
  check({left:source(0),right:source(1),duplicates:one(['group','review']),text:one(['exact','fold','clean']),
    ...(amounts?{decimals:one(['0','1','2','3','4','5','6']),tolerance:one(['0','0.01','0.1','2','100'])}:{})});
}
const big=(reverse,mode)=>{
  const cells=[];
  for(let i=0;i<50000;i++){
    const j=reverse?49999-i:i;
    cells.push(mode==='split'?'sbatch':(mode==='disjoint'&&reverse?'sB':'sA')+j,'n'+((j%200-100)/10).toFixed(2));
  }
  return {frame:{columns:['ID','Price'],cells},keys:['ID'],amount:'Price'};
};
for(const mode of ['reversed','split','disjoint']){
  const q={left:big(false,mode),right:big(true,mode),duplicates:'group',decimals:'2',text:'exact'};
  const start=performance.now();check(q);
  console.log('50,000 by 50,000 · '+mode+' · Blood, independent reference and full output check '+Math.round(performance.now()-start)+' ms');
}
console.log(checks+' pairs of tables, '+records+' source records, '+groups+' group verdicts and source row lists agree');

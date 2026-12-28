'use strict';
// Engine-only differential check. Compare the exact Wasm used by the editor
// with simple nested loops, stable sorting and first-seen JavaScript keys.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.transform_data};
let seed=750031,cases=0,cells=0;
function rand(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
function frame(columns,rows){return {columns,cells:rows.flat()}}
function run(inputs,steps){
  const data={inputs,steps:steps.map(step=>({op:'',mode:'',fields:[],args:[],labels:[],source:0,count:0,delta:1,ignore_case:false,...step})),day_first:false};
  return JSON.parse(runBloodWorkbook(runtime,JSON.stringify(data),45508.25));
}
function check(inputs,steps,expected){
  assert.deepEqual(run(inputs,steps),expected);
  cells+=expected.cells.length;cases++;
}
const keys=['','s','sA','sa','sb','s1','n1','n2','s1:s','s📍','sá','s*','b1','s01','sRed','sred'];
const empty=['','',''];
for(let pass=0;pass<25;pass++){
  const rows=n=>Array.from({length:n},()=>[keys[rand(keys.length)],'s'+rand(3),'n'+(rand(100)-50)]);
  const a=rows(pass?rand(90)+7:0),b=rows(pass===1?0:rand(63)+9);
  const left=frame(['Key','Tag','Amount'],a),right=frame(['Code','Tag','Amt'],b);
  const fold=pass%2===0,columns=pass%3===0?2:1;
  const key=r=>JSON.stringify(r.slice(0,columns).map(v=>fold&&v[0]==='s'?v.toUpperCase():v));
  const same=(l,r)=>key(l)===key(r);
  for(const mode of ['inner','left','full','right','leftAnti','leftSemi','rightAnti','rightSemi']){
    const step={op:'join',fields:left.columns.slice(0,columns),args:['R.',...right.columns.slice(0,columns)],mode,source:1,ignore_case:fold};
    if(/Anti|Semi/.test(mode)){
      const isLeft=mode.startsWith('left'),[one,two]=isLeft?[a,b]:[b,a];
      check([left,right],[step],frame((isLeft?left:right).columns,one.filter(l=>two.some(r=>same(l,r))===mode.endsWith('Semi'))));
    }else{
      const result=[];
      for(const l of a){
        const matches=b.filter(r=>same(l,r));
        if(!matches.length&&(mode==='left'||mode==='full'))matches.push(empty);
        for(const r of matches)result.push([...l,...r]);
      }
      if(mode==='right'||mode==='full')for(const r of b)if(!a.some(l=>same(l,r)))result.push([...empty,...r]);
      check([left,right],[step],frame([...left.columns,...right.columns.map(c=>'R.'+c)],result));
    }
  }
  // Expanding a nested anti join retains null placeholders for the
  // missing side. Reorder and project the right-hand columns as well.
  const more=['Amt','Code'],expanded=[...left.columns,'R.Amt','R.Code'];
  const project=r=>[r[2],r[0]];
  for(const mode of ['leftAnti','rightAnti']){
    const step={op:'join',mode,fields:left.columns.slice(0,columns),args:['R.',...right.columns.slice(0,columns)],
      labels:more,source:1,ignore_case:fold};
    const only=mode==='leftAnti'?a.filter(l=>!b.some(r=>same(l,r))).map(l=>[...l,'','']):
      b.filter(r=>!a.some(l=>same(l,r))).map(r=>[...empty,...project(r)]);
    check([left,right],[step],frame(expanded,only));
  }
  check([left,right],[{op:'cross',source:1,args:['R.'],labels:more}],
    frame(expanded,a.flatMap(l=>b.map(r=>[...l,...project(r)]))));
  const amounts=a.map(l=>[...l,+l[2].slice(1)<0?'sRefund':l[1]==='s1'?l[0]:l[2]]);
  check([left],[{op:'cases',fields:['Amount','Tag'],labels:['Result'],
    args:['Amount','lt','n0','sRefund','Tag','eq','s1','cKey','cAmount']}],
    frame([...left.columns,'Result'],amounts));
  const numbers=a.map(r=>[r[1],r[2],r[0]]),sales=frame(['Type','Amount','Code'],numbers);
  const ordered=numbers.slice().sort((a,b)=>a[0]<b[0]?-1:a[0]>b[0]?1:Number(b[1].slice(1))-Number(a[1].slice(1)));
  check([sales],[{op:'sort',fields:['Type','Amount'],args:['asc','desc']}],frame(sales.columns,ordered));
  const byTag=[...new Set(numbers.map(r=>r[0]))];
  const sums=byTag.map(tag=>{
    const list=numbers.filter(r=>r[0]===tag).map(r=>Number(r[1].slice(1))).sort((a,b)=>a-b);
    const m=list.length>>1;
    return [tag,'n'+list.reduce((a,b)=>a+b,0),'n'+list.length,'n'+(list.length%2===0?(list[m-1]+list[m])/2:list[m])];
  });
  check([sales],[{op:'group',fields:['Type'],labels:['Amount','Count','Middle'],args:['sum','Amount','rows','','median','Amount']}],
    frame(['Type','Amount','Count','Middle'],sums));
  for(const mode of ['first','last']){
    const once=numbers.filter(row=>row===(mode==='first'?numbers.find(r=>r[0]===row[0]):numbers.findLast(r=>r[0]===row[0])));
    check([sales],[{op:'distinct',mode,fields:['Type']}],frame(sales.columns,once));
  }
}
// Build the expected fields first, encode them as CSV and test both
// directions. Null, quoted empty text and a missing field are distinct.
for(const delimiter of [',','::','🎞',' | ']){
  const values=['',delimiter,'A'+delimiter+'B','"inside"','""','café','金','🧭','x\ny','\t','last ','=2+2'];
  const csv=v=>'"'+v.replaceAll('"','""')+'"';
  const parts=Array.from({length:97},(_,i)=>Array.from({length:i%9},()=>values[rand(values.length)]));
  const encoded=parts.map((row,i)=>['n'+i,row.length?'s'+row.map(csv).join(delimiter):'']);
  const table=frame(['ID','Fields'],encoded);
  const split={op:'split',fields:['Fields'],args:[delimiter,'csv']};
  check([table],[{...split,mode:'rows'}],frame(table.columns,parts.flatMap((row,i)=>
    row.length?row.map(v=>['n'+i,'s'+v]):[['n'+i,'']])));
  check([table],[{...split,mode:'every',args:[...split.args,'ignore'],labels:['A','B']}],
    frame(['ID','A','B'],parts.map((row,i)=>['n'+i,row.length?'s'+row[0]:'',row.length>1?'s'+row[1]:''])));
  for(const mode of ['first','last'])for(const count of [0,1,5,32767]){
    check([table],[{...split,op:'extract',mode,count,labels:['Item']}],
      frame([...table.columns,'Item'],parts.map((row,i)=>[...encoded[i],row.length>count?'s'+row.at(mode==='last'?-count-1:count):''])));
  }
  assert.throws(()=>run([table],[{...split,mode:'every',labels:['A','B']}]),/More values/);
  assert.throws(()=>run([frame(table.columns,[['n0','s"unfinished']])],[{...split,mode:'rows'}]),/CSV quotes/);
}
// Use exact integer hundred-thousandths as the four-place, ties-to-even oracle.
const money=Array.from({length:3000},(_,i)=>((rand(1000000)*10)+(i%10))*(i%3===1?-1:1));
const rounded=money.map(v=>{
  const a=Math.abs(v),r=a%10,b=(a-r)/10;
  return ['n'+(Math.sign(v)*(b+Number(r>5||r===5&&b%2===1))/10000)];
});
check([frame(['Currency'],money.map(v=>['s'+(v/100000).toFixed(5)]))],
  [{op:'type',fields:['Currency'],mode:'currency'}],frame(['Currency'],rounded));
const large=frame(['ID'],Array.from({length:224},(_,i)=>['n'+i]));
assert.throws(()=>run([large,large],[{op:'cross',source:1,args:['R.'],labels:['ID']}]),/50,000/);
const source=frame(['A','B'],[['s-2.5','s3.5'],['s1.5','s4.5'],['','s-0.5']]);
check([source],[{op:'type',mode:'integer',fields:source.columns}],frame(source.columns,[['n-2','n4'],['n2','n4'],['','n0']]));
const left=frame(['ID','V'],[['s4','b0']]),right=frame(['Q','id'],[['s5','b1']]);
check([left,right],[{op:'append',source:1}],frame(['ID','V','Q'],[['s4','b0',''],['b1','','s5']]));
assert.throws(()=>run([source],[{op:'split',fields:['A'],args:['']}]),/delimiter/i);
assert.throws(()=>run([source],[{op:'keep',fields:['unknown']}]),/not found/i);
assert.throws(()=>run([source],[{op:'join',source:2,fields:['A'],args:['','A']}]),/second data/);
assert.throws(()=>run([source],[{op:'formula',labels:['Result'],args:['=WEBSERVICE("https://invalid.test")']}]),/BLOCKED|NAME/);
console.log('Blood Get & Transform verified',cases,'plans and',cells,'result cells with independent typed comparisons');

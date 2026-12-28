// Each case goes to exactly one group using GRID's first recorded name.
// Ignore user labels, references and raw formula text. Nested calls can make
// a case fail for reasons unrelated to the first name.
import assert from 'node:assert/strict';
export const pattern=/^[A-Z][A-Z0-9.]{0,39}$/;
export const remaining=['No function listed','Other names'];
export const reasons={
  differences:['wrong-value','wrong-error','error-for-value','value-for-error','wrong-spill-size','wrong-spilled-value'],
  exclusions:['excel-dropped-formula','excel-read-as-user-function','excel-lacks-function','volatile',
    'volatile-precedent','environment','excel-unstable','excel-abandoned-array']
};
const fields=['cases','pass','fail','unsupported','error','skip','counted','multiple'];
const zero=()=>Object.fromEntries(fields.map(key=>[key,0]));
const total=values=>values.reduce((a,b)=>a+b,0);
function increment(bag,key,list,n=1){
  assert(list.includes(key),'Unexpected GRID classification');
  bag[key]=(bag[key]||0)+n;
}
export function addCase(groups,catalogue,names,result){
  const first=names[0];
  const name=!first?remaining[0]:pattern.test(first)&&Object.hasOwn(catalogue.functions,first)?first:remaining[1];
  if(!groups.has(name))groups.set(name,{name,...zero(),differences:{},exclusions:{}});
  const row=groups.get(name);
  row.cases++;
  row.multiple+=Number(names.length>1);
  assert(['pass','fail','unsupported','error','skip'].includes(result.status));
  row[result.status]++;
  if(result.parity)row.counted++;
  if(result.status==='fail')increment(row.differences,result.failKind,reasons.differences);
  if(result.status==='skip')increment(row.exclusions,result.skipReason,reasons.exclusions);
}
export function orderedGroups(groups){
  return Array.from(groups.keys()).sort().map(name=>groups.get(name));
}
export function verifyGroups({byFunction,exclusions,differences,total:all}){
  assert(Array.isArray(byFunction)&&byFunction.length>0);
  const shape=['name',...fields,'differences','exclusions'].sort(),sums=zero();
  const counts={differences:{},exclusions:{}};
  let last='';
  for(const row of byFunction){
    assert.deepEqual(Object.keys(row).sort(),shape);
    assert(typeof row.name==='string'&&last<row.name&&(pattern.test(row.name)||remaining.includes(row.name)));
    last=row.name;
    for(const key of fields){
      assert(Number.isSafeInteger(row[key])&&row[key]>=0,key);
      sums[key]+=row[key];
    }
    assert(row.cases>0&&row.multiple<=row.cases);
    assert.equal(row.counted,row.pass+row.fail+row.unsupported+row.error);
    assert.equal(row.cases,row.counted+row.skip);
    for(const [key,list] of Object.entries(reasons)){
      for(const [reason,n] of Object.entries(row[key])){
        assert(Number.isSafeInteger(n)&&n>0);
        increment(counts[key],reason,list,n);
      }
      assert.equal(total(Object.values(row[key])),key==='differences'?row.fail:row.skip);
    }
  }
  for(const key of fields)if(key!=='multiple')assert.equal(sums[key],all[key],key);
  assert.deepEqual(counts,{differences,exclusions});
}

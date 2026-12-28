// A separate fixed 5 by 5 window containing the selected formula.
// The comparison can succeed when explanation is refused and vice versa.
import assert from 'node:assert/strict';
const width=16384,height=1048576;
const metrics=['changed','inputs','formulas','results','numeric','changedValues','newErrors','clearedErrors'];
const mapTotals=['windows','focus','focusNumeric','focusCalendar','focusMatched','explained','explainedChanged','explainedCalendar',...metrics];
const count=x=>Number.isSafeInteger(x)&&x>=0;
function ref(x,y){
  let col='';
  for(x++;x>0;x=Math.floor(x/26)){x--;col=String.fromCharCode(65+x%26)+col}
  return col+(1+y);
}
function windowFor(name,key){
  assert(count(key)&&key<width*height);
  const x=key%width,y=Math.floor(key/width);
  const l=Math.max(0,Math.min(width-5,x-2)),t=Math.max(0,Math.min(height-5,y-2));
  const cells=Array.from({length:25},(_,i)=>ref(l+i%5,t+Math.floor(i/5)));
  const target=ref(x,y),bounds=cells[0]+':'+cells.at(-1),sheet="'"+name.replaceAll("'","''")+"'";
  return {cells,target,name,sheet,bounds,range:sheet+'!'+bounds,address:sheet+'!'+target};
}
const detail=['earlierType','currentType','earlier','current','difference'];
const fields=['address','kind','formulaChanged','valueChanged','newError','clearedError','numeric','passed'];
const kinds=['input','input_added','input_cleared','formula','formula_added','formula_removed','result'];
const types=['logical','number','text','date','time','blank','error'];
function validateMap(window,plain,full,explanation,a,b){
  const {name,sheet,bounds,cells,target}=window;
  const requested=plain.range.slice(0,plain.range.lastIndexOf('!'));
  assert(requested===name||requested===sheet);
  const summary=Object.fromEntries(metrics.map(k=>[k,0]));
  let last=-1,focus;
  const items=full.items.map(item=>{
    const row=Object.fromEntries(fields.map(k=>[k,item[k]]));
    assert(Object.keys(item).every(k=>fields.includes(k)||detail.includes(k)));
    const {address,kind,earlierType:s,currentType:d,earlier:first,current:second}=item;
    const ref=address.slice(address.lastIndexOf('!')+1),position=cells.indexOf(ref);
    assert(position>last&&address===requested+'!'+ref);
    last=position;
    if(ref===target)focus=item;
    assert(kinds.includes(kind));
    const formula=kind.startsWith('formula');
    assert.equal(item.passed,false);
    assert.equal(item.formulaChanged,formula);
    assert.equal(item.newError,d==='error'&&s!=='error');
    assert.equal(item.clearedError,s==='error'&&d!=='error');
    const numbers=s==='number'&&d==='number';
    assert.equal(item.numeric,numbers&&(kind==='formula'||kind==='result'));
    assert.equal(typeof item.valueChanged,'boolean');
    assert(formula||item.valueChanged);
    for(const [t,v] of [[s,first],[d,second]]){
      assert(types.includes(t));
      if(t==='number')assert(Number.isFinite(v));
      else if(t==='logical')assert.equal(typeof v,'boolean');
      else assert.equal(v,null);
    }
    if(s!==d||numbers||s==='logical')assert.equal(item.valueChanged,s!==d||first!==second);
    if(numbers&&Number.isFinite(second-first))assert(item.difference===second-first);
    else assert(!('difference' in item));
    summary.changed++;
    summary[formula?'formulas':kind==='result'?'results':'inputs']++;
    summary.numeric+=Number(item.numeric);summary.changedValues+=Number(item.valueChanged);
    summary.newErrors+=Number(item.newError);summary.clearedErrors+=Number(item.clearedError);
    return row;
  });
  const savedResults={};
  for(const key of ['earlier','current']){
    const {formulas,matched,close,different,unavailable}=full.savedResults[key];
    assert([formulas,matched,close,different,unavailable].every(count)&&formulas<=cells.length);
    assert.equal(formulas,matched+close+different+unavailable);
    savedResults[key]={formulas,matched,close,different,unavailable};
  }
  const expected={untrustedData:true,basis:'recalculated',range:requested+'!'+bounds,rule:'unchanged',tolerance:0,
    savedResults,requireSaved:false,...summary,checked:25,failed:items.length,passed:25-items.length,
    ok:!items.length,items,total:items.length,next:null};
  assert.deepEqual(plain,expected);
  assert.deepEqual({...full,items},expected);
  const dated=!!(focus&&['date','time'].includes(focus.earlierType)&&focus.earlierType===focus.currentType&&
    ['formula','result'].includes(focus.kind));
  if(explanation){
    assert.equal(explanation.address,requested+'!'+target);
    if(focus){
      if(explanation.resultType){
        assert(dated&&!focus.numeric);
        assert.equal(focus.currentType,explanation.resultType);
        assert.equal(focus.valueChanged,explanation.earlier!==explanation.current);
        assert.equal(focus.earlier,null);assert.equal(focus.current,null);
      }else{
        assert(focus.numeric);
        assert(focus.earlier===explanation.earlier&&focus.current===explanation.current);
      }
    }else assert.equal(explanation.earlier,explanation.current);
  }
  const numeric=!!(focus?.numeric&&focus.valueChanged),calendar=dated&&focus.valueChanged;
  const close=(v,w)=>Math.abs(v-w)<=1e-9*Math.max(1,Math.abs(v),Math.abs(w));
  return {windows:1,...summary,focus:Number(!!focus),focusNumeric:Number(numeric),focusCalendar:Number(calendar),
    focusMatched:Number(numeric&&close(a,focus.earlier)&&close(b,focus.current)),
    explained:Number(!!explanation),explainedChanged:Number(!!explanation&&(numeric||calendar)),
    explainedCalendar:Number(!!explanation&&calendar)};
}
function validateMapTotals(m,pairs,verified,changed){
  for(const k of mapTotals)assert(count(m[k]));
  assert.deepEqual(Object.keys(m).sort(),mapTotals.toSorted());
  assert(m.windows<=pairs&&m.changed<=25*m.windows&&m.focus<=Math.min(m.windows,m.changed));
  assert.equal(m.changed,m.inputs+m.formulas+m.results);
  assert(m.changedValues<=m.changed&&m.changedValues>=m.inputs+m.results);
  assert(m.newErrors+m.clearedErrors<=m.changedValues&&m.numeric<=m.formulas+m.results);
  assert(m.focusMatched<=m.focusNumeric&&m.focusNumeric<=Math.min(m.focus,m.numeric,m.changedValues));
  assert(m.explained<=Math.min(m.windows,verified)&&m.explained>=m.windows+verified-pairs);
  const focusChanges=m.focusCalendar+m.focusNumeric;
  assert(focusChanges<=Math.min(m.focus,m.changedValues));
  assert(m.explainedCalendar<=Math.min(m.focusCalendar,m.explainedChanged));
  assert(m.explainedChanged-m.explainedCalendar<=m.focusNumeric);
  assert(m.explainedChanged<=Math.min(m.explained,focusChanges,changed));
  assert(m.explainedChanged>=m.explained+changed-verified);
  assert(m.explainedChanged>=m.explained+focusChanges-m.windows);
}
export {windowFor,validateMap,validateMapTotals,mapTotals};

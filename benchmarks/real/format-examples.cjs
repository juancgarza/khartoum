// Compare logical rules against independent source XML. x14 records that
// augment a fallback have no priority and must not count as another rule.
'use strict';
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.FORMAT_FILES||path.join(root,'benchmarks/.out/formats'));
const examples=[
  ['bar0','52020fb830d91cb9487531d3a382faea9689ad134653954e022c0f03dc059d98',16],
  ['icon0','a0b601793e31684c86c4c0209228b08561e8fce8179fa367dea0c94ee0885edc',12],
  ['scale0','d2eb40397e139b27e0958dab4c873b13cce3f989011e969e36dfed40ead71e6a',9],
  ['demy0','50cab2c336d881c2b7fe3e331aaef24b20da93f8de8176e34f403ecac8f83b1a',28],
  ['demybar0','ff17b19d24b19930b529896644514f87a9e7f485355ebc676834d8a2283a17df',7],
];
const get=name=>download({
  bar0:'https://cdn.ablebits.com/excel-tutorials-examples/data-bars-excel.xlsx',
  icon0:'https://cdn.ablebits.com/excel-tutorials-examples/icon-sets-excel.xlsx',
  scale0:'https://cdn.ablebits.com/excel-tutorials-examples/color-scales-excel.xlsx',
  demy0:'https://www.exceldemy.com/wp-content/uploads/2023/06/Conditional-Formatting-icon-Sets.xlsx',
  demybar0:'https://www.exceldemy.com/wp-content/uploads/2023/06/Data-bars-in-Excel.xlsx'
}[name]);
function check({encoded,verbose}){
  const input=fromBase64(encoded),files=unpackWorkbook(input);
  const wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml'),cases=[];
  for(const [i,tab] of descendants(wb,'sheet').entries()){
    const xml=xmlPart(files,rels.get(tab.getAttributeNS(nsRel,'id')).target),all=descendants(xml,'cfRule');
    const rules=all.filter(r=>r.hasAttribute('priority')).sort((a,b)=>+attr(b,'priority')-attr(a,'priority'));
    for(const [j,cf] of rules.entries()){
      const block=cf.parentNode,area=attr(block,'sqref')||child(block,'sqref').textContent;
      const kind=attr(cf,'type'),id=firstTag(cf,'id')?.textContent;
      const obj=child(id?all.find(x=>attr(x,'id')===id):cf,kind);
      const limits=childrenNamed(obj,'cfvo').map(x=>[attr(x,'type'),attr(x,'val')||child(x,'f')?.textContent||'',attr(x,'gte')==='0']);
      const custom=childrenNamed(obj,'cfIcon').map(x=>[attr(x,'iconSet'),+attr(x,'iconId')]);
      cases.push({i,j,area:area.split(/\s+/).map(rangeOf),kind,limits,custom,
        family:attr(obj,'iconSet')||'3TrafficLights1',gradient:attr(obj,'gradient')!=='0',border:flag(obj,'border'),
        reverse:flag(obj,'reverse'),direction:attr(obj,'direction')||'context',axis:attr(obj,'axisPosition')||'automatic'});
    }
  }
  function test(bytes){
    loadBook(fromExcel(bytes,'Formatting'));
    const issues=[],signatures=[];
    let hits=0,numbers=0;
    const equal=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
    for(const {i,j,area,kind,limits,custom,family,gradient,border,reverse,direction,axis} of cases){
      if(book.index!==i)switchTo(i);
      const e=current().rules?.[j],r=e?.rule;
      const type={colorScale:'ColorScale',iconSet:'IconSet',dataBar:'DataBar',expression:'Formula',cellIs:'CellIs'}[kind];
      const icon=type==='IconSet',bar=type==='DataBar';
      let ok=r?.type===type&&equal(conditionalAreas(e),area);
      if(!ok){issues.push([i,j,'range or type']);continue}
      if(icon)ok&&=r.family===family&&r.reverse===reverse&&equal((r.custom||[]).map(x=>[x.family,x.index]),custom);
      if(bar)ok&&=r.direction===direction&&r.axis===axis&&r.is_gradient===gradient&&r.border===border;
      const actual=conditionLimits(r);
      ok&&=actual.length===limits.length&&limits.every(([tag,value,strict],k)=>{
        const v=actual[k],key=tag.charAt(0).toUpperCase()+tag.slice(1);
        const same=typeof v==='string'?v===key:v.Formula?v.Formula===value&&(v.unit||'Formula')===key:v[key]===+value;
        return same&&!!r.thresholds?.[k].is_strict===strict;
      });
      const marks=[];
      if(limits.length){
        const stats=ruleStats(e);
        for(const n of stats.numbers){
          const mark=bar?conditionalBar(r,stats,n):icon?symbolFor(r,stats,n):r.thresholds.map(t=>[thresholdValue(t.cfvo,stats),t.color]);
          if(/NaN|Infinity/.test(JSON.stringify(mark)))ok=false;
          if(icon&&mark.family!=='NoIcons'&&!conditionalIcon(mark))ok=false;
          marks.push(mark);numbers++;
        }
      }
      signatures.push(JSON.stringify([r,marks]).replace(/#[0-9a-f]{6}/gi,c=>c.toUpperCase()));
      if(ok)hits++;else issues.push([i,j,kind,limits,actual]);
    }
    return {hits,numbers,signatures,issues,count:book.sheets.reduce((n,s)=>n+(s.rules?.length||0),0)};
  }
  const a=test(input),b=test(excelBytes());
  const changed=a.signatures.flatMap((v,i)=>v===b.signatures[i]?[]:[i]);
  return {cases:cases.length,matched:a.hits,reopened:b.hits,numbers:a.numbers,
    stable:a.count===cases.length&&b.count===a.count&&a.hits===b.hits&&!changed.length,
    issues:verbose?[...a.issues,...b.issues,...changed.map(i=>['changed',i,a.signatures[i]?.slice(0,340),b.signatures[i]?.slice(0,340)])]:[]};
}
function verify(name,{issues,...r},n){
  console.log(name,r.matched+'/'+n,'rules,',r.numbers,'numeric marks,',r.reopened,'on reopen',r.stable?'stable':'changed');
  if(issues.length)console.log(JSON.stringify(issues));
  assert.equal(r.cases,n);return r;
}
runExamples({suite:'formats',folder,examples,get,check,verify}).catch(err=>{console.error(err);process.exitCode=1});

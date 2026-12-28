// The build injects only aggregate counts and trusted labels. A shared URL
// can select an existing view, measure and row. It cannot supply page text.
(()=>{
  const el=id=>document.getElementById(id);
  const node=(tag,text)=>{
    const out=document.createElement(tag);
    if(text!==undefined)out.textContent=text;
    return out;
  };
  const n=value=>value.toLocaleString('en-US');
  const fraction=(a,b)=>n(a)+' of '+n(b);
  const percent=(a,b)=>{
    if(!b)return '—';
    const value=(a*100/b).toFixed(2);
    if(a<b&&value==='100.00')return '>99.99';
    return a&&value==='0.00'?'<0.01':value;
  };
  const idOf=label=>label.toLowerCase().replace(/[^a-z0-9]+/g,'-');
  const root='https://khartoum.jcgarzar.workers.dev/';
  const source='https://github.com/juancgarza/khartoum/blob/main/benchmarks/';
  const {formulas:g,archive:w,pairs:p,investigation:i,fixes}=reportData;
  const {open,spills,copies,excluded}=w;
  const a=p.target, runs=i.complete+i.limited;
  const statuses=[
    {label:'Complete',books:i.complete},{label:'Limited',books:i.limited},
    {label:'Blocked',books:i.blocked},{label:'Failed',books:i.failures}
  ];
  const share=(label,a,b)=>[a,b,label];
  const rows=(d,project)=>[...d.items.map(r=>[r.label,...project(r)]),['Total',...project(d.total)]];
  const views={
    formulas:{
      title:'Excel cases',file:'grid',protocol:'excel-formula-replay-with-grid',
      scope:'GRID · Excel 16.0',question:'How often did results match Excel?',
      trial:['spills','Inspect a spill'],
      chart:'Test sources',modes:['Differences','Scored'],
      units:['Scored cases that did not match','Cases after exclusions'],
      note:'These are the sources of the tests. Every comparison uses the same Excel build.',
      list:()=>g.items,bar:(r,m)=>m?r.counted:r.counted-r.pass,
      summary(r=g.total){
        return {
          ratio:share('scored cases matched Excel.',r.pass,r.counted),
          stats:[['Other results',r.counted-r.pass],['Skipped',r.skip],['Files',r.files]]
        };
      },
      notes:[
        'Khartoum cleared the cached answers and recalculated each file in a fresh offline browser. GRID checked types, numbers, text and spill dimensions against its saved observations from Excel for Windows, build 20527, in US English and UTC.',
        'Each scored case counts once. Across all sources, '+n(g.total.fail)+' differed, '+n(g.total.unsupported)+' were unsupported and '+n(g.total.error)+' had a load or evaluation error. GRID skipped '+fraction(g.total.skip,g.total.cases)+' cases. Skipped cases do not enter the rate.',
        'These cases test specific inputs. A match here can’t guarantee the same result for every argument, workbook or version of Excel.'
      ],
      table(){
        return [['Source','Files','Cases','Skipped','Scored','Matched','Different','Unsupported','Errors'],
          ...rows(g,r=>[r.files,r.cases,r.skip,r.counted,r.pass,r.fail,r.unsupported,r.error])];
      }
    },
    workbooks:{
      title:'Workbooks',file:'corpus',protocol:'all-5455-distinct-spreadsheetbench-workbooks',
      scope:'SpreadsheetBench',question:'Did the saved answers hold up?',
      trial:['sources','Check links'],
      chart:'Workbook groups',modes:['Cells','Files'],
      units:['Formula results without a match','Files without a full match'],
      note:'Groups use external workbook links and direct calls to volatile functions. “Both” files contain the two features.',
      list:()=>w.items,bar:(r,m)=>m?r.withAnswers-r.allMatched:r.checked-r.matched,
      summary(r=w.total,m){
        return m?{
          ratio:share('files with saved answers matched throughout.',r.allMatched,r.withAnswers),
          stats:[['Other files',r.withAnswers-r.allMatched],['All exact',r.allExact],['No answers',r.files-r.withAnswers]]
        }:{
          ratio:share('formula results agreed with their saved values.',r.matched,r.checked),
          stats:[['Other results',r.checked-r.matched],['Exact',r.exact],['Files',r.files]]
        };
      },
      notes:[
        'We opened '+fraction(open.load,w.total.files)+' distinct files and recalculated '+n(open.calculated)+'. '+n(open.withWarnings)+' raised import warnings. The reference is the saved file, which may be stale. We excluded '+n(excluded.missing)+' results without usable answers and '+n(excluded.volatile)+' direct volatile calls.',
        'Equal error codes count as matches. Numbers match within 10⁻⁹ times the largest of 1 and the two magnitudes. '+n(w.total.untested)+' untested answers remain in the denominator. For '+fraction(spills.matched,spills.checked)+' spill errors the engine matched the modern metadata. The score keeps the legacy fallback from the file.',
        'After export, '+n(copies.files)+' files reopened in Khartoum. '+n(copies.stable)+' preserved sheet order, formula text and positions, array dimensions and results within tolerance. Import warnings and Excel layout still need review.'
      ],
      table(){
        return [['Group','Files','Compared','Exact','Matched','Untested','Scorable files','All match','All exact'],
          ...rows(w,r=>[r.files,r.checked,r.exact,r.matched,r.untested,r.withAnswers,r.allMatched,r.allExact])];
      }
    },
    pairs:{
      title:'File pairs',file:'changes',protocol:'paired-workbook-explanations-and-change-maps',
      scope:'Related workbooks',question:'Could we explain the change?',
      trial:['encore','Trace a shortfall'],
      chart:'Pair types',modes:['Explained','Saved values'],
      units:['Verified explanations per pair','Both saved values matched per change'],
      proportions:true,
      note:'Inputs and Answers pair variants of one task. Input to answer pairs the two files from the same variant.',
      list:()=>p.items,bar:(r,m)=>m?r.bothChanged:r.verified,
      summary(r=p.total,m){
        return m?{
          ratio:share('verified changes agreed with both saved values.',r.bothChanged,r.changed),
          stats:[['Other changes',r.changed-r.bothChanged],['Verified',r.verified],['All pairs',r.pairs]]
        }:{
          ratio:share('file pairs had a verified explanation.',r.verified,r.pairs),
          stats:[['Stopped',r.pairs-r.verified],['Changed',r.changed],['Revisions',r.revised]]
        };
      },
      notes:[
        'For each pair we chose the first shared numeric formula position with a different saved result. We recalculated both files and independently checked every permitted order of the changes. Some files appear in several pairs.',
        '“Changed” counts verified pairs that still differed after recalculation. “Revisions” counts verified comparisons that included a formula change. A verified explanation can disagree with the stored answers. These related files need not be successive edits.',
        'In a separate test, '+fraction(a.proposed,a.attempted)+' eligible cases produced a plan to reach or cross the earlier result while keeping the current formula or replacement. '+n(a.single)+' plans needed one edit. We ran '+n(a.checks)+' checks on copies.'
      ],
      table(){
        return [['Pair type','Pairs','Verified','Stopped','Changed','Both matched','Changed and both matched','Revisions'],
          ...rows(p,r=>[r.pairs,r.verified,r.pairs-r.verified,r.changed,r.both,r.bothChanged,r.revised])];
      }
    },
    investigate:{
      title:'Investigate',file:'corpus',protocol:'all-5455-distinct-spreadsheetbench-workbooks',
      scope:'Read-only investigation',question:'Where did the agent look first?',
      trial:['investigate','Trace 13 errors'],
      chart:'Investigations',modes:['First lead','Status'],
      units:['Complete and limited runs','All workbooks'],
      note:'A lead is a starting point. A complete run can miss problems, and a limited run can end with no lead.',
      list:m=>m?statuses:i.leads,bar:r=>r.books,
      summary(r,m){
        const noLead=i.leads.find(x=>x.label==='No lead').books;
        const ratio=r?share(m?'files had this review status.':'started reviews fell in this category.',r.books,m?i.files:runs)
          :m?share('files had a complete investigation.',i.complete,i.files)
          :share('started reviews returned a first lead.',runs-noLead,runs);
        return {ratio,stats:[['Complete',i.complete],['Limited',i.limited],['Blocked',i.blocked]]};
      },
      notes:[
        'The local agent chose up to eight read-only steps per workbook. We gave it no target or replacement values. Across '+n(i.files)+' files, it took '+n(i.steps)+' steps. We checked counts against direct scans and required evidence for each lead.',
        'First leads count only runs that started. Status includes '+n(i.blocked)+' blocked runs and '+n(i.failures)+' failures. '+n(i.noLeadComplete)+' complete runs found no lead in visible results. An empty result does not guarantee a clean workbook.',
        'Separately, we checked 20 date and language combinations in '+n(i.dates.files)+' eligible files. The agent chose to test '+n(i.calendar.tried)+' and found '+fraction(i.calendar.suggested,i.dates.suggested)+' suggestions from the full search.'
      ],
      table(){
        return [['Measure','Files'],...i.leads.map(r=>['Lead · '+r.label,r.books]),
          ...statuses.map(r=>['Status · '+r.label,r.books]),['Total',i.files]];
      }
    },
    recovery:{
      title:'Recovery',file:'recovery',protocol:'recover-one-altered-input',
      scope:'Controlled mistakes',question:'Could the agent restore one input?',
      trial:['investigate','Try a recovery'],
      chart:'Test outcomes',modes:['All changes','Silent only'],
      units:['Exact plans per copy','Exact plans per silent change'],
      proportions:true,
      note:'Select a group to see its controls. Matching originals passed the initial checks. Other originals had issues or incomplete checks.',
      list:()=>fixes,bar:(r,m)=>m?r.silentExact:r.exact,
      summary(r=fixes[0],m){
        return {ratio:m?share('silent changes had an exact recovery plan.',r.silentExact,r.silent)
          :share('altered copies had an exact recovery plan.',r.exact,r.books),
          stats:m?[['Silent changes',r.silent],['Unrestored',r.silent-r.silentExact],['All copies',r.books]]
            :[['Right cell first',r.first],['Wrong plan',r.wrong],['No plan',r.books-r.exact-r.wrong]],
          detail:'Across the full group, '+fraction(r.controlProposal,r.control)+' completed control trials produced a plan with the correct value withheld.'};
      },
      notes:[
        'We changed one shared numeric input to zero in each selected copy. The agent first looked for the issue without being told the address. We then supplied two checkpoints and three candidate values, including the original. The order varied by case.',
        'A recovery must restore the original value in the right cell, satisfy both checks, clear visible errors and match every comparable visible saved result. Silent changes differed from saved values without producing a visible error.',
        'Controls offered only decoys. A plan in a control is a false proposal. The tests checked previews on copies and left the originals untouched. These tasks cover a single controlled mistake with supplied candidates.'
      ],
      table(){
        return [['Originals','Copies','First lead correct','Restored','Wrong','Silent','Silent restored','Controls','Control plans','Checks'],
          ...fixes.map(r=>[r.label,r.books,r.first,r.exact,r.wrong,r.silent,r.silentExact,r.control,r.controlProposal,r.checks])];
      }
    }
  };

  const nav=Array.from(el('views').children);
  const inputs=el('mode'),chart=el('chart'),summary=el('summary');
  const finder=functionFinder({el,node,n,fraction,percent,formulas:g,download,copy});
  let state;
  function route(){
    const [view,metric,group]=location.hash.slice(1).split('/');
    const key=Object.hasOwn(views,view)?view:'formulas';
    const test=views[key];
    const mode=metric===idOf(test.modes[1])?1:0;
    const items=test.list(mode);
    const fn=view==='formulas'&&metric==='function';
    const row=fn?undefined:items.find(r=>idOf(r.label)===group);
    const target=view==='formulas'&&!group&&['file','find'].includes(metric)?metric:null;
    return {key,test,mode,items,row,name:fn?group:undefined,target};
  }
  function link(mode,row){
    let hash='#'+state.key;
    if(mode||row)hash+='/'+idOf(state.test.modes[mode]);
    if(row)hash+='/'+idOf(row.label);
    return hash;
  }
  function setMode(mode){
    const next=state.test.list(mode);
    location.hash=link(mode,next.includes(state.row)?state.row:null);
  }
  function select(row){
    location.hash=link(state.mode,state.row===row?null:row);
  }
  function reading({test,row,mode}){
    const data=test.summary(row,mode);
    const [count,total,unit]=data.ratio;
    el('eyebrow').textContent=row?row.label:test.scope;
    el('question').textContent=test.question;
    const value=percent(count,total);
    el('rate').replaceChildren(value);
    if(total)el('rate').append(node('span','%'));
    el('outcome').replaceChildren(node('strong',fraction(count,total)),' '+unit);
    el('stats').replaceChildren(...data.stats.map(([title,num])=>{
      const group=node('div');
      group.append(node('dt',title),node('dd',n(num)));
      return group;
    }));
    summary.querySelector('.detail')?.remove();
    if(data.detail){
      const line=node('p',data.detail);
      line.className='detail';
      summary.append(line);
    }
    el('try').textContent=test.trial[1]+' ↗';
    el('try').href=root+'?try='+test.trial[0];
  }
  function plot({test,mode,items,row,key}){
    el('graph').textContent=test.chart;
    el('unit').textContent=test.units[mode];
    el('caption').textContent=test.note;
    el('reset').hidden=!row;
    const focused=document.activeElement;
    const focusMode=inputs.contains(focused);
    const focusRow=chart.contains(focused)?focused.dataset.id:null;
    inputs.replaceChildren(...test.modes.map((title,index)=>{
      const button=node('button',title);
      button.type='button';
      button.setAttribute('aria-pressed',String(mode===index));
      button.onclick=()=>setMode(index);
      return button;
    }));
    // Use a fixed 0–100% scale for proportions. Counts share a zero and the
    // largest count in this view. Always give the underlying numbers.
    const entries=items.map(item=>{
      const {ratio}=test.summary(item,mode);
      return {item,num:test.bar(item,mode),ratio};
    });
    if(key==='formulas')entries.sort((a,b)=>b.num-a.num);
    const max=Math.max(1,...entries.map(entry=>entry.num));
    chart.replaceChildren(...entries.map(({item,num,ratio:[count,total,unit]})=>{
      const button=node('button');
      button.className='bar';
      button.type='button';
      button.dataset.id=idOf(item.label);
      button.setAttribute('aria-pressed',String(item===row));
      const track=node('span');
      track.className='track';
      track.setAttribute('aria-hidden','true');
      const fill=node('span');
      const width=test.proportions?(total?count/total:0):num/max;
      fill.style.width=width*100+'%';
      track.append(fill);
      const label=test.proportions?n(count)+' / '+n(total):n(num);
      const ratioLabel=total?percent(count,total)+'%':'No eligible cases';
      button.append(node('span',item.label),track,node('strong',label));
      const text=fraction(count,total)+' '+unit;
      button.setAttribute('aria-label',item.label+'. '+(test.proportions?'':test.units[mode]+' '+n(num)+'. ')+text);
      if(item===row){
        const detail=node('span',ratioLabel+' · '+text);
        detail.className='row-detail';
        button.append(detail);
      }
      button.onclick=()=>select(item);
      return button;
    }));
    chart.classList.toggle('short',items.length<=4);
    if(focusMode)inputs.children[mode].focus({preventScroll:true});
    if(focusRow){
      const target=Array.from(chart.children).find(b=>b.dataset.id===focusRow);
      target?.focus({preventScroll:true});
    }
  }
  function linkReview(){
    const {files,withInputs,withPreview,matches:c,gained,equal,fewer,lost,mixedGains,fullyMatched}=w.sources;
    el('source-scope').textContent='Of '+n(files)+' files with external workbook parts, '+n(withInputs)+
      ' contained saved inputs. Khartoum could preview the change in '+n(withPreview)+' files. '+
      'We could compare saved answers in '+n(c.files)+' of those previews.';
    el('source-files').replaceChildren(
      node('strong',n(gained)+' previews had more matches, '+n(equal)+' had the same count and '+n(fewer)+' had fewer.'),
      ' Even among the '+n(gained)+' gains, '+n(mixedGains)+' lost at least one match.');
    el('compare-label').textContent='Matches across '+n(c.checked)+' results';
    const bars=[['Original calculation',c.before],['With saved inputs',c.after]];
    el('source-bars').replaceChildren(...bars.map(([label,value])=>{
      const part=node('div'),track=node('span'),fill=node('span');
      track.className='track';
      track.setAttribute('aria-hidden','true');
      fill.style.width=(c.checked?100*value/c.checked:0)+'%';
      track.append(fill);
      part.append(node('span',label),node('strong',n(value)+(c.checked?' · '+percent(value,c.checked)+'%':'')),track);
      return part;
    }));
    el('source-effect').textContent=n(c.improved)+' gained a match and '+n(c.regressed)+' lost one. '+
      n(c.changedMismatches)+' changed but still differed, including '+n(c.savedErrorsToValues)+' saved errors that became values.';
    el('source-limits').textContent='Both bars use the same cells. The preview reads only values stored inside the workbook. '+
      'Those values may be incomplete or out of date. The chart above keeps the original results for every group.';
    el('source-csv').onclick=()=>download('link-previews',[
      ['External files','With inputs','Previews','With answers','Compared','Before','After','Gained','Lost','Changed without match','Errors to values',
        'Files with more matches','Files with equal counts','Files with fewer matches','Files losing any match',
        'Files gaining overall but losing a match','Files matching all answers'],
      [files,withInputs,withPreview,c.files,c.checked,c.before,c.after,c.improved,c.regressed,c.changedMismatches,c.savedErrorsToValues,
        gained,equal,fewer,lost,mixedGains,fullyMatched]
    ]);
  }
  function table({test,row}){
    const data=test.table();
    const grid=document.querySelector('table');
    grid.replaceChildren();
    grid.createCaption().textContent=test.title+' · '+reportData.asOf;
    const head=grid.createTHead(),body=grid.createTBody();
    data.forEach((record,j)=>{
      const tr=(j?body:head).insertRow();
      if(row&&(record[0]===row.label||record[0]==='Lead · '+row.label||record[0]==='Status · '+row.label))tr.className='highlight';
      record.forEach((cell,k)=>{
        const td=node(j&&k?'td':'th',typeof cell==='number'?n(cell):cell);
        if(!j||!k)td.scope=j?'row':'col';
        tr.append(td);
      });
    });
    el('subject').textContent=' / '+test.title;
  }
  const timers=new WeakMap();
  function render(){
    el('copied').replaceChildren();
    state=route();
    const {test,key}=state;
    document.title=test.title+' · Compatibility report · Khartoum';
    nav.forEach(a=>{
      if(a.hash==='#'+key)a.setAttribute('aria-current','page');
      else a.removeAttribute('aria-current');
    });
    reading(state);
    plot(state);
    el('notes').replaceChildren(...test.notes.map(note=>node('p',note)));
    el('receipt').href=(el('receipt').dataset.folder||source+'results/')+test.file+'.json';
    el('protocol').href=source+'real/README.md#'+test.protocol;
    table(state);
    finder(key,state.name,state.target);
    el('link-review').hidden=key!=='workbooks';
  }
  function copyFallback(url,target){
    const input=node('input');
    input.readOnly=true;
    input.value=url;
    input.setAttribute('aria-label','Link to this view');
    target.replaceChildren(input);
    input.focus();
    input.select();
  }
  chart.onkeydown=event=>{
    if(!['ArrowDown','ArrowUp','Home','End'].includes(event.key))return;
    const buttons=Array.from(chart.children);
    const current=buttons.indexOf(event.target);
    if(current<0)return;
    event.preventDefault();
    const next={ArrowDown:current+1,ArrowUp:current-1,Home:0,End:buttons.length-1};
    buttons[(next[event.key]+buttons.length)%buttons.length].focus();
  };
  async function copy(hash,target,valid){
    const url=root+'compatibility/'+hash;
    clearTimeout(timers.get(target));
    try{
      await navigator.clipboard.writeText(url);
      if(!valid())return;
      target.textContent='Link copied';
      timers.set(target,setTimeout(()=>target.replaceChildren(),3000));
    }catch{
      if(valid())copyFallback(url,target);
    }
  }
  el('share').onclick=()=>{
    const hash=link(state.mode,state.row);
    copy(hash,el('copied'),()=>hash===link(state.mode,state.row));
  };
  function download(name,rows){
    const csv=rows.map(r=>r.map(v=>typeof v==='number'?String(v):'"'+v.replaceAll('"','""')+'"').join(',')).join('\r\n')+'\r\n';
    const url=URL.createObjectURL(new Blob(['\ufeff',csv],{type:'text/csv;charset=utf-8'}));
    const a=node('a');
    a.href=url;
    a.download='Khartoum-'+name+'-'+reportData.asOf+'.csv';
    a.click();
    setTimeout(()=>URL.revokeObjectURL(url),10000);
  }
  el('csv').onclick=()=>download(state.key,state.test.table());
  el('reset').onclick=()=>{
    select(null);
    chart.firstElementChild.focus({preventScroll:true});
  };
  el('print').onclick=()=>window.print();
  let wasOpen;
  addEventListener('beforeprint',()=>{wasOpen=el('counts').open;el('counts').open=true});
  addEventListener('afterprint',()=>{el('counts').open=wasOpen});
  document.querySelector('.skip').onclick=e=>{
    e.preventDefault();
    el('counts').open=true;
    el('counts').querySelector('summary').focus();
  };
  linkReview();
  addEventListener('hashchange',render);
  render();
})();

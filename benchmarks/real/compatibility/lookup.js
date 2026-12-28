// The text field stays local. Only names from the published index are ever
// written to a link. The lookup always combines all eight test sources.
function functionFinder({el,node,n,fraction,percent,formulas,download,copy}){
  const {items,rest}=formulas.index;
  const byName=new Map(items.map(row=>[row.name,row]));
  const examples=['XLOOKUP','BESSELI','FILTER','SUM','RAND','JOIN'].map(k=>byName.get(k));
  const labels={Blood:'Blood engine',Both:'Blood + helper',Helper:'Sheet helper',Unlisted:'Outside the picker'};
  const search=el('function'),matches=el('matches'),status=el('function-status');
  const url=row=>'#formulas/function/'+row.name;
  const listed=items.filter(r=>r.status!=='Unlisted');
  const scored=listed.filter(r=>r.counted>0);
  const complete=scored.filter(r=>r.pass===r.counted);
  const extra=items.filter(r=>r.status==='Unlisted').map(r=>r.name);
  el('breadth').textContent='The worksheet offers '+n(listed.length)+' names. '+n(complete.length)+
    ' matched every scored case, '+n(scored.length-complete.length)+' had differences and '+n(listed.length-scored.length)+
    ' had no scores.'+(extra.length?' The index also includes '+extra.join(', ')+' from GRID, outside the worksheet picker.':'');
  const weight=byName.get('ROMAN').counted+byName.get('ARABIC').counted;
  el('weight').textContent='Each case counts once under the first name GRID lists. ROMAN and ARABIC alone account for '+
    fraction(weight,formulas.total.counted)+' scored cases ('+percent(weight,formulas.total.counted)+'%). '+
    'A name in the worksheet picker can have zero tests. The two group rows in the full index cover other names and cases with no function listed.';
  let current,inventory=null;
  function result(row){
    current=row;
    status.replaceChildren();
    el('function-copy').hidden=!row;
    const use=el('book-occurrences'),count=row&&inventory?.known.get(row.name);
    use.hidden=!count;
    use.textContent=count?'In this file · '+n(count)+(count===1?' formula definition':' formula definitions'):'';
    el('function-name').textContent=row?.name||'No match';
    el('registry').textContent=row?labels[row.status]:'';
    el('function-counts').replaceChildren();
    el('multiple').textContent='';
    el('reasons').replaceChildren();
    const outcome=el('function-match');
    if(!row){
      outcome.textContent=inventory?'Change the filter or clear the file to search every name.':
        coverage.selectedIndex?'Try All names or change your search.':'Try a function name like SUM or XLOOKUP.';
      return;
    }
    if(!row.cases)outcome.textContent='No GRID case listed this name first. There is no match rate.';
    else if(!row.counted)outcome.textContent='No scored cases. GRID skipped every case for this name.';
    else outcome.replaceChildren(node('strong',fraction(row.pass,row.counted)),' scored cases matched Excel ',
      node('span','('+percent(row.pass,row.counted)+'%).'));
    for(const [title,count] of [['Cases',row.cases],['Skipped',row.skip],['Other results',row.counted-row.pass]]){
      const group=node('div');
      group.append(node('dt',title),node('dd',n(count)));
      el('function-counts').append(group);
    }
    for(const [label,count] of [...row.log,['Unsupported',row.unsupported],['Calculation failed',row.error]]){
      if(!count)continue;
      const line=node('p');
      line.append(node('span',label),node('b',n(count)));
      el('reasons').append(line);
    }
    if(row.multiple)el('multiple').textContent=n(row.multiple)+(row.multiple===1?' case lists':' cases list')+
      ' more than one function. Any call can affect the result.';
  }
  const coverage=el('coverage'),pageSize=6;
  const delta=r=>r.counted-r.pass;
  const initial=[...examples,...items.filter(r=>!examples.includes(r))];
  let groups,start=0,pending;
  function filters(file){
    inventory=file;
    const frequency=r=>file.known.get(r.name);
    const subset=file?items.filter(r=>frequency(r)).sort((a,b)=>frequency(b)-frequency(a)):items;
    groups=[
      [file?'In this file':'All names',file?subset:initial],
      ['Differences',subset.filter(r=>delta(r)>0).sort((a,b)=>delta(b)-delta(a))],
      ['All scored matched',subset.filter(r=>r.counted&&r.counted===r.pass)],
      ['No scores',subset.filter(r=>!r.counted)],
      ['With skips',subset.filter(r=>r.skip).sort((a,b)=>b.skip-a.skip)]
    ];
    coverage.replaceChildren();
    for(const [label,rows] of groups)coverage.add(node('option',label+' ('+n(rows.length)+')'));
    coverage.selectedIndex=0;
    search.placeholder=file?'Filter functions':'Search '+n(items.length)+' names';
    el('paste-help').hidden=!!file;
    el('function-csv').textContent=file?'Download file counts ↓':'Download all function counts ↓';
    el('function-csv').hidden=!subset.length;
  }
  filters(null);
  const closeFile=fileFinder({el,node,n,byName,update(file){
    filters(file);pending=null;start=0;search.value='';show();
  }});
  function choose(row){
    const hash=url(row);
    if(location.hash===hash){show(row);return}
    pending=row;
    location.hash=hash;
  }
  const callSummary=el('call-summary');
  function inFormula(raw,base){
    callSummary.hidden=false;
    if(raw.length>8192){
      callSummary.textContent='Use up to 8,192 characters. Try a shorter part of the formula.';
      return [];
    }
    const calls=worksheetScan.calls(raw,byName);
    if(!calls.length){
      callSummary.textContent='No function names found. Try a formula such as =SUM(A1:A3).';
      return [];
    }
    const known=calls.map(k=>byName.get(k)).filter(Boolean);
    const outside=calls.filter(k=>!byName.has(k));
    const full=known.filter(r=>r.counted&&r.counted===r.pass).length;
    const gaps=known.filter(r=>r.counted>r.pass).length;
    const stats=[n(calls.length)+(calls.length===1?' distinct name':' distinct names')];
    if(full)stats.push(n(full)+' matched every scored case');
    if(gaps)stats.push(n(gaps)+' had differences');
    if(known.length>full+gaps)stats.push(n(known.length-full-gaps)+' had no scores');
    if(outside.length)stats.push(n(outside.length)+' outside the index');
    callSummary.replaceChildren(node('p',stats.join(' · ')));
    if(outside.length){
      const line=node('p','Unlisted names include ');
      for(const [i,key] of outside.slice(0,4).entries()){
        if(i)line.append(', ');
        line.append(node('bdi',key.length>40?key.slice(0,40)+'…':key));
      }
      callSummary.append(line);
    }
    const allowed=new Set(base);
    const visible=known.filter(r=>allowed.has(r));
    if(visible.length>1)callSummary.append(node('p','Counts show matched / scored cases.'));
    return visible;
  }
  function show(selected){
    const raw=search.value.length>8192?search.value:search.value.trim();
    const query=raw.toUpperCase().replace(/^=\s*/,'').replace(/^@\s*/,'')
      .replace(/^_XLFN\./,'').replace(/^_XLWS\./,'');
    const base=groups[coverage.selectedIndex][1];
    callSummary.replaceChildren();
    callSummary.hidden=true;
    // Keep the order of calls in a pasted formula. For a single search term
    // prefer exact names, then prefixes, then names containing the query.
    const rank=r=>r.name===query?0:r.name.startsWith(query)?1:2;
    const all=!inventory&&(raw.includes('(')||raw.length>8192)?inFormula(raw,base):query?base.filter(r=>r.name.includes(query)).sort((a,b)=>
      rank(a)-rank(b)||a.name.localeCompare(b.name,'en')):base;
    const page=all.slice(start,start+pageSize);
    el('paste-demo').hidden=!!raw;
    el('previous').disabled=!start;
    el('next').disabled=start+pageSize>=all.length;
    el('suggestions').textContent=all.length>1?(start+1)+'–'+(start+page.length)+' / '+n(all.length):
      all.length?'1 name':'No matches';
    const best=page.includes(selected)?selected:page[0];
    const focused=matches.contains(document.activeElement);
    matches.replaceChildren(...page.map(row=>{
      const button=node('button',row.name);
      button.type='button';
      if(inventory){
        const total=inventory.known.get(row.name);
        const label=n(total)+(total===1?' definition':' definitions');
        button.dataset.score=label;
        if(row.counted>row.pass)button.dataset.gap='';
        button.setAttribute('aria-label',row.name+' · '+label);
      }else if(!callSummary.hidden&&all.length>1){
        button.dataset.score=row.counted?n(row.pass)+'/'+n(row.counted):'Unscored';
        if(row.counted>row.pass)button.dataset.gap='';
        button.setAttribute('aria-label',row.name+' · '+(row.counted?fraction(row.pass,row.counted)+' matched':'Unscored'));
      }
      button.setAttribute('aria-pressed',String(row===best));
      button.onclick=()=>choose(row);
      return button;
    }));
    if(focused)matches.querySelector('[aria-pressed=true]')?.focus({preventScroll:true});
    result(best);
  }
  search.oninput=coverage.onchange=()=>{start=0;show()};
  el('paste-demo').onclick=()=>{
    start=0;coverage.selectedIndex=0;
    search.value='=IFERROR(SORT(FILTER(A2:C20,C2:C20>0)),"No sales")';
    show();search.focus({preventScroll:true});search.select();
  };
  el('previous').onclick=()=>{start-=pageSize;show()};
  el('next').onclick=()=>{start+=pageSize;show()};
  search.onkeydown=e=>{
    if(e.isComposing)return;
    if(e.key==='Enter'&&current){e.preventDefault();choose(current)}
    if(e.key==='ArrowDown'&&matches.firstElementChild){e.preventDefault();matches.firstElementChild.focus()}
    if(e.key==='Escape'){e.preventDefault();search.value='';start=0;show()}
  };
  matches.onkeydown=e=>{
    const next={ArrowDown:1,ArrowRight:1,ArrowUp:-1,ArrowLeft:-1};
    if(e.key==='Escape'){search.focus();return}
    if(!Object.hasOwn(next,e.key))return;
    e.preventDefault();
    const buttons=Array.from(matches.children);
    const index=buttons.indexOf(e.target)+next[e.key];
    buttons[(index+buttons.length)%buttons.length].focus();
  };
  el('jump').onclick=()=>{el('lookup').scrollIntoView();search.focus({preventScroll:true});search.select()};
  el('function-copy').onclick=()=>{
    const selected=current;
    if(selected)copy(url(selected),status,()=>selected===current);
  };
  el('function-csv').onclick=()=>inventory?download('file-functions',[
    ['Name','Definitions in file','Registry','GRID scored','GRID matched','GRID other','GRID skipped'],
    ...groups[0][1].map(r=>[r.name,inventory.known.get(r.name),r.status,r.counted,r.pass,r.counted-r.pass,r.skip])
  ]):download('functions',[
    ['Name','Registry','Cases','Skipped','Scored','Matched','Other','Multiple'],
    ...[...items,...rest].map(r=>[r.name,r.status||'Group',r.cases,r.skip,r.counted,r.pass,r.counted-r.pass,r.multiple])
  ]);
  return (key,name,target)=>{
    el('lookup').hidden=el('jump').hidden=key!=='formulas';
    if(key!=='formulas'){closeFile();pending=null;return}
    const row=byName.get(name?.toUpperCase());
    if(!row||row!==pending){
      closeFile();
      start=0;
      coverage.selectedIndex=0;
      search.value=row?.name||'';
    }
    pending=null;
    show(row);
    if(target==='file'){
      el('book-panel').open=true;
      el('lookup').scrollIntoView();
      el('book-choose').focus({preventScroll:true});
    }else if(target==='find'){
      el('lookup').scrollIntoView();
      search.focus({preventScroll:true});
    }else if(row){
      document.title=row.name+' · Excel cases · Khartoum';
      const focus=inventory&&matchMedia('(max-width: 780px)').matches?el('function-result'):el('lookup');
      focus.scrollIntoView({block:'nearest'});
    }
  };
}

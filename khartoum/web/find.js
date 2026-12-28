"use strict";
// A tilde quotes Excel's wildcard characters. For a wildcard search, each
// position stores the furthest match of the remaining pattern. This avoids
// interpreting a worksheet search as an arbitrary regular expression.
function cellMatcher(query,{whole,match,wildcards}){
  const literal=pattern=>{
    const escaped=pattern.replace(/[.*+?^$(){}|[\]\\]/g,'\\$&');
    const re=new RegExp(whole?'^(?:'+escaped+')$':escaped,match?'gu':'giu');
    return {test(text){re.lastIndex=0;return re.test(text)},replace(text,value){return text.replace(re,()=>value)}};
  };
  if(!wildcards||!/[?*~]/.test(query))return literal(query);
  const one=Symbol(),many=Symbol(),symbols=Array.from(query),tokens=[];
  const fold=s=>match?s:s.toLowerCase();
  for(let j=0;j<symbols.length;j++){
    const c=symbols[j];
    if(c==='~'&&['*','?','~'].includes(symbols[j+1]))tokens.push(symbols[++j]);
    else if(c==='?')tokens.push(one);
    else if(c!=='*')tokens.push(c);
    else if(tokens.at(-1)!==many)tokens.push(many);
  }
  if(!tokens.some(c=>c===one||c===many))return literal(tokens.join(''));
  const minimum=tokens.reduce((n,t)=>n+(t===many?0:1),0);
  function spans(text,first){
    const chars=Array.from(text),n=chars.length;
    if(n<minimum||!n)return [];
    if((n+1)*tokens.length>8000000)throw Error('Shorten this wildcard pattern or choose fewer characters.');
    const s=chars.map(fold);
    let ends=new Int32Array(n+1),temp=new Int32Array(n+1);
    for(let i=0;i<=n;i++)ends[i]=whole&&i!==n?-1:i;
    for(let j=tokens.length-1;j>=0;j--){
      const token=tokens[j];
      if(token===many){
        temp[n]=ends[n];
        for(let i=n-1;i>=0;i--)temp[i]=Math.max(ends[i],temp[i+1]);
      }else{
        temp[n]=-1;
        const check=token===one?one:fold(token);
        for(let i=0;i<n;i++)temp[i]=check===one||s[i]===check?ends[i+1]:-1;
      }
      const prior=ends;ends=temp;temp=prior;
    }
    const regions=[];
    for(let i=0;i<n;){
      if(ends[i]>i){
        regions.push([i,ends[i]]);i=ends[i];if(first)break;
      }else i++;
      if(whole)break;
    }
    return regions;
  }
  return {test:text=>!!spans(text,true).length,replace(text,value){
    let out='',at=0;
    const chars=Array.from(text);
    for(const [from,to] of spans(text,false)){out+=chars.slice(at,from).join('')+value;at=to}
    return out+chars.slice(at).join('');
  }};
}
function matchFormat(style){
  const {locked,hideFormula,choices,...visible}=style;
  return JSON.stringify(Object.fromEntries(Object.keys(visible).sort().map(k=>[k,visible[k]])));
}
let finder;
function findCells(replacing=false){
  if(finder){finder.open(replacing);return}
  const panel=element('div','floating'),query=textInput('Find'),sub=textInput('Replace with'),count=element('small','matches','Type to search');
  panel.id='finder';
  const whole=checkBox('Entire cell'),match=checkBox('Match case'),wild=checkBox('Wildcards',true),all=checkBox('All sheets');
  wild.row.title='Use * for any text, ? for one character and ~ for a literal wildcard.';
  const look=selectInput('Look in',[['values','Values'],['formulas','Formulas'],['notes','Notes'],['comments','Comments']]);
  const order=selectInput('Search order',[['row','By rows'],['column','By columns']]);
  const limit=checkBox('Selection'),style=checkBox('Same format');
  const results=element('div','find-results'),list=element('div','find-list'),rangeText=element('small');
  const show=action('Find All',()=>{results.hidden=false;scan()},'outline');
  const pick=action('Select matches',selectMatches,'primary');
  const hide=button('Hide matches','ChevronUp',()=>{results.hidden=true;query.focus()});
  const back=button('Previous results','ChevronLeft',()=>{page--;display()});
  const more=button('More results','ChevronRight',()=>{page++;display()});
  const pageSize=60;
  let hits=[],index=-1,timer,stale=true,page=0,origin,filter,format;
  results.append(group(rangeText,flexSpace(),back,more,hide),list,pick);results.hidden=true;
  const close=()=>{clearTimeout(timer);panel.remove();finder=null;focusGrid()};
  const replaceRow=group(sub,action('Replace',()=>replace(false),'outline'),action('Replace all',()=>replace(true),'primary'));
  const toggle=button('Show or hide replacement','Replace',()=>{
    replacing=!replacing;if(replacing&&review())look.value='values';
    options();schedule();
  });
  const prev=button('Previous match','ChevronUp',()=>next(-1)),forward=button('Next match','ChevronDown',()=>next(1));
  const top=group(toggle,query,count,prev,forward,button('Close search','X',close));
  const review=()=>look.value==='notes'||look.value==='comments';
  function options(){
    replaceRow.hidden=!replacing||review();
    limit.el.disabled=!origin||all.el.checked;
    limit.row.title=origin?'Search the selection when Find was opened.':'Start with a range to search within the selection.';
    if(limit.el.disabled)limit.el.checked=false;
    style.row.title='Match the cell format used by '+format.label+' when Find was opened.';
  }
  function matcher(){
    return cellMatcher(query.value,{whole:whole.el.checked,match:match.el.checked,wildcards:wild.el.checked});
  }
  function scan(){
    clearTimeout(timer);hits=[];index=-1;page=0;
    if(!query.value&&!style.el.checked){count.textContent='Type to search';stale=false;display();return}
    const search=matcher();
    for(const [i,s] of book.sheets.entries()){
      if(s.hidden||!all.el.checked&&(limit.el.checked?i!==origin.i:i!==book.index))continue;
      const record=(x,y,text,source)=>{
        if(!selectableCell(s,x,y))return;
        if(limit.el.checked&&!filter(x,y))return;
        if(style.el.checked&&matchFormat(s.styles[ref(x,y)]||EMPTY_STYLE)!==format.key)return;
        if(query.value&&(!text||!search.test(text)))return;
        if(hits.length>=blockLimit)throw Error('Narrow this search to fewer than 250,000 matches.');
        hits.push({i,x,y,text,source});
      };
      if(review()){
        const notes=look.value==='notes';
        for(const [id,entry] of Object.entries((notes?s.notes:s.threads)||{})){
          const [x,y]=position(id);
          record(x,y,notes?entry:entry.messages.map(m=>m.text).join('\n'),'');
        }
      }else{
        for(const [x,y,v] of calculated(s)){
          const source=cellSource(x,y,s);
          record(x,y,look.value==='formulas'?source:v,source);
        }
        if(!query.value&&style.el.checked)for(const addr of Object.keys(s.styles)){
          const [x,y]=position(addr);
          if(!model.getCell(i,y+1,x+1))record(x,y,'','');
        }
      }
    }
    hits.sort((a,b)=>a.i-b.i||(order.value==='row'?a.y-b.y||a.x-b.x:a.x-b.x||a.y-b.y));
    index=hits.findIndex(v=>v.i===book.index&&v.x===a.x&&v.y===a.y);
    stale=false;label();display();
  }
  function label(){
    count.textContent=hits.length?(index>=0?index+1+' / '+hits.length:hits.length+' found'):'No matches';
  }
  function display(){
    if(results.hidden)return;
    page=Math.max(0,Math.min(page,Math.ceil(hits.length/pageSize)-1));
    const start=page*pageSize,end=Math.min(hits.length,start+pageSize);
    back.hidden=more.hidden=hits.length<=pageSize;
    back.disabled=page===0;more.disabled=end>=hits.length;
    rangeText.textContent=hits.length?(start+1)+'–'+end+' of '+hits.length:'No matches';
    const target=hits[index]?.i??(hits.some(v=>v.i===book.index)?book.index:hits[0]?.i);
    pick.hidden=target==null;
    pick.textContent=target==null?'Select matches':'Select '+hits.filter(v=>v.i===target).length+' on '+book.sheets[target].name;
    list.replaceChildren();
    for(let j=start;j<end;j++){
      const {i,x,y,text}=hits[j],label=ref(x,y);
      const btn=action('',()=>open(j),'find-match');
      const name=book.sheets[i].name;
      btn.setAttribute('aria-label',name+'!'+label);btn.title=name+'!'+label+' · '+text;
      btn.append(element('span','',name),element('code','',label),element('span','',text||'(blank)'));
      if(j===index)btn.classList.add('current');
      list.append(btn);
    }
  }
  function selectMatches(){
    scan();
    const i=hits[index]?.i??(hits.some(v=>v.i===book.index)?book.index:hits[0]?.i);
    if(i==null)return;
    const cells=new Set(hits.filter(v=>v.i===i).map(v=>selectionKey(v.x,v.y)));
    if(book.index!==i)switchTo(i);
    selectAreas(cells);close();
  }
  function open(j){
    index=j;
    const {i,x,y}=hits[j];
    if(book.index!==i)switchTo(i);
    if(gridState.y.hidden(y)||gridState.x.hidden(x))notice(ref(x,y)+' is hidden. Clear the filter or unhide the cell.');
    select(x,y);query.focus({preventScroll:true});
    page=Math.floor(index/pageSize);label();display();
    if(!results.hidden)list.querySelector('.current')?.scrollIntoView({block:'nearest'});
  }
  function next(direction){
    if(stale)scan();
    if(!hits.length)return;
    open(index===-1?(direction>0?0:hits.length-1):(index+direction+hits.length)%hits.length);
  }
  function replace(every){
    if(!query.value||review())return;
    scan();if(!hits.length)return;
    if(!every&&index<0)return next(1);
    const targets=every?hits:[hits[index]],search=matcher(),edits=[];
    const formulas=look.value==='formulas';
    for(const {i,x,y,source,text} of targets){
      // Never overwrite a formula based on the text of its displayed result.
      if(!source||!formulas&&(inputText(source).startsWith('=')||source!==text&&!(source.startsWith("'")&&source.slice(1)===text)))continue;
      let v=search.replace(text,sub.value);
      if(v&&!formulas&&source.startsWith("'"))v="'"+v;
      if(v!==source)edits.push({i,x,y,v});
    }
    if(edits.length)change(()=>{
      const origin=book.index;
      try{
        for(const {i,x,y,v} of edits){book.index=i;set(x,y,v)}
      }finally{book.index=origin}
    });
    scan();
    notice(edits.length+' cell'+(edits.length===1?'':'s')+' replaced'+(edits.length<targets.length?' · Formula results and formatted values were preserved':''));
    if(!every)next(1);
  }
  function schedule(){
    stale=true;clearTimeout(timer);
    timer=setTimeout(()=>attempt(scan),120);
  }
  const rules=group(match.row,whole.row,wild.row,all.row,limit.row,style.row);
  rules.classList.add('find-rules');
  panel.append(top,replaceRow,group(look,order,show),rules,results);
  panel.setAttribute('aria-label','Find and replace');panel.setAttribute('role','search');
  panel.oninput=e=>{
    if(e.target===sub)return;
    options();schedule();
  };
  panel.onkeydown=e=>{
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();close()}
    if(e.key==='Enter'&&(e.target===query||e.target===sub)){
      e.preventDefault();attempt(()=>e.target===sub?replace(false):next(e.shiftKey?-1:1));
    }
    if(cmdKey(e)&&e.key.toLowerCase()==='a'&&list.contains(e.target)){e.preventDefault();attempt(selectMatches)}
  };
  document.body.append(panel);
  finder={open(show){
    const mask=activeAreas(),bounds=selectionLimits();
    origin=mask||activeBlock()||a.x!==b.x||a.y!==b.y?{i:book.index}:null;
    filter=(x,y)=>mask?mask.cells.has(selectionKey(x,y)):inRect(x,y,bounds);
    format={label:ref(a.x,a.y),key:matchFormat(styleAt(a.x,a.y))};
    limit.el.checked=!!origin&&!all.el.checked;
    replacing=show;if(show&&review())look.value='values';
    options();query.focus();query.select();schedule();
  },close,schedule};
  finder.open(replacing);
}

// The chooser only passes public names and counts to the chart. Cancel a
// pending read if the user chooses another file or leaves the local panel.
function fileFinder({el,node,n,byName,update}){
  const panel=el('book-panel'),picker=el('book-file'),choose=el('book-choose');
  const clear=el('book-clear'),output=el('book-results');
  const errors={
    type:'Choose an .xlsx, .xlsm or .khartoum file.',
    size:'Choose a smaller file. The local limit is 16 MiB.',
    limit:'This file exceeds the local limits. Try fewer sheets, at most 20 MiB of XML per sheet and 32 MiB in total.',
    format:'Could not read the worksheets. Choose an unencrypted Excel file or a Khartoum workbook.'
  };
  const count=(amount,label)=>n(amount)+' '+label+(amount===1?'':'s');
  let reading,loaded=false;
  function reset(){
    reading?.abort();
    reading=null;
    picker.value='';
    clear.hidden=true;
    choose.textContent='Choose a file…';
    output.removeAttribute('aria-busy');
    output.replaceChildren();
    if(loaded){loaded=false;update(null)}
  }
  choose.onclick=()=>picker.click();
  clear.onclick=()=>{reset();choose.focus()};
  panel.ontoggle=()=>{if(!panel.open)reset()};
  picker.onchange=async()=>{
    const file=picker.files?.[0];
    if(!file)return;
    reset();
    const token=reading=new AbortController();
    clear.textContent='Cancel';
    clear.hidden=false;
    output.setAttribute('aria-busy','true');
    output.textContent='Reading stored formulas on this device…';
    const data=await worksheetFiles.inventory(file,byName,token.signal,(sheets,total)=>{
      output.textContent='Reading sheet '+n(Math.max(1,sheets))+'… '+n(total)+' formulas so far.';
    });
    if(token.signal.aborted||!panel.open)return;
    reading=null;
    output.removeAttribute('aria-busy');
    clear.textContent='Clear file';
    if(data.error){
      clear.hidden=true;
      output.textContent=errors[data.error];
      return;
    }
    choose.textContent='Change file…';
    const known=Array.from(data.known.keys(),k=>byName.get(k));
    const gaps=known.filter(r=>r.pass<r.counted).length;
    const empty=known.filter(r=>!r.counted).length;
    const total=count(data.sheets,'worksheet')+(data.hidden?' ('+n(data.hidden)+' hidden)':'')+
      ' · '+count(data.formulas,'formula definition')+' · '+n(data.withCalls)+' with function calls';
    output.replaceChildren(node('strong',total));
    if(!known.length)output.append(node('p',data.unknown?'No names from this file appear in the index.':'No function calls found in the stored cell formulas.'));
    else output.append(node('p',count(known.length,'indexed name')+' · '+n(gaps)+' with differences · '+
      n(empty)+' without scores · '+n(known.length-gaps-empty)+' matched every scored case.'));
    if(data.unknown)output.append(node('p',count(data.unknown,'other name')+' outside the index. We omit those names from the list and CSV.'));
    if(data.shared)output.append(node('p',n(data.shared)+(data.shared===1?' shared copy':' shared copies')+
      ' excluded. Each shared formula counts once.'));
    if(data.empty)output.append(node('p',count(data.empty,'empty formula tag')+' excluded.'));
    if(known.length)output.append(node('p','File counts show definitions using each name. Scores come from GRID. Your formulas have not been tested.'));
    loaded=true;
    update(data);
  };
  return ()=>{reset();panel.open=false};
}

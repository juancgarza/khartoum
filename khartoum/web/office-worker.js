'use strict';
// This function runs in a new worker with just the local SheetJS file codec.
// No worksheet scripts, Wasm memory, saved workbook or network URL is passed
// in. Return only the records the importer can represent. In particular, omit
// VBA projects, macro/dialog sheets, ActiveX and document properties.
function officeConversionWorker(maxSheets){
  const errors={0:'#NULL!',7:'#DIV/0!',15:'#VALUE!',23:'#REF!',29:'#NAME?',36:'#NUM!',42:'#N/A',43:'#GETTING_DATA'};
  const coord=/^[A-Z]{1,3}[1-9]\d{0,6}$/;
  function read(bytes,format){
    const warnings=new Set();
    // Collect generic decoder notices locally, without logging workbook text.
    self.console.warn=self.console.error=()=>warnings.add('Some cell formats or features may be approximated.');
    const wb=XLSX.read(bytes,{type:'array',cellFormula:true,cellNF:true,cellStyles:true,cellText:false,
      cellHTML:false,cellDates:false,bookVBA:false,bookFiles:false,xlfn:true});
    const meta=wb.Workbook||{},sheets=[];
    let cells=0,characters=0;
    if(!wb.SheetNames?.length||wb.SheetNames.length>maxSheets)throw Error('Expected 1 to '+maxSheets+' worksheets.');
    for(const [i,name] of wb.SheetNames.entries()){
      const data=wb.Sheets[name],hidden=meta.Sheets?.[i]?.Hidden;
      if(!data)throw Error('A sheet could not be converted. Try saving as an .xlsx file.');
      if(data['!type']&&data['!type']!=='sheet'){
        warnings.add('Chart, macro or dialog sheets were replaced with hidden, empty tabs.');
        sheets.push({name,hidden:2,records:[]});continue;
      }
      if(data['!protect'])warnings.add('Worksheet permissions may change during conversion.');
      const records=[];
      for(const key in data){
        if(!Object.hasOwn(data,key)||!coord.test(key))continue;
        if(++cells>1500000)throw Error('Convert at most 1,500,000 stored cells at a time.');
        const c=data[key];
        if(!c)continue;
        const formula=typeof c.f==='string'?c.f:'';
        let type=c.t,value=c.v;
        // A cached array child is an output. Writing it would block the array.
        if(formula){type='f';value=formula}
        else if(c.F||value==null||type==='z'){type='z';value=''}
        else if(type==='e')value=errors[value]||'#VALUE!';
        else if(type==='b')value=value?'TRUE':'FALSE';
        else if(type==='n')value=Number.isFinite(value)?String(value):'#NUM!';
        else if(type==='d'){value=new Date(value).toISOString().slice(0,19)}
        else{type='s';value=String(value)}
        const fmt=typeof c.z==='string'&&c.z.toLowerCase()!=='general'?c.z:'';
        const note=c.c?.map(n=>n.t||'').join('\n')||'';
        const link=typeof c.l?.Target==='string'?c.l.Target:'';
        const bg=c.s?.fgColor?.rgb;
        const fill=c.s?.patternType==='solid'&&typeof bg==='string'&&/^(?:[0-9a-f]{2})?[0-9a-f]{6}$/i.test(bg)?'#'+bg.slice(-6):'';
        if(!value&&!fmt&&!note&&!link&&!fill)continue;
        characters+=value.length+fmt.length+note.length+link.length;
        if(characters>64000000)throw Error('Stored cell text exceeds the conversion limit.');
        if(value.length>1048576)throw Error('One of the stored cells is too large.');
        records.push([key,type,value,fmt,formula&&!c.D&&c.F||'',note,link,fill]);
      }
      const dimensions=(source,column)=>{
        const items=[];
        for(const k of Object.keys(source||{})){
          const p=source[k];
          if(!p||!/^\d+$/.test(k)||+k>=(column?16384:1048576))continue;
          const size=column?p.wpx??p.wch*8:p.hpx??p.hpt*4/3;
          if(p.hidden||Number.isFinite(size)&&size>0)items.push([+k,!!p.hidden,size]);
        }
        return items;
      };
      const merges=(data['!merges']||[]).map(p=>[p.s.c,p.s.r,p.e.c,p.e.r]);
      sheets.push({name,hidden,records,merges,filter:data['!autofilter']?.ref,
        widths:dimensions(data['!cols'],true),heights:dimensions(data['!rows'],false)});
    }
    const names=[];
    for(const d of meta.Names||[]){
      const builtin=/^_xlnm\.(database|criteria|extract)$/i.exec(d.Name);
      if(!d.Name||!d.Ref||!builtin&&/^_xlnm\.|^auto_(open|close|activate|deactivate)$/i.test(d.Name))continue;
      if(d.Sheet!=null&&(!Number.isInteger(d.Sheet)||!sheets[d.Sheet]))continue;
      names.push({name:builtin?.[1]||String(d.Name),formula:String(d.Ref),scope:d.Sheet,hidden:!!d.Hidden,...builtin?{databaseBuiltin:true}:{}});
    }
    const active=+meta.WBView?.[0]?.activeTab;
    let index=sheets[active]&&!sheets[active].hidden?active:sheets.findIndex(s=>!s.hidden);
    if(index<0)throw Error('There are no visible worksheets to convert.');
    const date1904=[true,1,'1','true'].includes(meta.WBProps?.date1904);
    // BIFF Country.iCountryWinIni records the regional settings in use
    // when the file was saved. Country[0] is the application's locale.
    const country=wb.Metadata?.Country?.[1];
    return {sheets,index,names,date1904,country,warnings:[...warnings]};
  }
  self.onmessage=({data})=>{
    try{
      self.postMessage({result:read(data.bytes,data.format)});
    }catch(error){
      const message=String(error?.message||'');
      // Only expose the fixed errors we produce, never file contents or
      // low-level parser diagnostics in a toast.
      const safe=/^(?:Expected 1 to [0-9]+|A sheet could|Convert at most|Stored cell text|One of the stored|There are no visible)/.test(message);
      self.postMessage({error:safe?message:/password|encrypt/i.test(message)?
        'Encrypted workbooks cannot be opened. Choose an unencrypted copy.':
        'The workbook could not be converted. Open an Excel or OpenDocument copy saved in a supported format.'});
    }
  };
}
async function decodeOfficeRecords(bytes,format,signal){
  if(signal?.aborted)throw Error('Conversion canceled.');
  const source=Codec.unzlibSync(fromBase64(officeDecoderData));
  const url=URL.createObjectURL(new Blob([source,'\n;('+officeConversionWorker.toString()+')('+maxSheets+')'],{type:'text/javascript'}));
  let timer,stop,worker;
  try{
    worker=new Worker(url);
    return await new Promise((resolve,reject)=>{
      stop=()=>reject(Error('Conversion canceled.'));
      signal?.addEventListener('abort',stop,{once:true});
      timer=setTimeout(()=>reject(Error('Conversion exceeded 45 seconds. Try a smaller workbook.')),45000);
      worker.onerror=()=>reject(Error('The local file reader stopped.'));
      worker.onmessageerror=()=>reject(Error('The converted workbook could not be read.'));
      worker.onmessage=({data})=>data.error?reject(Error(data.error)):resolve(data.result);
      worker.postMessage({bytes,format});
    });
  }finally{
    clearTimeout(timer);signal?.removeEventListener('abort',stop);
    worker?.terminate();URL.revokeObjectURL(url);
  }
}

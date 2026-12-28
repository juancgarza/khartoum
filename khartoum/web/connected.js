"use strict";
// Formula evaluation produces requests, never permissions. These bindings
// belong to one workbook and carry only exact inputs plus a text result.
const serviceFailures=new WeakMap();
const feeds=[
  {name:'PriceHistory',op:'STOCKHISTORY',required:[['Symbol','Ticker'],['Date']],hint:'Symbol, Date and Close. Add Open, High, Low, Volume or Exchange for more fields.'},
  {name:'RealTime',op:'RTD',required:[['Topic','Topic1'],['Value']],hint:'Topic and Value. Optional ProgID, Server and Topic2, Topic3… The last matching row wins.'},
  {name:'Phrasebook',op:'TRANSLATE · DETECTLANGUAGE',required:[['Text'],['Source']],hint:'Text and Source for detection. Add Target and Translation for exact text matches. Use language codes such as es and en.'}
];
function serviceBindings(target){
  const saved=target.responses||[],failed=serviceFailures.get(target);
  if(!failed?.size)return saved;
  return saved.concat(Array.from(failed.values(),request=>({request,failed:true,text:''})));
}
function validateResponses(target){
  const invalid=()=>{throw Error('Invalid response for a connected formula.')};
  if(target.responses==null)return;
  if(!Array.isArray(target.responses)||target.responses.length>8192)invalid();
  const keys=new Set();
  let size=0;
  for(const row of target.responses){
    const key=row?.request;
    if(!Array.isArray(key)||typeof row.text!=='string'||row.failed!=null||
      !['WEBSERVICE','TRANSLATE','DETECTLANGUAGE'].includes(key[0])||key.length!==(key[0]==='TRANSLATE'?4:2)||
      key.some(v=>typeof v!=='string'||v.length>65534)||!key[1]||
      Array.from(key[1]).length>(key[0]==='WEBSERVICE'?2048:32767)||Array.from(row.text).length>32767)invalid();
    if(key[0]==='TRANSLATE'&&(key[2].length>35||key[3].length>35))invalid();
    const id=JSON.stringify(key);
    if(keys.has(id))invalid();
    keys.add(id);size+=new TextEncoder().encode(JSON.stringify({request:key,text:row.text})).length;
    if(size>12*1024*1024)throw Error('Keep up to 12 MiB of saved responses. Forget unused results first.');
  }
}
function serviceAddress(value){
  if(!/^https:\/\//i.test(value)||/[\u0000-\u0020\u007f\\]/.test(value)||Array.from(value).length>2048)
    throw Error('Use an encoded HTTPS address up to 2,048 characters.');
  const url=new URL(value);
  if(url.protocol!=='https:'||url.username||url.password)throw Error('Use an HTTPS address without credentials.');
  url.hash='';
  return url.href;
}
function networkOff(){return document.querySelector('meta[name="kh-network"]')?.content==='offline'}
function responseText(text){
  if(typeof text!=='string'||Array.from(text).length>32767||/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(text))
    throw Error('Use plain text up to 32,767 characters.');
  return text;
}
async function readResponse(stream){
  const decoder=new TextDecoder('utf-8',{fatal:true}),reader=stream.getReader();
  let size=0,text='';
  try{
    while(true){
      const {value,done}=await reader.read();
      if(done)break;
      if((size+=value.length)>131072)throw Error('Use text up to 32,767 characters.');
      text+=decoder.decode(value,{stream:true});
    }
  }finally{await reader.cancel().catch(()=>{})}
  return responseText(text+decoder.decode());
}
async function webResponse(value,signal){
  if(networkOff())throw Error('Web requests are disabled here. Choose a local text file.');
  const url=serviceAddress(value);
  const r=await fetch(url,{signal:AbortSignal.any([signal,AbortSignal.timeout(20000)]),
    redirect:'error',credentials:'omit',referrerPolicy:'no-referrer',cache:'no-store',mode:'cors'});
  if(!r.ok||!r.body)throw Error('The service returned HTTP '+r.status+'.');
  return readResponse(r.body);
}
function serviceLanguage(text){
  const code=text.trim().toLowerCase();
  if(!/^[a-z]{2,8}(?:-[a-z0-9]{1,8})*$/.test(code)||code==='und'||code.length>35)throw Error('Use a language code such as en, es or fr.');
  return code;
}
async function onDeviceResult(request,signal,status){
  const [op,text,from,to]=request;
  async function device(api,options,run){
    if(!api)throw Error('This browser has no on-device model. Enter a result or bind a phrasebook.');
    const support=await api.availability(options);
    if(support==='unavailable'||(networkOff()&&support!=='available'))
      throw Error('No installed model for this language. Enter a result or bind a phrasebook.');
    const instance=await api.create({...options,signal,monitor:m=>m.addEventListener('downloadprogress',e=>{
      status.textContent='Installing model · '+Math.round(e.loaded*100)+'%';
    })});
    try{return await run(instance)}finally{instance.destroy?.()}
  }
  const sourceLanguage=from?serviceLanguage(from):await device(globalThis.LanguageDetector,{},async detector=>{
    const [best]=await detector.detect(text,{signal});
    if(!best?.detectedLanguage)throw Error('Could not identify the language.');
    return serviceLanguage(best.detectedLanguage);
  });
  if(op==='DETECTLANGUAGE')return sourceLanguage;
  const targetLanguage=serviceLanguage(to);
  if(sourceLanguage===targetLanguage)return text;
  return device(globalThis.Translator,{sourceLanguage,targetLanguage},tr=>tr.translate(text,{signal}));
}
function setServiceResult(request,value,failed=false){
  const id=JSON.stringify(request);
  const responses=(book.responses||[]).filter(v=>JSON.stringify(v.request)!==id);
  if(value!=null){
    const text=request[0]==='DETECTLANGUAGE'?serviceLanguage(value):responseText(value);
    responses.push({request,text});
  }
  validateResponses({responses});
  change(()=>{
    const errors=serviceFailures.get(book)||new Map();
    if(failed)errors.set(id,request);else errors.delete(id);
    serviceFailures.set(book,errors);
    if(responses.length)book.responses=responses;else delete book.responses;
  });
}
function feedBinding(feed){
  return book.names?.find(n=>n.scope==null&&n.name.toLowerCase()==='kh_'+feed.name.toLowerCase());
}
function feedAddress(feed,text){
  const name=text.trim().replace(/^=/,'');
  if(!name)return '';
  const table=tableByName(name.replace(/\[#All\]$/i,''))?.table;
  let fields,source;
  if(table){
    fields=table.columns.map(c=>c.name);
    source=table.name+'[#All]';
  }else{
    const {i,range}=sourceArea(name),[l,t,r,d]=range;
    safeArea(l,t,r,d,1048576);
    if(r-l>=512||d-t>250000)throw Error('Use up to 512 fields and 250,000 records.');
    fields=seq(r-l+1).map(j=>model.getCell(i,t+1,l+j+1)?.text||'');
    source=absoluteTableRange(range,book.sheets[i].name);
  }
  const cols=fields.map(v=>v.trim().toUpperCase());
  for(const choices of feed.required)if(!choices.some(key=>cols.includes(key.toUpperCase())))
    throw Error(feed.name+' needs a '+choices.join(' or ')+' column.');
  return source;
}
function saveFeedBindings(values){
  const changes=[];
  for(const [i,feed] of feeds.entries()){
    const old=feedBinding(feed),text=values[i].trim();
    if(text===(old?.formula||''))continue;
    const formula=feedAddress(feed,text);
    if(formula&&!old)model.isValidDefinedName('KH_'+feed.name,null,formula);
    changes.push({name:'KH_'+feed.name,old,formula});
  }
  if(!changes.length)return;
  change(()=>{
    for(const {name,old,formula} of changes){
      if(!formula)book.names=book.names.filter(n=>n!==old);
      else if(old)old.formula=formula;
      else (book.names??=[]).push({name,formula,scope:null,hidden:true});
    }
  });
}
function resizeFeedBindings(s,prior,next){
  if(!book.names?.length)return;
  const area=q=>absoluteTableRange([0,0,q.width-1,q.height-1],s.name);
  for(const feed of feeds){
    const n=feedBinding(feed);
    if(n&&n.formula===area(prior))n.formula=area(next);
  }
}

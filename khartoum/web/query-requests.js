"use strict";
// Only the Excel importer can supply this compiler hook. A file request is
// not a valid query source. It lives in memory for this import, outside the
// workbook and every export. Keep basenames and inert choices only.
const pendingQueryFiles=new WeakMap();
function queryFileCompiler(){
  const paths=new Map(),issued=new WeakSet();
  function settings(record,keys){
    queryRequire(record?.tag==='record');
    const values=new Map(record.fields);
    queryRequire(values.size===record.fields.length&&record.fields.every(([k])=>keys.includes(k)));
    return values;
  }
  function file(call,pick){
    queryRequire(queryFnName(call)==='File.Contents');
    const path=queryWord(queryArity(call,1)[0]);
    const name=path.split(/[\\/]/).at(-1);
    queryRequire(path.length<=4096&&name.length<=255&&!/[\x00-\x1f\x7f\u202a-\u202e\u2066-\u2069]/.test(path));
    queryRequire(!/^[a-z][\w+.-]+:/i.test(path.replace(/^[a-z]:[\\/]/i,''))&&!/^[\\/]{2}/.test(path));
    queryRequire(!/[:?*<>|"]/.test(name)&&name.trim()===name&&name[0]!=='.');
    queryRequire(pick.format==='book'?/\.(xlsx|xlsm|xltx|xltm)$/i.test(name):/\.(csv|tsv|txt)$/i.test(name));
    if(!paths.has(path))paths.set(path,paths.size);
    const request={kind:'fileRequest',key:paths.get(path),name,pick};
    issued.add(request);
    return request;
  }
  function workbook(expr,env){
    if(expr.tag!=='select'||expr.name!=='Data'||expr.object.tag!=='lookup')return;
    let source=expr.object.object;
    for(let i=0;i<32&&source.tag==='name'&&env.has(source.name);i++)source=env.get(source.name);
    if(queryFnName(source)!=='Excel.Workbook')return;
    const [input,headers,delay]=queryArity(source,1,3);
    for(const flag of [headers,delay])if(flag)queryRequire(flag.tag==='literal'&&[null,true,false].includes(flag.value));
    const values=settings(expr.object.key,['Item','Kind']);
    const item=queryWord(values.get('Item')),type=queryWord(values.get('Kind'));
    queryRequire(['Sheet','Table','DefinedName'].includes(type)&&item.trim()&&item.length<=255);
    const object=type==='Sheet'?'sheet':type==='Table'?'table':'name';
    return file(input,{mode:'workbook',format:'book',object,item,header:headers?.value===true,
      sep:'',area:'',scope:'',origin:false,skip:false,union:false});
  }
  function csv(expr){
    const [input,options]=queryArity(expr,1,2);
    const values=options?settings(options,['Delimiter','Columns','Encoding','QuoteStyle','CsvStyle','ExtraValues']):new Map();
    const number=(key,fallback)=>values.has(key)?queryCount(values.get(key)):fallback;
    const symbol=(key,fallback)=>values.has(key)?querySymbol(values.get(key)):fallback;
    const sep=values.has('Delimiter')?queryWord(values.get('Delimiter')):',';
    const encoding=number('Encoding',65001),width=number('Columns',0);
    const quotes=symbol('QuoteStyle','QuoteStyle.Csv'),extras=symbol('ExtraValues','ExtraValues.Ignore');
    queryRequire(sep&&querySeparators.includes(sep)&&[65001,1252,1200,1201].includes(encoding));
    queryRequire(!values.has('Columns')||width>0&&width<=256);
    queryRequire(symbol('CsvStyle','CsvStyle.QuoteAfterDelimiter')==='CsvStyle.QuoteAfterDelimiter');
    queryRequire(['QuoteStyle.None','QuoteStyle.Csv'].includes(quotes)&&['ExtraValues.Ignore','ExtraValues.Error'].includes(extras));
    return file(input,{format:'csv',mode:'document',sep,encoding,width,multiline:quotes==='QuoteStyle.Csv',extra:extras==='ExtraValues.Error'});
  }
  return {
    resolve(expr,env){return queryFnName(expr)==='Csv.Document'?csv(expr):workbook(expr,env)},
    validate(source){if(!issued.has(source))validTransformSource(source)}
  };
}
function deferQueryFiles(target,records,saved,warnings){
  const available=localConnections(records,'fileRequest');
  const waiting=records.filter(c=>!saved.includes(c)&&available(c.plan));
  if(!waiting.length||waiting.length+saved.length>100)return 0;
  const keys=new Set(waiting.flatMap(c=>planSources(c.plan).filter(s=>s.kind==='fileRequest').map(s=>s.key)));
  if(!keys.size||keys.size>fileQueryLimit)return 0;
  rememberQueryFiles(target,waiting,[],warnings);
  return waiting.length;
}
function rememberQueryFiles(target,waiting,links,warnings){
  const note=waiting.length+' Power Query '+(waiting.length===1?'definition needs':'definitions need')+
    ' local files. On opening the original Excel workbook, use Data → Queries & Connections → Reconnect files.';
  pendingQueryFiles.set(target,{waiting,links,note});
  warnings.add(note);
}

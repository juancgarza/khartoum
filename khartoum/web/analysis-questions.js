'use strict';
// A deliberately small language for offline questions. Resolve every noun
// against a header before computing anything. Brackets protect headings
// containing words such as "by". The text never becomes a worksheet formula.
function analysisQuote(name){
  return /^[\p{L}][\p{L}\p{M}\d_]*$/u.test(name)&&
    !/^(rows|count|sum|average|median|minimum|maximum|top|lowest|highest|total|by|where|for|por|de|filas|cuenta|promedio|suma)$/i.test(name)?
    name:'['+name.replaceAll(']',']]')+']';
}
function analysisPrompt(args){
  const field=args.aggregate==='rows'?'Rows':(args.aggregate==='sum'?'':analysisOps[args.aggregate]+' ')+analysisQuote(args.field);
  const period=args.period&&args.period!=='exact'?analysisPeriods[args.period].toLowerCase()+' of ':'';
  const group=args.by?' by '+period+analysisQuote(args.by):'';
  const filter=args.where?' where '+analysisQuote(args.where.field)+' = '+JSON.stringify(args.where.equals):'';
  return field+group+filter;
}
function analysisParse(text,frame,types){
  if(text.length>1000||!text.trim())throw Error('Enter a short question using names from the header row.');
  let q=text.normalize('NFC').trim().replace(/^¿\s*|\s*\?$/g,'').trim();
  if(/[\x00-\x1f]/.test(q))throw Error('Use one line for this question.');
  const tokens=[];
  q=q.replace(/\[(?:[^\]]|\]\])+\]|"(?:[^"\\]|\\.)*"/g,match=>{
    tokens.push(match);return '\x01'+(tokens.length-1)+'\x02';
  });
  const literal=value=>value.trim().replace(/\x01(\d+)\x02/g,(_,n)=>tokens[+n]);
  function column(value){
    let name=literal(value);
    if(name[0]==='['&&name.endsWith(']'))name=name.slice(1,-1).replaceAll(']]',']');
    return analysisField(frame.columns,name);
  }
  function kind(name){return types[frame.columns.indexOf(name)]}
  let where;
  const clause=q.match(/^(.+?)\s+(?:where|for|donde|para)\s+(.+?)\s*=\s*(.*)$/i);
  if(clause){
    q=clause[1];
    const field=column(clause[2]);
    let equals=literal(clause[3]);
    if(equals.startsWith('"')){
      try{equals=JSON.parse(equals)}catch{throw Error('Close the quotes around the filter value.')}
      if(typeof equals!=='string')throw Error('Use text in double quotes.');
    }else if(!equals)throw Error('Enter a filter value or use "" for blanks.');
    else if(kind(field)==='Number'){
      if(!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(equals)||!Number.isFinite(+equals))
        throw Error('Use a numeric filter value without a thousands separator.');
      equals=+equals;
    }else if(kind(field)==='Logical'){
      if(!/^(true|false|verdadero|falso)$/i.test(equals))throw Error('Use TRUE or FALSE as the filter value.');
      equals=/^(true|verdadero)$/i.test(equals);
    }
    where={field,equals};
  }
  q=q.replace(/^(?:(?:show|give|tell)(?: me)?|what (?:is|are)|what'?s|cu[aá]l es|muestra(?:me)?|dame)\s+(?:(?:the|el|la)\s+)?/i,'').trim();
  let order,limit=12,aggregate='sum',by,field,period='exact';
  // Apply an explicit order only to grouped questions. Quoted values
  // and bracketed headings remain protected by the tokenizer above.
  const sorting=q.match(/^(.+?\s+(?:by|per|por)\s+.+?)(?:\s*[,|]\s*|\s+)(?:(?:sorted |sort )?(?:from |de )?)(largest to smallest|smallest to largest|highest to lowest|lowest to highest|mayor a menor|menor a mayor|descending|ascending|descendente|ascendente)$/i);
  if(sorting)q=sorting[1];
  const most=q.match(/^(?:which|what|qu[eé]|cu[aá]l)\s+(.+?)\s+(?:has|had|sold|earned|generated|brought in|tiene|tuvo|vendi[oó]|gener[oó])\s+(?:(?:the|el|la)\s+)?(most|highest|greatest|largest|least|lowest|fewest|smallest|m[aá]s|menos|mayor|menor)\s+(.+)$/i);
  const top=q.match(/^(top|bottom|highest|lowest|primeros|[uú]ltimos)\s+(\d{1,3})\s+(.+?)\s+(?:by|por)\s+(.+)$/i);
  if(most||top){
    if(most){
      by=column(most[1]);q=most[3];
      order=/^(least|lowest|fewest|smallest|menos|menor)$/i.test(most[2])?'asc':'desc';
    }else{
      by=column(top[3]);q=top[4];limit=+top[2];
      if(!limit||limit>32)throw Error('Choose between 1 and 32 groups for a top or bottom question.');
      order=/^(bottom|lowest|[uú]ltimos)$/i.test(top[1])?'asc':'desc';
    }
  }else{
    const split=q.match(/^(.+?)\s+(?:by|per|por)\s+(.+)$/i);
    if(split){
      q=split[1];
      const interval=split[2].match(/^(day|month|quarter|year|d[ií]a|mes|trimestre|a[nñ]o)\s+(?:of|de)\s+(.+)$/i);
      by=column(interval?interval[2]:split[2]);
      if(interval){
        const p=interval[1].toLowerCase();
        period=({dia:'day','día':'day',mes:'month',trimestre:'quarter',ano:'year','año':'year'})[p]||p;
      }
      order=kind(by)==='Date'||kind(by)==='Time'?'label':'desc';
    }
  }
  if(sorting){
    const explicit=/^(?:smallest|lowest|menor|asc)/i.test(sorting[2])?'asc':'desc';
    if(!by||(top||most)&&explicit!==order)throw Error('Choose one direction for a grouped result.');
    order=explicit;
  }
  if(/^(?:rows|count|count rows|row count|number of rows|how many rows|filas|contar filas|cu[aá]ntas filas)$/i.test(q))aggregate='rows';
  else{
    const method=q.match(/^(sum|total|average|avg|mean|minimum|min|maximum|max|median|suma|promedio|media|m[ií]nimo|m[aá]ximo|mediana)\s+(?:(?:of|de)\s+)?(.+)$/i);
    if(method&&!frame.columns.some(n=>n.normalize('NFC').toUpperCase()===q.toUpperCase())){
      const op=method[1].toLowerCase().normalize('NFD').replace(/\p{M}/gu,'');
      aggregate=({sum:'sum',total:'sum',suma:'sum',average:'average',avg:'average',mean:'average',promedio:'average',
        media:'average',minimum:'min',min:'min',minimo:'min',maximum:'max',max:'max',maximo:'max',median:'median',mediana:'median'})[op];
      field=column(method[2]);
    }else field=column(q);
  }
  return {aggregate,...(field?{field}:{}),...(by?{by}:{}),period,order:order||'desc',limit,...(where?{where}:{})};
}
// Suggestions only use names and type/count metadata. Avoid treating an
// identifier as an amount just because it happens to contain digits.
function analysisSuggestions(input,profiles){
  const fields=profiles.map((p,i)=>({i,p,type:profileType(p),name:input.columns[i]}));
  const numeric=fields.filter(v=>v.type==='Number'&&!v.p.errors&&!/(?:^|[ _])(?:id|code|year|zip|phone|sku|año|código)$/i.test(v.name));
  const groups=fields.filter(v=>v.p.distinct>1&&!v.p.errors&&['Text','Logical'].includes(v.type))
    .sort((a,b)=>a.p.distinct-b.p.distinct||a.i-b.i);
  const date=fields.find(v=>v.type==='Date'&&!v.p.errors);
  const group=groups.find(v=>v.p.distinct<=32&&v.p.distinct<v.p.valid)||date||groups[0];
  const choices=[],seen=new Set();
  const measure=value=>/(?:^|[ _])(?:price|rate|percent|percentage|ratio|precio|tasa|porcentaje)$|%$/i.test(value?.name)?'average':'sum';
  function offer(value,dimension,aggregate=measure(value),period='exact'){
    if(!value&&aggregate!=='rows'||dimension&&dimension===value)return;
    const option={aggregate,...(value?{field:value.name}:{}),...(dimension?{by:dimension.name}:{}),period,
      order:dimension?.type==='Date'?'label':'desc',limit:12};
    const text=analysisPrompt(option);
    if(!seen.has(text)){seen.add(text);choices.push({text,option})}
  }
  const primary=numeric.find(n=>n.i===input.selected)||numeric[0];
  offer(primary,group);
  if(date&&primary)offer(primary,date,measure(primary),date.p.distinct>32?'month':'exact');
  for(const n of numeric)if(n!==primary&&choices.length<4)offer(n,group);
  offer(undefined,group,'rows');
  if(primary)offer(primary,group,'average');
  return choices.slice(0,6);
}

'use strict';
// Compile a bounded question into one existing workbook command. Only the
// session can run it. No cell value, column heading or question is code.
function agentQuestionData(scope,source){
  const {table,range}=source;
  if(!table&&!range)return {columns:[],types:[],suggestions:[],outputs:[],inputs:[]};
  const {input,frame,rows}=analysisInputForAgent(scope,source);
  const {i,columns,xs}=input;
  const profiles=profileColumns(frame,true),types=profiles.map(profileType);
  const outputs=[],inputs=[],dollars=[];
  if(table){
    for(const [k,name] of columns.entries()){
      if(types[k]!=='Number')continue;
      const x=xs[k],y=rows[0];
      const style=sheetCellStyle(book.sheets[i],x,y),mask=decimalFormat(style)||'';
      if(style.format==='currency'&&!style.numFmt||/(?:^|[^\[])\$/.test(mask)&&!/[€£¥]/.test(mask))dollars.push(name);
      if(model.getCellContent(i,y+1,x+1).startsWith('='))outputs.push(name);
      else {
        try{agentInput(scope,agentAddress(i,x,y),0);inputs.push(name)}catch{}
      }
    }
  }
  const selected=Math.max(0,columns.indexOf(outputs[0]));
  return {columns,types,outputs,inputs,dollars,hidden:input.hidden,first:rows[0],last:rows.at(-1),xs,
    suggestions:analysisSuggestions({...input,selected},profiles).map(s=>s.text)};
}
function agentQuestionNumber(input){
  const text=input.trim().replace(/^[$€£]\s*/,'');
  agentRequire(/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?%?$/i.test(text),'Enter a number such as 120 or 7.5%.');
  const value=text.endsWith('%')?+text.slice(0,-1)/100:+text;
  agentRequire(Number.isFinite(value),'Enter a finite number.');
  return value;
}
function agentQuestion(text,context){
  agentRequire(typeof text==='string'&&text.trim()&&text.length<=1000&&!/[\x00-\x1f]/.test(text),
    'Use one line of up to 1,000 characters.');
  const {sheet,source,anchor,subject,columns,types,outputs}=context;
  const {table,range}=source;
  const fail=message=>{throw new WorkbookToolError(message)};
  const task=(tool,args)=>{
    agentRequire(agentCheck(agentContracts[tool].inputSchema,args),'Check the fields and values for this question.');
    return {tool,args};
  };
  const slots=[];
  const original=text.trim().replace(/^¿\s*|\s*\?$/g,'').trim();
  const q=original.replace(/\[(?:[^\]]|\]\])+\]|"(?:[^"\\]|\\.)*"/g,word=>{
    slots.push(word);return '\x01'+(slots.length-1)+'\x02';
  });
  agentRequire(!/["\[\]]/.test(q),'Close quoted values with " and bracketed field names with ].');
  function restore(s){
    return s.trim().replace(/\x01(\d+)\x02/g,(_,n)=>slots[+n]);
  }
  function name(s){
    const raw=restore(s);
    return raw.startsWith('[')&&raw.endsWith(']')?raw.slice(1,-1).replaceAll(']]',']'):raw;
  }
  function field(s){
    try{return analysisField(columns,name(s))}
    catch{return fail('Use a visible heading from the chosen table or range. Put brackets around a long heading.')}
  }
  function possible(s){
    try{return field(s)}catch{return null}
  }
  function literal(part,heading,key=false){
    const raw=restore(part);
    const type=types[columns.indexOf(heading)];
    if(raw.startsWith('"')){
      try{const value=JSON.parse(raw);if(typeof value==='string')return value}catch{}
      return fail('Put an exact text value in double quotes.');
    }
    if(type==='Text')return raw;
    if(type==='Date'&&key&&/^\d{4}-\d\d-\d\d$/.test(raw))return {date:raw};
    if(/^(?:true|false|verdadero|falso)$/i.test(raw))return /^(?:true|verdadero)$/i.test(raw);
    if(!key&&/^(?:blank|empty|vac[ií]o)$/i.test(raw))return null;
    if(/^[$€£]?\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?%?$/i.test(raw)){
      if(key&&/^0\d/.test(raw))return raw;
      return agentQuestionNumber(raw);
    }
    return raw;
  }
  function address(s,allowRange=false){
    const raw=restore(s);
    if(/^(?:this|this cell|selected cell|aqu[ií]|esta celda)$/i.test(raw))return anchor;
    const sep=raw.lastIndexOf('!'),ref=raw.slice(sep+1).toUpperCase().replaceAll('$','');
    if(sep>=0){
      const tab=raw.slice(0,sep).replace(/^'(.*)'$/,'$1').replaceAll("''","'");
      agentRequire(tab.toLowerCase()===sheet.toLowerCase(),'Choose a cell in the selected sheet.');
    }
    const parts=ref.split(':');
    if(parts.length>(allowRange?2:1)||!parts.every(isA1Address))return null;
    return quoteSheet(sheet)+'!'+ref;
  }
  // Keep literals out of these rewrites. Tracking an ID needs its
  // original spelling, even when it contains an instruction-like word.
  const cleaned=q.replace(/\s+/g,' ').trim().replace(/^(?:please |por favor )/i,'')
    .replace(/^(?:(?:could|can|would) you |puedes )(?:please )?/i,'')
    .replace(/^tell me (which |what )/i,'$1')
    .replace(/^(?:what would happen|what happens|suppose) if /i,'What if ')
    .replace(/^i (?:need|want) (?:the )?(.+\s(?:by|por|per)\s.+)$/i,'$1')
    .replace(/^(?:give me )?(?:an? )?(?:overview|list) of (?:all )?error values$/i,'Find errors')
    .replace(/^explain where (?:the )?(?:amount|value|result) (?:at|in) (.+?) comes from$/i,'Explain $1')
    .replace(/^(?:help )?(?:debug|explain) how (.+?) (?:was|is) calculated$/i,'Explain $1')
    .replace(/^(?:break down |group )(.+?) by (.+)$/i,'$1 by $2')
    .replace(/^break (.+?) down by (.+)$/i,'$1 by $2')
    .replace(/^(?:me )?desglosa(?:s|r)? (.+?) por (.+)$/i,'$1 por $2')
    .replace(/^(?:(?:i need to )?understand|explain|what is) (?:the )?formula (?:in|for|at) (?:cell )?/i,'Explain ')
    .replace(/^(?:look for|find|check for) (?:any )?errors(?: (?:in|on) (?:my|this|the) (?:sheet|worksheet))?$/i,'Find errors');
  // A worksheet comparison needs only the address, even if the selected
  // cells have no headings, duplicate headings, or just one row of data.
  const ranges=[
    ['errors',/^(?:(?:are there )?(?:any )?new errors|(?:hay )?(?:errores nuevos|nuevos errores))(?: (?:in|en) (.+))?$/i],
    ['formulas',/^(?:(?:any |which |what )?formula (?:changes|edits)|(?:which |what |did (?:any )?)formulas? change(?:d)?|(?:qu[eé] )?f[oó]rmulas cambiaron|cambios de f[oó]rmulas)(?: (?:in|en) (.+))?$/i],
    ['values',/^(?:which values changed|(?:any )?value changes|qu[eé] valores cambiaron)(?: (?:in|en) (.+))?$/i],
    ['unchanged',/^(?:compare (?:the |this )?(?:range|selection)|compara(?:r)? (?:el |la |este |esta )?(?:rango|selecci[oó]n))(?: (.+))?$/i],
    ['unchanged',/^(?:what changed|qu[eé] cambi[oó])(?: (?:in|en) (.+))?$/i]
  ];
  for(const [rule,pattern] of ranges){
    const m=cleaned.match(pattern);
    if(!m)continue;
    const selected=!m[1]||/^(?:(?:this |the )?(?:range|selection)|(?:esta |la )?selecci[oó]n|(?:este |el )?rango)$/i.test(m[1]);
    // Preserve the one-cell "What changed in E5?" explanation.
    if(pattern===ranges.at(-1)[1]&&!selected&&!m[1].includes(':'))break;
    const target=selected?(context.area||range||anchor):address(m[1],true);
    agentRequire(target,'Choose a worksheet range in the selected sheet.');
    return task('compare_range',{range:target,rule,...(rule==='unchanged'?{}:{show:'failed'})});
  }
  if(/^(?:(?:investigate|diagnose)(?: (?:this |the )?(?:sheet|worksheet))?|what(?: is|'s|’s) wrong(?: (?:here|with this sheet))?|(?:investiga|revisa|diagnostica)(?: (?:esta |la )?hoja)?|qu[eé] (?:pasa|est[aá] mal)(?: (?:aqu[ií]|en esta hoja))?)$/i.test(cleaned))
    return task('investigate',{sheet});
  const investigation=cleaned.match(/^(?:investigate|diagnose|what(?: is|'s|’s) wrong (?:with|in)|investiga|diagnostica|qu[eé] (?:pasa|est[aá] mal) en) (?:(?:cell|la celda) )?(.+)$/i);
  if(investigation){
    const point=address(investigation[1]);
    agentRequire(point,'Choose one visible cell in the selected sheet to investigate.');
    return task('investigate',{sheet,address:point});
  }
  const schedule=cleaned.match(/^(?:why did (?:the )?(?:date|time|deadline|duration) (?:in|at) (.+?) (?:change|move|slip)|why was (.+?) delayed|por qu[eé] cambi[oó] la (?:fecha|hora|duraci[oó]n) (?:de|en) (.+?)|por qu[eé] se retras[oó] (.+?))$/i);
  if(schedule){
    const point=address(schedule.slice(1).find(Boolean));
    agentRequire(point,'Choose one date or time result in the selected sheet.');
    return task('explain_change',{address:point,includeValues:true,includeCalendar:true});
  }
  const change=cleaned.match(/^(?:why did (.+?) (?:change|increase|decrease|drop|go up|go down)|(?:what changed|explain the change) (?:in|at|for) (.+?)|por qu[eé] (?:cambi[oó]|baj[oó]|subi[oó]) (.+?)|qu[eé] cambi[oó] en (.+?))$/i);
  if(change){
    const point=address(change.slice(1).find(Boolean).replace(/^(?:(?:the |la )?(?:cell|celda) )/i,''));
    agentRequire(point,'Choose one result cell to explain across versions.');
    return task('explain_change',{address:point,includeValues:true});
  }
  // Reserve this grammar for a return to earlier inputs. Ordinary
  // “reach” questions still select Goal Seek or a record preview below.
  const back=cleaned.match(/^(?:(?:how )?(?:can|could) (?:i|we) )?(?:restore (.+?) to|get (.+?) back to) (?:(at least|at most|exactly) )?(.+)$/i);
  const spanish=cleaned.match(/^(?:(?:c[oó]mo )?(?:puedo|podemos) )?recuperar (?:(al menos|como m[aá]ximo|exactamente) )?(.+) en (.+)$/i);
  if(back||spanish){
    const target=back?back[1]||back[2]:spanish[3],qualifier=back?back[3]:spanish[1];
    const desired=restore(back?back[4]:spanish[2]);
    const point=address(target.replace(/^(?:(?:the |la )?(?:cell|celda) )/i,''));
    agentRequire(point,'Choose one result cell in the selected sheet.');
    const relation=/^(?:at least|al menos)$/i.test(qualifier)?'at_least':
      /^(?:at most|como m[aá]ximo)$/i.test(qualifier)?'at_most':'equal';
    const prior=/^(?:(?:its |the )?(?:previous|earlier|original) (?:value|result)|(?:el |su )?(?:valor|resultado) anterior)$/i.test(desired);
    const deadline=desired.match(/^(?:(?:the )?deadline in|(?:la )?fecha l[ií]mite en) (.+)$/i);
    if(deadline){
      const goalCell=address(deadline[1]);
      agentRequire(goalCell,'Choose a deadline cell on the selected sheet.');
      return task('preview_restore',{address:point,relation,goalCell,includeCalendar:true});
    }
    if(isA1Address(desired)||desired.includes('!')){
      const goalCell=address(desired);
      agentRequire(goalCell,'Choose a goal cell on the selected sheet.');
      return task('preview_restore',{address:point,relation,goalCell});
    }
    if(/^(?:\d{4}-\d\d-\d\d(?:[T ]\d\d:[\d:.]+)?|-?\d{1,8}:\d\d(?::[\d.]+)?)$/.test(desired))
      return task('preview_restore',{address:point,relation,includeCalendar:true,calendarGoal:desired});
    return task('preview_restore',{address:point,relation,...(prior?{}:{goal:agentQuestionNumber(desired)})});
  }
  const space=cleaned.match(/^(?:find (?:room|space) for|where (?:can|could) (?:i (?:put|move)|we (?:put|move))|busca (?:espacio|lugar) para) (?:the spill (?:in|at) |el desbordamiento de )?(.+?)(?: to)?$/i)||
    cleaned.match(/^(?:where (?:can|could) (.+?) spill|d[oó]nde (?:cabe|puede desbordarse) (.+?))$/i);
  if(space){
    const raw=space[1]||space[2],point=/^(?:this spill|the spill|este desbordamiento)$/i.test(raw)?anchor:address(raw);
    agentRequire(point,'Choose a spill cell on the selected sheet.');
    return task('inspect_spill',{address:point,suggestSpace:true});
  }
  const spill=cleaned.match(/^(?:(?:inspect (?:the )?spill(?: (?:at|in))?|what(?:['’]s| is) (?:blocking|obstructing)(?: the spill (?:at|in))?|qu[eé] (?:impide el desbordamiento (?:de|en)|bloquea)|inspecciona el desbordamiento(?: (?:de|en))?)(?: (.+?))?|why (?:won['’]t|doesn['’]t) (.+?) spill|why is (.+?) (?:a )?#?spill!?)$/i);
  if(spill){
    const raw=spill.slice(1).find(Boolean);
    const point=!raw||/^this(?: spill)?$/i.test(raw)?anchor:address(raw);
    agentRequire(point,'Choose a spill cell on the selected sheet.');
    return task('inspect_spill',{address:point});
  }
  // These questions use only the selected sheet and the permission to
  // inspect formulas. They do not need table headings or an external file.
  if(/^(?:(?:group|trace) (?:the |these )?(?:formula )?errors|where do (?:the |these )?errors (?:start|begin|come from)|(?:agrupa|rastrea) (?:los |estos )?errores|(?:de )?d[oó]nde (?:empiezan|vienen) (?:los |estos )?errores)$/i.test(cleaned))
    return task('trace_issues',{sheet});
  if(/^(?:(?:group|trace) (?:the )?(?:saved |excel )?differences|(?:agrupa|rastrea) (?:las )?diferencias(?: con excel)?)$/i.test(cleaned))
    return task('trace_issues',{sheet,basis:'saved'});
  if(/^(?:check (?:for )?(?:zero|no) errors|(?:comprueba|verifica) que no (?:hay|haya) errores)$/i.test(cleaned))
    return task('trace_issues',{sheet,requireClean:true});
  const fault=cleaned.match(/^(?:(?:trace|explain) (?:the )?error (?:at|in) (.+?)|why (?:is (.+?) an error|does (.+?) (?:fail|return an error))|(?:de d[oó]nde viene|rastrea|explica) (?:el )?error (?:en|de) (.+?)|por qu[eé] falla (.+?))$/i);
  const savedFault=cleaned.match(/^(?:why (?:does (.+?) differ from|doesn['’]t (.+?) match) excel|por qu[eé] (.+?) no coincide con excel)$/i);
  if(fault||savedFault){
    const point=address((fault||savedFault).slice(1).find(Boolean));
    agentRequire(point,'Choose one result in the selected sheet to trace.');
    return task('trace_issues',{sheet,address:point,...(savedFault?{basis:'saved'}:{})});
  }
  if(context.versionsOnly)return null;
  if(/^(?:(?:find|show|list|check|buscar?|muestra(?:me)?|ver)\s+(?:(?:all|me|the|los)\s+)?)?(?:errors?|error values?|formula errors?|errores)(?:\s+(?:here|in this sheet|aqu[ií]))?$/i.test(cleaned))
    return task('error_cells',{sheet});
  if(/^(?:(?:are there |do we have )?(?:any )?(?:external|workbook) links|(?:check|show|find|list)(?: me)?(?: the| all)? (?:external|workbook) (?:links|references)|(?:hay |revisar? |muestra(?:me)? |buscar? )?(?:v[ií]nculos|enlaces|referencias) extern[oa]s)$/i.test(cleaned))
    return task('check_links',{sheet});
  if(/^(?:check excel|compare with excel|check saved results|compara(?:r)? con excel)$/i.test(cleaned))
    return task('check_excel',{sheet});
  if(/^(?:profile|column profile|profile (?:the |this )?table|perfil|perfil de columnas)$/i.test(cleaned))
    return task('column_profile',source);
  if(/^(?:suggest checks|check suggestions|suggest rules|sugerir reglas|sugiere reglas)$/i.test(cleaned))
    return task('suggest_checks',source);
  if(/^(?:check refresh|check for changes|comprobar actualizaci[oó]n)$/i.test(cleaned))
    return task('check_refresh',table?{table}:{sheet});
  if(/^(?:check formulas|audit formulas|find formula gaps|revisa(?:r)? f[oó]rmulas)$/i.test(cleaned))
    return task('audit_formulas',{range:context.area||range||anchor});
  const compare=cleaned.match(/^(?:(?:check|compare|explain) rounding(?: in| for| of)?|(?:revisar?|comprueba|comparar?)(?: el)? redondeo(?: de| en)?) (.+?)(?: (?:against|with|vs\.?|contra|con) (.+?))?(?: (?:to|a) (\d+) (?:decimal places?|decimals?|decimales?))?$/i);
  const totals=cleaned.match(/^why (?:don['’]t|do not) (?:the )?(?:amounts? in |values? in |numbers? in )?(.+?) add up(?: to (.+))?$/i)||
    cleaned.match(/^por qu[eé] no (?:cuadran?|suman?) (?:los )?(?:importes de |valores de )?(.+?)(?: con (.+))?$/i);
  if(compare||totals){
    const [,label,total,digits]=compare||totals;
    const area=address(label,true),target=total?address(total):null;
    agentRequire(!total||target,'Use an address in this sheet for the recorded total.');
    agentRequire(area||table,'Use a single column range or choose a table to name its field.');
    return task('check_rounding',{...(area?{range:area}:{table,field:field(label)}),
      ...(target?{target}:{}),places:digits==null?2:+digits,showAmounts:true});
  }
  const rounded=cleaned.match(/^(?:add|create|agrega(?:r)?|crea(?:r)?) (?:column |columna )?(.+?) (?:as|como|=) (?:round|redondear)\((.+?)[,;]\s*(\d+)\)$/i)||
    cleaned.match(/^(?:round|redondea(?:r)?) (.+?) (?:to|a) (\d+) (?:decimal places?|decimals?|decimales?) (?:as|como) (.+)$/i)
      ?.map((_,j,m)=>m[[0,3,1,2][j]]);
  if(rounded){
    agentRequire(table,'Choose a table to add a rounded column.');
    const [,title,label,digits]=rounded;
    return task('preview_column',{table,name:name(title),left:field(label),operation:'round',digits:+digits,format:'number'});
  }
  const locate=cleaned.match(/^(?:find text|search for|busca(?:r)? texto)\s+(.+)$/i);
  if(locate)return task('find_cells',{sheet,text:literal(locate[1],null)+''});
  const column=cleaned.match(/^(?:add|create|agrega(?:r)?|crea(?:r)?)\s+(?:(?:column|columna)\s+)?(.+?)\s*(?:\s+as\s+|\s+como\s+|=)\s*(.+?)\s+(\+|-|[×*÷/]|times|plus|minus|less|more|menos|m[aá]s|por|entre)\s+(.+)$/i);
  if(column){
    agentRequire(table,'Choose a table to add a calculated column.');
    const [,title,a,op,b]=column,left=field(a),right=possible(b);
    const terms=right?{right}:{value:agentQuestionNumber(restore(b))};
    const increase=/^(?:plus|more|m[aá]s|\+)$/i.test(op);
    const subtract=/^(?:minus|less|menos|-)$/i.test(op);
    const rate=!right&&b.trim().endsWith('%');
    const operation=increase?(rate?'increase_by':'sum'):subtract?(rate?'decrease_by':'difference'):
      /^[÷/]|^entre$/i.test(op)?'ratio':'product';
    const currency=rate&&(increase||subtract)&&context.dollars?.includes(left);
    return task('preview_column',{table,name:name(title),left,operation,...terms,...(currency?{format:'currency'}:{})});
  }
  const trace=cleaned.match(/^(?:trace|what feeds|what does (.+?) depend on|precedents of|rastrear?|qu[eé] alimenta)(?:\s+(.+))?$/i);
  if(trace){
    const target=trace[1]||trace[2]||'this';
    return task('trace',{address:address(target),direction:'precedents'});
  }
  const summary=()=>{
    agentRequire(table||range,'Choose a table or a range with headings first.');
    try{
      const plan=analysisParse(restore(cleaned),{columns},types);
      return task('summarize',{...source,...plan});
    }catch{return fail('Try a field name, “Amount by Region” or “What is Amount for ID 123?” using the headings here.')}
  };
  // Prefer explicit aggregations over a single-record interpretation.
  if(/^(?:sum|average|avg|count|top|bottom|median|min|max|total|suma|promedio|mediana|filas)\s+/i.test(cleaned)||
    /\s(?:by|por|per)\s/i.test(cleaned)&&!/^(?:what if|check|verify|qu[eé] pasa|verifica)/i.test(cleaned))return summary();
  let main=cleaned,keys;
  function parseKey(pair){
    const words=pair.trim().split(/\s+|(?==)/);
    for(let cut=words.length-1;cut>0;cut--){
      const f=possible(words.slice(0,cut).join(' '));
      if(!f)continue;
      const value=words.slice(cut).join(' ').replace(/^(?:=|is\b|es\b)\s*/i,'');
      agentRequire(value,'Give each key field a value.');
      return {field:f,equals:literal(value,f,true)};
    }
    return fail('Use a key field and its exact value, for example Receipt VS-1002.');
  }
  const separators=[...cleaned.matchAll(/\s+(?:for|where|para|donde|with|con|on)\s+/gi)];
  const last=separators.at(-1);
  if(last&&table&&!/^solve for$/i.test(cleaned.slice(0,last.index+last[0].length).trim())){
    const suffix=cleaned.slice(last.index+last[0].length);
    if(!/^(?:how many|cu[aá]nt[oa]s)\s+.+?\s+(?:for|para)$/i.test(cleaned.slice(0,last.index+last[0].length).trim())||
      !/(?:\s(?:of|de)\s|=)/i.test(suffix)){
      main=cleaned.slice(0,last.index);
      keys=suffix.split(/\s+(?:and|y)\s+/i).map(parseKey);
    }
  }
  const lookup=main.match(/^(?:find|look up|lookup|busca(?:r)?)\s+(.+)$/i);
  if(lookup&&!keys&&table){
    keys=[parseKey(lookup[1])];main='record';
  }
  const record=keys||subject?.keys;
  const keyed=()=>{agentRequire(table&&record,'Name one record using “for” and a key, such as for Receipt VS-1002.');return {table,keys:record}};
  const why=main.match(/^(?:why(?: is)?|explain(?: the formula (?:in|for))?|how is|explica(?:r)?|por qu[eé](?: es)?)\s+(.+?)(?:\s+(?:calculated|(?:=|is|es)\s+)?[$€£]?[+-]?\d[\d.,]*%?)?$/i);
  if(why){
    const target=why[1].replace(/\s+(?:calculated|calculad[oa])$/i,'');
    const point=address(target);
    if(point){agentRequire(!keys,'Choose a formula field on the record.');return task('explain_formula',{address:point})}
    return task('explain_record',{...keyed(),field:field(target)});
  }
  const check=main.match(/^(?:check|verify|confirm|is|verifica(?:r)?|comprueba|es)\s+(.+?)\s*(>=|<=|=|\s+is at least\s+|\s+is at most\s+|\s+is\s+|\s+equals\s+|\s+es\s+)\s*(.+)$/i);
  if(check){
    const [,target,op,value]=check,point=address(target),f=point?null:field(target);
    const rule=/>=|at least/i.test(op)?'minimum':/<=|at most/i.test(op)?'maximum':'equals';
    agentRequire(!point||!keys,'Choose a field on the record to check.');
    const condition={expected:literal(value,f),rule};
    agentCheckRule(condition);
    return point?task('check_cells',{checks:[{address:point,...condition}]}):
      task('check_record',{...keyed(),checks:[{field:f,...condition}]});
  }
  main=main.replace(/^how (?:would|will|does) (.+?) change if (.+?) (?:became|becomes|is|were|was|changes? to) (.+)$/i,
    'What if $2 were $3 watch $1')
    .replace(/^c[oó]mo cambiar[ií]a (.+?) si (.+?) (?:fuera[n]?|cambia a|es) (.+)$/i,'What if $2 were $3 watch $1');
  const what=main.match(/^(?:what if|set|change|qu[eé] (?:pasa|pasar[ií]a) si|y si|cambia(?:r)?)\s+(.+?)(?:\s+(?:were|was|is|became|changes? to|to|es|son|fuera[n]?|a)\s+|\s*=\s*)(.+?)(?:\s+(?:watch|show|muestra)\s+(.+))?$/i);
  if(what){
    const [,label,amount,result]=what,point=address(label);
    const value=literal(amount,null);
    agentRequire(typeof value==='number'||typeof value==='boolean','Enter a number or TRUE / FALSE for the scenario.');
    if(point){
      const watch=result?address(result):anchor;
      agentRequire(watch&&!keys,'Choose a cell in this sheet as the result to watch.');
      return task('preview_inputs',{edits:[{address:point,value}],watch:[watch]});
    }
    const input=field(label);
    const watch=result?[field(result)]:!keys&&subject?.focus&&subject.focus!==input?[subject.focus]:outputs.slice(0,8);
    agentRequire(watch.length,'Specify a result field with “watch”, such as watch Gross.');
    return task('preview_record',{...keyed(),input,value,watch});
  }
  const seek=main.match(/^(?:how many|solve for|cu[aá]nt[ao]s|calcula(?:r)?)\s+(.+?)\s+(?:for|to (?:get|reach|make)|para(?: llegar a)?)\s+(.+?)\s*(?:=|\s+(?:of|de|to be|is|sea)\s+)\s*(.+)$/i);
  if(seek){
    const goal=agentQuestionNumber(restore(seek[3])),point=address(seek[1]);
    if(point){
      agentRequire(!keys,'Use two fields for a record or two cell addresses for Goal Seek.');
      return task('goal_seek',{input:point,output:address(seek[2]),goal});
    }
    return task('preview_record',{...keyed(),input:field(seek[1]),output:field(seek[2]),goal});
  }
  const target=main.replace(/^(?:(?:show|tell|give)(?: me)?|read|what (?:is|are)|what['’]s|cu[aá]l es|cu[aá]nto es|muestra(?:me)?|dame)\s+(?:(?:the|el|la)\s+)?/i,'');
  const point=address(target,true);
  if(point){
    agentRequire(!keys,'Ask for a field on the record or read a cell address.');
    return task('read_range',{range:point});
  }
  if(record){
    let fields;
    if(/^(?:record|row|order|registro|fila|pedido)$/i.test(target))fields=columns.slice(0,24);
    else if(possible(target))fields=[field(target)];
    else if(/^(?:amount|value) of /i.test(target))fields=[field(target.replace(/^(?:amount|value) of /i,''))];
    else if(keys||/,|\s+(?:and|y)\s+/i.test(target))fields=target.split(/\s*,\s*|\s+(?:and|y)\s+/i).map(field);
    if(fields)return task('read_record',{...keyed(),fields});
  }
  return summary();
}

// Local operator entry point. Planning across table columns needs metadata
// access. Dispatch still checks the selected tool and the original grant.
function agentQuestionPlan(scope,allowed,target,question){
  agentRequire(typeof target==='string'&&target.trim()&&target.length<512,'Choose a named table or a sheet-qualified cell or range.');
  let i,area,source={};
  if(target.includes('!')){
    const rect=scope.area(target);
    i=rect.i;area=rect.range;
    if(area[3]!==area[1])source.range=agentAddress(i,area[0],area[1])+':'+ref(area[2],area[3]);
  }else{
    const found=tableByName(target);
    agentRequire(found&&scope.tabs().includes(found.i),'Choose a table in a permitted worksheet.');
    i=found.i;area=found.table.range;source.table=found.table.name;
  }
  const anchor=agentAddress(i,area[0],area[1]),sheet=book.sheets[i].name;
  const context={sheet,source,area:quoteSheet(sheet)+'!'+selectionAddress(area),anchor};
  let plan=agentQuestion(question,{...context,versionsOnly:true});
  if(!plan){
    if(source.table||source.range)agentRequire(allowed.has('column_profile'),
      'Grant column_profile to plan questions about table fields.');
    plan=agentQuestion(question,{...agentQuestionData(scope,source),...context});
  }
  agentRequire(allowed.has(plan.tool),'This question needs '+plan.tool+' access.');
  return plan;
}

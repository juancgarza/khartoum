"use strict";
// The evaluator, dependency graph, macro API and XLSX files all use a
// single spelling. Translation is confined to the editing boundary.
const formulaLanguages=[['en','English'],['es','Español'],['fr','Français'],['de','Deutsch'],
  ['pt','Português (Brasil)'],['it','Italiano'],['nl','Nederlands']];
const formulaSyntaxes=[
  ['standard','Decimal point · comma list'],
  ['decimalComma','Decimal comma · semicolon list'],
  ['semicolon','Decimal point · semicolon list']
];
const localFunctionNames=(()=>{
  const tables=new Map(formulaSpellingOrder.map(k=>[k,{local:new Map(),standard:new Map()}]));
  for(const line of formulaSpellings.trim().split('\n')){
    const [name,...aliases]=line.split(' ');
    for(const [i,alias] of aliases.entries()){
      if(alias==='-')continue;
      const {local,standard}=tables.get(formulaSpellingOrder[i]);
      local.set(name,alias);standard.set(alias,name);
    }
  }
  return tables;
})();
function formulaSeparator(settings=book){
  return settings.formulaSyntax&&settings.formulaSyntax!=='standard'?';':',';
}
function standardFunctionName(name,settings=book){
  const table=localFunctionNames.get(settings.formulaLanguage)?.standard;
  return table?.get(name)||name;
}
function localFunctionName(name,settings=book){
  return localFunctionNames.get(settings.formulaLanguage)?.local.get(name)||name;
}
function functionLabel(item){
  if(item.definition)return item.name;
  const name=localFunctionName(item.name);
  if(book.names?.some(n=>n.name.toUpperCase()===name&&(n.scope==null||n.scope===book.index)))return item.name;
  return name;
}
function spellFormula(text,settings,toLocal,index){
  const dict=localFunctionNames.get(settings.formulaLanguage);
  if(!dict)return text;
  const names=toLocal?dict.local:dict.standard;
  let pos=0,out='',defined;
  for(const token of formulaWords(text,names,!toLocal)){
    const {name,call,local,i,end,reduce,callback,shadowed}=token;
    if(local||shadowed)continue;
    const next=names.get(name);
    if(!next)continue;
    // Ordinary names are not functions. Also handle the two logical
    // literals and bare functions passed as LAMBDA or GROUPBY arguments.
    if(!call&&!reduce&&!callback&&!['TRUE','FALSE'].includes(toLocal?name:next))continue;
    if(settings.names?.length){
      defined??=new Set(settings.names.filter(n=>n.scope==null||n.scope===index).map(n=>n.name.toUpperCase()));
      if(defined.has(name)||defined.has(next))continue;
    }
    out+=text.slice(pos,i)+next;pos=end;
  }
  return pos?out+text.slice(pos):text;
}
// A decimal comma and an argument comma have opposite meanings. Read
// punctuation in the source dialect once. Keep strings, sheet names and
// structured selectors byte-for-byte, including escaped quotes and brackets.
function formulaPunctuation(text,settings,toLocal){
  if(formulaSeparator(settings)===',')return text;
  const decimal=settings.formulaSyntax==='decimalComma';
  const lex=/"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*(?:'|$)|[\[{}(),;.\\]/gu;
  let out='',from=0,array=0;
  for(let m;(m=lex.exec(text));){
    const ch=m[0],i=m.index;
    if(ch[0]==='"'||ch[0]==="'")continue;
    if(ch==='['){
      const end=bracketEnd(text,i);
      if(end<0)break;
      lex.lastIndex=end;continue;
    }
    if(ch==='{'){array++;continue}
    if(ch==='}'){array=Math.max(0,array-1);continue}
    let next=ch;
    if(decimal&&ch===(toLocal?'.':',')){
      const left=text[i-1]||'',right=text[i+1]||'';
      // A dot next to a colon is part of a trim reference, even for 3.:.9.
      if(ch==='.'&&(left===':'||right===':'))continue;
      // Do not change dotted names, record fields or A1.Property.
      if(/\d/.test(right)||/\d/.test(left)&&!/[\p{L}\p{M}_.$!]/u.test(right)){
        let start=i;
        while(start&&/[0-9]/.test(text[start-1]))start--;
        if(!start||array&&!toLocal&&text[start-1]==='\\'||!/[\p{L}\p{M}\p{N}_.$\\]/u.test(text[start-1]))next=toLocal?',':'.';
      }
    }else if(!array&&ch===(toLocal?',':';'))next=toLocal?';':',';
    else if(decimal&&array&&ch===(toLocal?',':'\\'))next=toLocal?'\\':',';
    if(next!==ch){out+=text.slice(from,i)+next;from=i+1}
  }
  return from?out+text.slice(from):text;
}
function localFormula(value,settings=book,index=settings.index){
  if(!settings.formulaLanguage&&!settings.formulaSyntax)return value;
  const text=inputText(value);
  if(!text.startsWith('='))return value;
  return formulaPunctuation(spellFormula(text,settings,true,index),settings,true);
}
function workbookFormula(value,settings=book,index=settings.index){
  if(!settings.formulaLanguage&&!settings.formulaSyntax)return value;
  const text=inputText(value);
  if(!text.startsWith('='))return value;
  return spellFormula(formulaPunctuation(text,settings,false),settings,false,index);
}

// Some picker examples include an explanation or a second formula. Restrict
// translation to the calls so the punctuation in that prose stays intact.
function* exampleCalls(text){
  let from=0;
  for(const frame of functionFrames(text,',')){
    if(frame.start<from||frame.close==null||text.slice(frame.start,frame.open)!==frame.name||!builtInFunctions.has(frame.name))continue;
    yield frame;from=frame.end;
  }
}
function localizedExample(text,settings=book){
  if(!settings.formulaLanguage&&!settings.formulaSyntax)return text;
  let out='',from=0;
  for(const {start,end} of exampleCalls(text)){
    out+=text.slice(from,start)+localFormula('='+text.slice(start,end),settings).slice(1);
    from=end;
  }
  return out+text.slice(from);
}

// Do not turn a date, a list of codes, a quoted literal or a string result
// into a number. Accept grouped digits only with an explicit decimal comma.
function numberEntry(value){
  if(book.formulaSyntax!=='decimalComma'||!value.includes(','))return value;
  const match=/^([+-]?)(\d{1,3}(?:[. \u00a0\u202f]\d{3})+|\d*),(\d+)((?:[Ee][-+]?\d+)?%?)$/.exec(value);
  return match?match[1]+(match[2].replace(/\D/g,'')||'0')+'.'+match[3]+match[4]:value;
}
function showEntryNumber(value){
  if(book.formulaSyntax!=='decimalComma'||!/^[-+]?\d*\.\d+(?:[Ee][-+]?\d+)?%?$/.test(value))return value;
  return value.replace('.',',');
}
function showNumberSeparators(text,style){
  if(book.formulaSyntax!=='decimalComma'||!/[.,]/.test(text))return text;
  const fmt=decimalFormat(style);
  if(fmt&&(Codec.SSF.is_date(fmt)||/"[^"]*\d[.,]\d[^"]*"/.test(fmt)))return text;
  return text.replace(/(\d)([.,])(?=\d)/g,(_,n,ch)=>n+(ch==='.'?',':'.'));
}
// The rule, validation and name editors accept expressions with or
// without an initial equals sign, and store their expressions without it.
function localExpression(body,index=book.index){
  return localFormula('='+body,book,index).slice(1);
}
function savedExpression(text,index=book.index){
  return workbookFormula('='+text.trim().replace(/^=/,'').trim(),book,index).slice(1);
}

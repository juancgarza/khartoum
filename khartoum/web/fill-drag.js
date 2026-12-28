"use strict";
// Built-in day/month lists follow the workbook locale and recognize English
// too. The second entry determines direction and the list wraps at either end.
const fillLists=new Map();
function calendarLists(lang){
  if(!fillLists.has(lang)){
    const lists=[];
    for(const unit of ['weekday','month'])for(const width of ['long','short']){
      const format=new Intl.DateTimeFormat(lang,{[unit]:width,timeZone:'UTC'});
      lists.push(seq(unit==='month'?12:7).map(i=>format.format(new Date(
        unit==='month'?Date.UTC(2024,i,1):Date.UTC(2024,0,7+i)))));
    }
    if(lang==='en')lists.push(['Q1','Q2','Q3','Q4'],['1st Quarter','2nd Quarter','3rd Quarter','4th Quarter']);
    fillLists.set(lang,lists);
  }
  return fillLists.get(lang);
}
function listSeries(texts,lists){
  const fold=text=>text.trim().toLowerCase().replace(/\.$/,'');
  const first=texts[0],a=fold(first);
  if(!a)return;
  for(const labels of lists){
    const words=labels.map(fold),start=words.indexOf(a);
    if(start===-1)continue;
    const n=words.length,step=texts.length===1?1:words.indexOf(fold(texts[1]))-start;
    const at=i=>((start+i*step)%n+n)%n;
    if(texts.some((v,i)=>words[at(i)]!==fold(v)))continue;
    return i=>{
      let word=labels[at(i)];
      if(!first.endsWith('.'))word=word.replace(/\.$/,'');
      if(first===first.toUpperCase())return word.toUpperCase();
      if(first===first.toLowerCase())return word.toLowerCase();
      if(first[0]===first[0].toUpperCase())return word[0].toUpperCase()+word.slice(1);
      return word;
    };
  }
}
function autoLabel(values){
  if(!values[0])return;
  const lang=book.calendarLanguage||'en';
  const match=listSeries(values,lang==='en'?calendarLists(lang):[...calendarLists(lang),...calendarLists('en')]);
  if(match)return match;
  const parts=values.map(v=>/^(.*?)(\d+)(\D*)$/u.exec(v));
  if(!parts[0])return;
  const [,prefix,number,suffix]=parts[0];
  if(parts.some(p=>!p||p[1]!==prefix||p[3]!==suffix||!Number.isSafeInteger(+p[2])))return;
  const pad=number.startsWith('0')?number.length:0,base=+number,step=parts.length===1?1:+parts[1][2]-base;
  if(parts.some((p,j)=>+p[2]!==base+j*step))return;
  return i=>{
    const n=base+i*step;
    if(!Number.isSafeInteger(n))throw Error('The numbered label is too large.');
    return prefix+(n<0?'-':'')+String(Math.abs(n)).padStart(pad,'0')+suffix;
  };
}
function dragPatterns(src,dest,control){
  const [l,t,r,d]=src,v=t!==dest[1]||d!==dest[3],h=l!==dest[0]||r!==dest[2];
  if(v===h)return;
  const patterns=new Map(),lines=[],pending=[];
  const first=dest[v?1:0],from=first-(v?t:l),count=dest[v?3:2]-first+1;
  const length=v?d-t+1:r-l+1;
  for(let lane=v?l:t;lane<=(v?r:d);lane++){
    const point=i=>v?[lane,t+i]:[l+i,lane];
    const [sx,sy]=point(0);
    const fields=seq(length).map(i=>{
      const [x,y]=point(i);
      // A suffix can be part of a styled title or a phonetic annotation.
      // Preserve its run boundaries and copy the original text verbatim.
      const addr=ref(x,y);
      if(current().runs?.[addr]||current().readings?.[addr]||current().pictures?.[addr])return;
      if(concealedCell(current(),x,y)||inputText(raw(x,y)).startsWith('='))return;
      return model.getCell(book.index,y+1,x+1);
    });
    if(fields.every(field=>field?.type===1)){
      const date=fillDateAt(sx,sy);
      if(control?(length>1||date):(length<2&&!date))continue;
      const seeds=fields.map(entry=>+entry.text);
      lines.push({seeds,mode:date?'calendar':length>1?'fit':'linear',step:1,stop:'',from,count});
      pending.push({lane,date});
    }else if(!control&&fields.every(field=>field?.type===2)){
      const label=autoLabel(fields.map(field=>field.text));
      if(label)patterns.set(lane,{read:i=>excelLiteral(label(i+from))});
    }
  }
  seriesNumbers(lines).forEach((values,j)=>{
    const {lane,date}=pending[j];
    patterns.set(lane,{date,read:i=>seriesValue(values[i])});
  });
  return (x,y)=>{
    const pattern=patterns.get(v?x:y);
    if(pattern)return {value:pattern.read((v?y:x)-first),date:pattern.date};
  };
}

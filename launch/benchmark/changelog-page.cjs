// The public notes have one source, CHANGELOG.md. Support only the headings,
// flat lists, simple tables, emphasis, code and links used by that document.
// No raw HTML or runtime Markdown interpreter is needed.
'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const root=path.resolve(__dirname,'../..');
const site='https://khartoum.jcgarzar.workers.dev/';
const repo='https://github.com/juancgarza/khartoum/';
const film='launch/output/Horsepower/One-Horsepower';
const md=()=>fs.readFileSync(path.join(root,'CHANGELOG.md'),'utf8');
const local=file=>fs.readFileSync(path.join(__dirname,file),'utf8');
const escape=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
const slug=s=>s.toLowerCase().replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'');
const medium=new Intl.DateTimeFormat('en-GB',{day:'numeric',month:'short',year:'numeric',timeZone:'UTC'});

function destination(target){
  let href=target;
  if(href.startsWith(site))href=href.slice(site.length-1);
  else if(!href.startsWith('https://')){
    assert(/^[\w./-]+(?:#[\w.-]+)?$/.test(href)&&!href.startsWith('/')&&!href.includes('..'),href);
    const name=href.split('#')[0];
    const stat=fs.lstatSync(path.join(root,name));
    assert(stat.isFile()||stat.isDirectory(),name);
    if(name===film+'.xlsx'){
      href='One-Horsepower.xlsx';
    }else if(name==='benchmarks/compatibility.html')href='/compatibility/';
    else href=repo+(stat.isDirectory()?'tree':'blob')+'/main/'+href;
  }
  return href;
}
function link(text,target){
  const href=destination(target),download=href==='One-Horsepower.xlsx'?' download':'';
  return '<a href="'+escape(href)+'"'+download+'>'+escape(text)+'</a>';
}
function portableNotes(source){
  // A reader saving just the Markdown file has no adjacent repository tree.
  return source.replace(/\]\(([^\s)]+)\)/g,(_,target)=>
    ']('+new URL(destination(target),site+'changelog/').href+')');
}
function inline(source){
  const tokens=/`([^`\n]+)`|\*\*([^*\n]+)\*\*|\[([^\]\n]+)\]\(([^\s)]+)\)/g;
  let html='',last=0;
  for(const match of source.matchAll(tokens)){
    html+=escape(source.slice(last,match.index));
    const [,code,strong,label,target]=match;
    html+=code?'<code>'+escape(code)+'</code>':strong?'<strong>'+escape(strong)+'</strong>':link(label,target);
    last=match.index+match[0].length;
  }
  return html+escape(source.slice(last));
}
function table(block){
  const [fields,rule,...rows]=block.split('\n').map(line=>{
    assert(line.startsWith('|')&&line.endsWith('|'),line);
    return line.slice(1,-1).split('|').map(x=>x.trim());
  });
  assert(rule?.length===fields.length&&rule.every(s=>/^:?-{3,}:?$/.test(s)));
  const row=(cells,header)=>{
    assert.equal(cells.length,fields.length,'Changelog table width');
    return '<tr>'+cells.map((s,i)=>{
      const th=header||i===0;
      return (th?'<th scope="'+(header?'col':'row')+'">':'<td>')+inline(s)+(th?'</th>':'</td>');
    }).join('')+'</tr>';
  };
  return '<table><thead>'+row(fields,true)+'</thead><tbody>'+rows.map(r=>row(r,false)).join('')+'</tbody></table>';
}
const video=`<a class="still" href="/changelog/#one-horsepower"><img src="horse.jpg" width="1280" height="720" alt="Watch One Horsepower"></a>
<figure>
  <video controls playsinline preload="none" width="1280" height="720" poster="horse.jpg" aria-label="One Horsepower, a 36-second film">
    <source src="stream/movie.m3u8" type="application/vnd.apple.mpegurl">
    <source src="horse.mp4" type="video/mp4">
    <source src="horse.webm" type="video/webm">
    <track src="horse.vtt" kind="captions" label="English" srclang="en">
    <a href="horse.mp4">Watch One Horsepower</a>
  </video>
  <figcaption><span>Bloodshot · 00:36</span>
    <a href="horse.mp4" download="One-Horsepower-720p.mp4">Film ↓</a>
    <a href="One-Horsepower.zip" download>Playable worksheet ↓</a></figcaption>
</figure>`;
function notes(source){
  const [title,links,intro,...blocks]=source.trim().replaceAll('\r\n','\n').split(/\n{2,}/);
  assert.equal(title,'# Khartoum changelog');
  const dates=[],anchors=new Set();
  const body=[];
  let date;
  for(const block of blocks){
    if(block.startsWith('## ')){
      const [,iso,headline]=block.match(/^## (\d{4}-\d\d-\d\d) · (.+)$/)||[];
      const day=new Date(iso+'T00:00:00Z');
      assert(iso&&Number.isFinite(day.getTime())&&day.toISOString().startsWith(iso),block);
      assert(!date||iso<date,'Order the releases by date, newest first.');
      if(date)body.push('</article>');
      date=iso;
      const time='<time datetime="'+date+'">'+medium.format(day)+'</time>';
      dates.push('<a href="#'+date+'">'+time+'<span>'+escape(headline)+'</span></a>');
      body.push('<article id="'+date+'" aria-labelledby="d'+date+'"><a class="permalink" href="#'+date+'">'+time+
        ' <span aria-hidden="true">#</span></a><h2 id="d'+date+'">'+escape(headline)+'</h2>');
      continue;
    }
    assert(date,'Start with a dated release');
    if(block.startsWith('### ')){
      const label=block.slice(4);
      assert(!label.includes('\n'));
      const anchor=slug(label);
      const id=anchors.has(anchor)?date+'-'+anchor:anchor;
      assert(id&&!anchors.has(id),id);
      anchors.add(id);
      body.push('<h3 id="'+id+'"><a href="#'+id+'">'+escape(label)+'</a></h3>');
      if(id==='one-horsepower')body.push(video);
    }else if(block.startsWith('- ')){
      body.push('<ul>'+block.split('\n').map(line=>{
        assert(line.startsWith('- '),line);
        return '<li>'+inline(line.slice(2))+'</li>';
      }).join('')+'</ul>');
    }else if(block.startsWith('|'))body.push(table(block));
    else{
      assert(!block.startsWith('#')&&!block.includes('\n'),block);
      body.push('<p>'+inline(block)+'</p>');
    }
  }
  assert(dates.length&&anchors.has('one-horsepower'));
  return {INTRO:inline(intro),LINKS:inline(links),INDEX:dates.join('\n'),BODY:[...body,'</article>'].join('\n')};
}
function render(source=md()){
  const parts={...notes(source),CSS:local('changelog.css')};
  return local('changelog.html').replace(/@@([A-Z]+)@@/g,(_,key)=>{
    assert(Object.hasOwn(parts,key),key);
    return parts[key];
  });
}
function publish(out,write,headers){
  const cache=path.join(root,'launch/.cache/benchmark');
  fs.mkdirSync(path.join(out,'dist-cloudflare','changelog'));
  const source=md();
  write('changelog/index.html',render(source));
  write('changelog/CHANGELOG.md',portableNotes(source));
  for(const name of ['horse.mp4','horse.webm','horse.jpg','One-Horsepower.zip']){
    write('changelog/'+name,fs.readFileSync(path.join(cache,name)));
  }
  write('changelog/horse.vtt',fs.readFileSync(path.join(root,film+'.vtt')));
  write('changelog/One-Horsepower.xlsx',fs.readFileSync(path.join(root,film+'.xlsx')));
  headers.push('/changelog/*',"  Content-Security-Policy: default-src 'none'; media-src 'self'; img-src 'self'; style-src 'unsafe-inline'; font-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'none'");
  for(const [file,type] of [['CHANGELOG.md','text/markdown; charset=utf-8'],['Khartoum-Changelog.pdf','application/pdf'],['One-Horsepower.zip','application/zip'],
    ['One-Horsepower.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet']]){
    headers.push('/changelog/'+file,'  Content-Type: '+type,'  Content-Disposition: attachment; filename="'+file+'"');
  }
}
module.exports={publish,render,portableNotes};

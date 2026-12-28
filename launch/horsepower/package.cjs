// Build a small publishing kit or a reproducible source tree from a Khartoum
// checkout. Use explicit lists so a local profile or mix session cannot leak.
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const {createHash}=require('node:crypto');
const {finished}=require('node:stream/promises');
const zip=require('../../khartoum/web/node_modules/archiver');
const root=path.resolve(__dirname,'../..');
const work=path.resolve(__dirname,'../.cache/bloodshot');
const out=path.resolve(__dirname,'../output/Horsepower');
const base='One-Horsepower';
const files=dir=>fs.readdirSync(dir).sort();
const licenses=[
  ['khartoum/web/fonts/Anton-OFL.txt','Anton-OFL.txt'],
  ['khartoum/web/fonts/OpenMono-OFL.txt','OpenMono-OFL.txt'],
  ['khartoum/web/lucide-license.txt','lucide-license.txt']
];
async function archive(kind){
  if(!['kit','source'].includes(kind))throw Error('Use source, kit or both.');
  const list=new Map();
  function item(from,to){
    if(list.has(to))throw Error('Duplicate '+to);
    if(!fs.statSync(from).isFile()||!fs.statSync(from).size)throw Error('Missing content '+from);
    list.set(to,from);
  }
  if(kind==='source'){
    item(path.join(__dirname,'README.md'),'README.md');
    for(const name of files(__dirname)){
      if(!/^(?:Containerfile|[a-zA-Z0-9_-]+\.(?:blood|cjs|sh|md|html))$/.test(name))continue;
      item(path.join(__dirname,name),'launch/horsepower/'+name);
    }
    const picked=['gallop.tsv','mark.png','desktop.png','table.png','numbers.png','door.png','mobile.mov',
      base+'.flac',...Array.from({length:60},(_,i)=>'screens/f'+(174+i)+'.png')];
    for(const entry of picked)item(path.join(work,entry),'launch/.cache/bloodshot/'+entry);
  }else{
    for(const suffix of ['-X.mp4','.mp4','-Vertical.mp4','.png','-Vertical.png','.srt','.vtt','.html','.xlsx','.khartoum']){
      item(path.join(out,base+suffix),base+suffix);
    }
    for(const doc of ['Start-here.txt','Launch-post.txt'])item(path.join(out,doc),doc);
    for(const file of ['blood-dependencies.md','blood-unicode.txt','fflate.txt','frac.txt','ssf.txt']){
      item(path.join(root,'licenses',file),'Notices/'+(file==='blood-unicode.txt'?'UNICODE-LICENSE.txt':file));
    }
  }
  for(const [src,name] of licenses)item(path.join(root,src),'Notices/'+name);
  item(path.join(work,'studio','LICENSE'),'Notices/LICENSE');
  const destination=path.join(out,base+'-'+kind+'.zip');
  const partial=destination+'.partial.zip';
  const writer=fs.createWriteStream(partial);
  const done=finished(writer);
  const z=zip('zip',{zlib:{level:6}});
  z.on('error',err=>writer.destroy(err));
  z.on('warning',err=>writer.destroy(err));
  z.pipe(writer);
  const date=new Date('2026-12-26T00:00:00Z');
  const checks=[];
  for(const [name,src] of list){
    const bytes=fs.readFileSync(src);
    const digest=createHash('sha256').update(bytes).digest('hex');
    checks.push(digest+'  '+name);
    z.append(bytes,{name,date,mode:name.endsWith('.sh')?0o755:0o644,store:/\.(?:flac|png|mov|mp4|xlsx)$/.test(name)});
  }
  z.append(checks.join('\n')+'\n',{name:'SHA256SUMS',date,mode:0o644});
  await Promise.all([z.finalize(),done]);
  fs.renameSync(partial,destination);
  console.log(path.basename(destination),list.size,'files + manifest,',(z.pointer()/1e6).toFixed(2),'MB');
}
(async()=>{
  const targets=process.argv.slice(2);
  for(const choice of targets.length?targets:['source','kit'])await archive(choice);
})().catch(err=>{console.error(err);process.exitCode=1});

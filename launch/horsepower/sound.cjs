// Sound-supplied close mic voice, original music and three reels of Foley.
// Trim against the picture clock. Preserve headroom until the single final
// loudness pass. No lossy audio intermediates.
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const {spawnSync}=require('node:child_process');
const dir=path.resolve(__dirname,'../.cache/bloodshot');
const stems=path.resolve(__dirname,'../.sound/horsepower');
const names=['Narration','Score','Foley','Hooves','Rush'];
const inputs=names.flatMap(key=>{
  const folder=path.join(stems,key);
  const file=fs.readdirSync(folder).find(f=>f.endsWith('.wav'));
  if(!file)throw Error('No source for '+key);
  return ['-i',path.join(folder,file)];
});
const graph=[],clips=[];
function clip(id,from,to,at,db,gainR=1,pitch=1,extra='anull',gainL=1){
  const key='s'+clips.length;
  const delay=Math.round(at*48000);
  const treatment=['atrim=start='+from+':end='+to,'asetpts=PTS-STARTPTS',
    'aformat=sample_fmts=fltp:sample_rates=48000:channel_layouts=stereo'];
  if(pitch!==1)treatment.push('asetrate='+Math.round(48000*pitch),'aresample=48000');
  treatment.push(extra,'volume='+db+'dB');
  if(gainL!==1||gainR!==1)treatment.push('pan=stereo|c0='+gainL+'*c0|c1='+gainR+'*c1');
  treatment.push('adelay='+delay+'S:all=1');
  graph.push('['+names.indexOf(id)+':a]'+treatment.join(',')+'['+key+']');
  clips.push('['+key+']');
}
// The score catches the word "eight" and lands on the second cut.
// Leave the long pause after "zero" intact.
clip('Narration',0,36,0,4.5,1,1,[
  'highpass=f=83','equalizer=f=2550:t=q:w=0.92:g=1.1','volume=16dB',
  'acompressor=threshold=0.127:ratio=2.65:attack=6:release=130:makeup=1.67:knee=3',
  'agate=threshold=0.012:range=0.0625:ratio=2.8:attack=4:release=95:knee=1.6:detection=rms',
  "volume='if(between(t,14.35,15.5)+between(t,19.9,21.9)+between(t,32.1,32.85),1.4,1)':eval=frame"].join(','));
clip('Score',0,21.5,0,-9.6,1,1,'afade=out:st=21.2:d=0.3');
clip('Score',21.5,32.8,21.8,-2.4,1,1,"volume='0.365+0.635*clip((t-2.18)/0.38,0,1)':eval=frame,afade=in:d=0.18,afade=out:st=9.35:d=0.25");
clip('Score',33,36,33,0.75);
// Tight individual hoof attacks at the measured frame crossings. For the
// backwards walk run each attack in reverse and line up its release.
const rows=fs.readFileSync(path.join(dir,'gallop.tsv'),'utf8').trim().split('\n').map(s=>s.split('\t').map(Number));
const shoes=[[6.839,6.956],[8.081,8.205],[10.148,10.266],[9.748,9.876]];
for(let i=1;i<939;i++){
  const row=rows[i];
  for(let j=0;j<4;j++){
    const phase=row[j+2], prev=rows[i-1][j+2];
    if(Math.abs(phase-prev)<0.5)continue;
    const reverse=phase>prev, racing=i>=729;
    const pitch=racing?0.86+j*.04:reverse?0.687:0.615+j*.041;
    const [a,b]=shoes[j];
    const level=racing?-2.4:i<174?-5.5:i<288?-16:reverse?-9:-12.7;
    const end=(b-a)/pitch;
    const accent=['highpass=f=48','afade=in:st=0:d=0.006','afade=out:st='+(end-0.025)+':d=0.024'];
    if(reverse)accent.push('areverse');
    clip('Hooves',a,b,Math.max(0,i/30-(reverse?end-0.043:0.034)),level,j%2?0.80:1,pitch,accent.join(','),j%2?1:0.84);
  }
}
// Finger on key, click of relay, horse, and the set breaking apart.
function tap(at,db=-6,rate=1,n=0){
  const t=[0.015,2.236,4.165,5.277,6.449][n];
  clip('Foley',t,t+0.27,at-0.064/rate,db,0.99,rate);
}
clip('Hooves',0.446,1.518,2.795,-2.6,0.87,0.981,'lowpass=f=3650,afade=out:st=0.331:d=0.25:curve=qua');
clip('Rush',0,1.97,2.275,-21,1,1.19);
clip('Rush',0,1.98,5.289,-12.4,1,1.21);
tap(7.71,-8,1.01,1);
tap(9.603,-10,1.15,4);
for(let j=0;j<4;j++)tap(9.87+j*0.195,-16,1.04+0.09*j,2);
tap(13.60,-7.5,0.89,3);
tap(15.602,-8.7,1.13,4);
tap(16.199,-4.9,0.79,1);
clip('Hooves',0.45,1.52,16.816,-2.6,0.78,0.81,'afade=out:st=0.408:d=0.248');
tap(18.202,-9,1.09,2);tap(18.369,-7,0.83,3);
clip('Foley',12.072,13.81,19.175,-5.5,1,0.81,'afade=out:st=0.181:d=0.294:curve=exp');
tap(22.336,-7.4,0.964,4);
tap(24.065,-4.8,0.872,3);
clip('Rush',0.013,1.835,23.884,-11,1,1.062);
clip('Hooves',4.81,11.90,24.302,-6.9,1,1.019,'afade=in:d=0.23,afade=out:st=6.77:d=0.18');
clip('Rush',0.035,1.56,25.492,-8.7,1,1.23);
clip('Rush',8.02,11.1,26.101,-12.0,1,1.12);
clip('Rush',3.025,5.998,28.398,-1.3,1,0.976);
clip('Rush',0.03,1.609,29.936,-6.1,1,1.15);
clip('Foley',9.289,11.58,31.203,4.5,1,1.04,'afade=out:st=0.454:d=0.409:curve=qua');
clip('Foley',12.075,13.35,31.683,-0.6,1,0.92,'afade=out:st=0.23:d=0.373:curve=exp');
tap(33.356,-3.1,1.0,1);
clip('Rush',11.406,11.952,33.335,-6,1,0.98);
clip('Hooves',0.386,1.875,34.382,-3.0,0.94,0.95,'afade=out:st=0.46:d=0.31');
const raw=path.join(dir,'premix.wav'),output=path.join(dir,'One-Horsepower.flac');
graph.push(clips.join('')+'amix=inputs='+clips.length+':normalize=0:duration=longest,atrim=end=36,afade=in:st=0.028:d=0.063,afade=out:st=35.79:d=0.21[master]');
function run(args){
  const r=spawnSync('ffmpeg',['-nostdin','-hide_banner','-nostats','-loglevel','info','-y',...args],{encoding:'utf8',maxBuffer:2500000});
  if(r.status!==0)throw Error(r.stderr.slice(-2000));
  return r.stderr;
}
const file=path.join(dir,'mix-filter.txt');
fs.writeFileSync(file,graph.join(';\n'));
run([...inputs,'-filter_complex_script',file,'-map','[master]','-c:a','pcm_f32le',raw]);
const norm='loudnorm=I=-15.5:TP=-1.7:LRA=9';
const scan=run(['-i',raw,'-af',norm+':print_format=json','-f','null','-']);
const stats=JSON.parse(scan.slice(scan.lastIndexOf('{')));
const options=['measured_I='+stats.input_i,'measured_LRA='+stats.input_lra,'measured_TP='+stats.input_tp,'measured_thresh='+stats.input_thresh,'offset='+stats.target_offset,'linear=true'];
const report=run(['-i',raw,'-af',norm+':'+options.join(':')+':print_format=summary','-ar','48000','-sample_fmt','s32','-c:a','flac','-compression_level','8',output]);
console.log(clips.length,'events\n'+report.slice(report.lastIndexOf('Input Integrated:')));

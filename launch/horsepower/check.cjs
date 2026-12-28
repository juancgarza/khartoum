'use strict';
// Validate the generated frame set, or inspect a delivered movie without
// relying on its file extension or the duration in the container metadata.
const fs=require('node:fs');
const assert=require('node:assert/strict');
const path=require('node:path');
const {execFileSync}=require('node:child_process');
const [mode,source,format='wide']=process.argv.slice(2);
const upright=format==='vertical';
const w=upright?1080:1920,h=upright?1920:1080;
const sum=1080;
if(mode==='opt-in'){
  // The MOV muxer can enable the only text track even with -disposition:s 0.
  // Clear just track_enabled in the subtitle track header. The length,
  // samples, seek offsets and track_in_movie flag stay intact.
  const file=fs.readFileSync(source);
  function children({start,end}){
    const entries=[];
    for(let pos=start;pos<end;){
      assert.ok(end-pos>=8);
      const type=file.toString('ascii',pos+4,pos+8);
      const size=file.readUInt32BE(pos),header=size===1?16:8;
      const span=size===1?Number(file.readBigUInt64BE(pos+8)):size||end-pos;
      assert.ok(span>=header&&pos+span<=end);
      entries.push({type,start:pos+header,end:pos+span});
      pos+=span;
    }
    return entries;
  }
  function child(box,name){
    const entries=children(box).filter(b=>b.type===name);
    assert.equal(entries.length,1,name);
    return entries[0];
  }
  const moov=child({start:0,end:file.length},'moov');
  const targets=children(moov).filter(b=>b.type==='trak').filter(track=>{
    const h=child(child(track,'mdia'),'hdlr');
    assert.ok(h.end-h.start>=12);
    return ['sbtl','subt','text'].includes(file.toString('ascii',h.start+8,h.start+12));
  });
  assert.equal(targets.length,1);
  const header=child(targets[0],'tkhd');
  assert.ok(header.end-header.start>=4);
  const pos=header.start+3;
  if(file[pos]&1){
    const fd=fs.openSync(source,'r+');
    try{assert.equal(fs.writeSync(fd,Buffer.of(file[pos]&0xfe),0,1,pos),1)}
    finally{fs.closeSync(fd)}
  }
}else if(mode==='frames'){
  const header=Buffer.alloc(24),trailer=Buffer.alloc(8),bad=[];
  for(let n=0;n<sum;n++){
    const name=path.join(source,'f'+n+'.png');
    let fd;
    try{
      fd=fs.openSync(name,'r');
      const size=fs.fstatSync(fd).size;
      assert.equal(fs.readSync(fd,header,0,24,0),24);
      assert.equal(header.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
      assert.equal(header.readUInt32BE(16),w);
      assert.equal(header.readUInt32BE(20),h);
      assert.equal(fs.readSync(fd,trailer,0,8,size-8),8);
      assert.equal(trailer.subarray(0,4).toString('ascii'),'IEND');
    }catch(err){bad.push(n)}
    finally{if(fd!==undefined)fs.closeSync(fd)}
  }
  assert.equal(bad.length,0,bad.length+' missing, damaged or wrong-sized frames. First indices '+bad.slice(0,18).join(', '));
  console.log(source,'contains',sum,'complete PNG frames at',w+'x'+h);
}else if(mode==='movie'){
  const p=JSON.parse(execFileSync('ffprobe',['-v','error','-count_frames','-show_streams','-show_format','-of','json',source]));
  const v=p.streams.filter(s=>s.codec_type==='video'),a=p.streams.filter(s=>s.codec_type==='audio');
  const s=p.streams.filter(s=>s.codec_type==='subtitle');
  assert.equal(v.length,1);assert.equal(a.length,1);
  assert.deepEqual([v[0].width,v[0].height],[w,h]);
  assert.equal(v[0].codec_name,'h264');assert.equal(v[0].pix_fmt,'yuv420p');
  for(const tag of ['color_space','color_transfer','color_primaries'])assert.equal(v[0][tag],'bt709');
  assert.equal(v[0].color_range,'tv');
  assert.equal(v[0].avg_frame_rate,'30/1');assert.equal(v[0].r_frame_rate,'30/1');
  assert.equal(+v[0].nb_read_frames,sum);
  assert.equal(a[0].codec_name,'aac');assert.equal(a[0].channels,2);assert.equal(+a[0].sample_rate,48000);
  for(const stream of [v[0],a[0]]){
    assert.ok(Math.abs(Number(stream.start_time))<.001);
    assert.ok(Math.abs(Number(stream.duration)-36)<.002);
  }
  assert.equal(s.length,format==='master'?1:0);
  if(s.length){
    assert.equal(s[0].codec_name,'mov_text');
    assert.equal(s[0].tags.language,'eng');
    assert.equal(s[0].disposition.default,0);
    const read=execFileSync('ffmpeg',['-v','error','-xerror','-nostdin','-i',source,'-map','0:s:0','-f','srt','pipe:1'],{encoding:'utf8'});
    const planned=fs.readFileSync(path.join(__dirname,'../output/Horsepower/One-Horsepower.srt'),'utf8');
    const normalize=x=>x.replaceAll('\r','').trim();
    assert.equal(normalize(read),normalize(planned),'Caption round trip');
  }
  const header=fs.readFileSync(source).subarray(0,1024*1024);
  assert.ok(header.indexOf('moov')>=0 && (header.indexOf('mdat')<0 || header.indexOf('moov')<header.indexOf('mdat')));
  execFileSync('ffmpeg',['-v','error','-xerror','-nostdin','-threads','2','-i',source,'-map','0:v:0','-map','0:a:0','-f','null','-'],{stdio:'inherit'});
  console.log(path.basename(source),w+'x'+h,'30 fps',v[0].nb_read_frames,'frames ·',a[0].duration+'s ·',
    'H.264 + AAC ·',(Number(p.format.size)/1e6).toFixed(1),'MB');
}else throw Error('Use check.cjs frames|movie|opt-in PATH wide|master|vertical');

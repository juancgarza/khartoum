// Workers static assets return the entire MP4 for a Range request. Offer
// native HLS players small, independently fetchable fragments instead. This
// keeps the site static and the MP4 and WebM downloads unchanged.
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const assert=require('node:assert/strict');
const {execFileSync}=require('node:child_process');

const index='movie.m3u8';
const type=name=>name.endsWith('.m3u8')?'application/vnd.apple.mpegurl':
  name.endsWith('.m4s')?'video/iso.segment':'video/mp4';
function inspect(folder,seconds){
  const list=fs.readFileSync(path.join(folder,index),'utf8');
  assert(list.startsWith('#EXTM3U')&&list.trimEnd().endsWith('#EXT-X-ENDLIST'));
  assert(list.includes('#EXT-X-PLAYLIST-TYPE:VOD')&&list.includes('#EXT-X-INDEPENDENT-SEGMENTS'));
  assert(!list.includes('BYTERANGE'));
  assert.deepEqual(list.match(/URI="[^"]*"/g),['URI="init.mp4"']);
  const segments=list.split(/\r?\n/).filter(line=>line&&!line.startsWith('#'));
  const times=[...list.matchAll(/^#EXTINF:([.\d]+),/gm)].map(m=>Number(m[1]));
  assert.equal(segments.length,times.length);
  assert(times.every(d=>d>0&&d<=6.1),'Unexpected keyframe interval');
  assert(Math.abs(times.reduce((n,s)=>n+s,0)-seconds)<.08);
  const names=[index,'init.mp4',...segments];
  assert.deepEqual([...names].sort(),fs.readdirSync(folder).sort());
  segments.forEach((name,i)=>assert.equal(name,'part-'+String(i).padStart(3,'0')+'.m4s'));
  for(const name of names){
    const stat=fs.lstatSync(path.join(folder,name));
    assert(stat.isFile()&&stat.size>0&&stat.size<5*1024*1024,name);
  }
  return names;
}
function packets(file){
  const args=['-v','error','-protocol_whitelist','file','-count_packets','-show_entries',
    'stream=codec_name,width,height,nb_read_packets','-of','json',file];
  const {streams}=JSON.parse(execFileSync('ffprobe',args,{encoding:'utf8'}));
  assert.deepEqual(streams.map(s=>s.codec_name),['h264','aac']);
  for(const stream of streams)assert(Number(stream.nb_read_packets)>0);
  return streams;
}
function publish(dist,headers,route,source,seconds){
  const folder=path.join(dist,route,'stream');
  fs.mkdirSync(folder);
  execFileSync('ffmpeg',['-nostdin','-v','error','-i',path.join(dist,route,source),
    '-map','0:v:0','-map','0:a:0','-map_metadata','-1','-map_chapters','-1','-c','copy',
    '-f','hls','-hls_segment_type','fmp4','-hls_fmp4_init_filename','init.mp4',
    '-hls_playlist_type','vod','-hls_flags','independent_segments','-hls_time','4',
    '-hls_segment_filename','part-%03d.m4s',index],{cwd:folder});
  const names=inspect(folder,seconds);
  assert.deepEqual(packets(path.join(folder,index)),packets(path.join(dist,route,source)));
  for(const name of names)headers.push('/'+route+'/stream/'+name,'  Content-Type: '+type(name));
}
module.exports={inspect,publish,type};

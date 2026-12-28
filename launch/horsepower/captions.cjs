'use strict';
// Frame boundaries on the 30fps delivery clock. The text export also
// carries acoustic events for a listener who has muted the player.
const fs=require('node:fs'),path=require('node:path');
const out=path.resolve(__dirname,'../output/Horsepower');
const work=path.resolve(__dirname,'../.cache/bloodshot');
for(const d of [out,work])fs.mkdirSync(d,{recursive:true});
const lines=[
  [7,46,'My spreadsheet has exactly'],
  [46,87,'one horsepower.'],
  [91,107,'[Horse snorts]',0],
  [109,150,'His name’s Khartoum.'],
  [174,220,'Here. I’ll show you.'],
  [237,280,'Each row is a frame.'],
  [290,332,'And these four columns',1],
  [332,354,'tell Bloodshot',1],
  [354,389,'where to put each hoof.',1],
  [413,467,'Cell B2 sets his speed.'],
  [483,505,'Zero.'],
  [508,539,'[A snort, then a single plucked note]',0],
  [544,572,'Minus one.'],
  [575,597,'[Bell dings]',0],
  [599,659,'I don’t think horses do that.'],
  [676,710,'Let’s try…'],
  [719,741,'eight.'],
  [744,834,'[Strings swell over galloping hooves]',0],
  [853,896,'[Glass shatters]',0],
  [939,966,'[Metal clatters. A bell rings.]',0],
  [967,987,'Okay.'],
  [989,1009,'Undo.'],
  [1033,1071,'[Horse snorts]',0],
];
function timecode(frame,style){
  const rate=style==='ass'?100:1000, ticks=Math.round(frame*rate/30);
  const seconds=String(Math.floor(ticks/rate)).padStart(2,'0');
  return (style==='ass'?'0':'00')+':00:'+seconds+(style==='srt'?',':'.')+String(ticks%rate).padStart(style==='ass'?2:3,'0');
}
for(const kind of ['srt','vtt']){
  const write=f=>timecode(f,kind);
  const captions=lines.map(([start,end,text],i)=>
    (kind==='srt'?(i+1)+'\n':'')+write(start)+' --> '+write(end)+'\n'+text+'\n').join('\n');
  fs.writeFileSync(path.join(out,'One-Horsepower.'+kind),(kind==='srt'?'':'WEBVTT\n\n')+captions);
}
const file=String.raw`[Script Info]
ScriptType: v4.00+
PlayResX: 1920
PlayResY: 1080
ScaledBorderAndShadow: yes
WrapStyle: 2
YCbCr Matrix: TV.709

[V4+ Styles]
Format: Name,Fontname,Fontsize,PrimaryColour,SecondaryColour,OutlineColour,BackColour,Bold,Italic,Underline,StrikeOut,ScaleX,ScaleY,Spacing,Angle,BorderStyle,Outline,Shadow,Alignment,MarginL,MarginR,MarginV,Encoding
Style: Voice,OpenMono,78,&H00F5FBFF,&H00FFFFFF,&H15100D12,&HFF100D12,-1,0,0,0,100,100,0,0,3,11,0,2,28,28,54,1

[Events]
Format: Layer,Start,End,Style,Name,MarginL,MarginR,MarginV,Effect,Text
`;
const dialogue=lines.filter(r=>r[3]!==0).map(([a,b,text,top])=>
  'Dialogue: 0,'+timecode(a,'ass')+','+timecode(b,'ass')+',Voice,,0,0,0,,{\\fad(40,60)'+(top?'\\an8\\pos(960,64)':'')+'}'+text);
fs.writeFileSync(path.join(work,'voice.ass'),file+dialogue.join('\n')+'\n');

// The portrait cut has space below the active formula. Keep the demonstration
// line above the mobile viewer so it never hides the frame or phase controls.
const breaks=new Map([
  ['My spreadsheet has exactly',String.raw`My spreadsheet\Nhas exactly`],
  ['I don’t think horses do that.',String.raw`I don’t think\Nhorses do that.`],
  ['Cell B2 sets his speed.',String.raw`Cell B2 sets\Nhis speed.`],
]);
const upright=file.replace('PlayResX: 1920','PlayResX: 1080').replace('PlayResY: 1080','PlayResY: 1920')
  .replace('Voice,OpenMono,78','Voice,OpenMono,76');
const cues=lines.filter(r=>r[3]!==0).map(([a,b,s])=>{
  const y=a===174 ? 493 : a>=288&&a<390 ? 1554 : 1496;
  return 'Dialogue: 0,'+timecode(a,'ass')+','+timecode(b,'ass')+',Voice,,0,0,0,,{\\fad(40,60)\\an5\\pos(540,'+y+')}'+(breaks.get(s)||s)
});
fs.writeFileSync(path.join(work,'vertical.ass'),upright+cues.join('\n')+'\n');

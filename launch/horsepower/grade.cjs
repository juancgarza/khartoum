'use strict';
// Accept RGB24 on stdin and emit the same number of full-range RGB24 frames.
// Keep identical timing and transfer functions for both compositions.
const fs=require('node:fs');
const linear=Float64Array.from({length:256},(_,i)=>{
  const y=i/255;
  return y<.04045 ? y/12.92 : ((y+.055)/1.055)**2.4;
});
const display=Uint8Array.from({length:32769},(_,i)=>{
  const x=i/32768;
  return Math.round(255*(x<.0031308 ? 12.92*x : 1.055*x**(1/2.4)-.055));
});
function encode(x){
  return display[Math.min(32768,Math.max(0,(x*32768+.5)|0))];
}
function ease(a,b,f){
  const q=Math.max(0,Math.min(1,(f-a)/(b-a)));
  return q*q*(3-2*q);
}
function optics(w,h){
  // A soft mask at each side of the lens tones down the door frame.
  const sides=Float64Array.from({length:w},(_,x)=>ease(.60,.87,Math.abs(x*2/w-1)));
  const floor=Float64Array.from({length:h},(_,y)=>.30+.70*ease(.19,.56,y/h));
  const outer=Float64Array.from({length:w},(_,x)=>ease(.25,.74,Math.abs(x*2/w-1)));
  const lower=Float64Array.from({length:h},(_,y)=>ease(.86,.60,y/h));
  const sky=Float64Array.from({length:h},(_,y)=>ease(.61,.23,y/h));
  return {w,h,sides,floor,sky,outer,lower};
}
function grade(frame,f,{w,h,sides,floor,sky,outer,lower}){
  // Preserve the paper, desktop, annotated gait diagram and end card.
  if((f>=174 && f<486) || (f>=672 && f<729) || f>=939)return;
  const charge=f>=729 && f<939;
  const under=ease(745,774,f)*ease(820,794,f);
  const shatter=ease(800,825,f)*ease(894,865,f);
  const onset=ease(10,33,f);
  const settle=ease(84,121,f);
  // Rein in hot reds on moving enamel. Roll off the highlights through
  // the tunnel and the flying paper. Open up to the light at sunset.
  let red=.16,curve=.075;
  if(f<33){
    red=.08+.34*onset;
    curve=.04+.16*onset;
  }else if(f<52){
    red=.88;
    curve=1.97;
  }else if(f<174){
    red=.42-.28*settle;
    curve=.20-.13*settle;
  }else if(charge){
    red=.59+.13*under+.15*shatter-.24*ease(861,891,f);
    curve=1.035+1.71*under+1.04*shatter-.75*ease(871,891,f);
  }
  // Flag the top of the lens as the rim passes between the running legs.
  const flag=f>=33 && f<52 ? 2.68 : f>=52 && f<70 ? .74*ease(70,52,f) : 0;
  const portrait=h>w && charge;
  const diagonal=portrait ? ease(729,742,f)*ease(789,767,f) : 0;
  const approach=portrait ? ease(791,809,f)*ease(857,841,f) : 0;
  if(portrait){
    // As the horse crosses the phone crop, the enamel fills the lens.
    // Bring the blue and green channels up through the whole diagonal move.
    red+=.28*diagonal+.35*ease(865,884,f);
    curve+=.48*ease(873,892,f);
  }
  // A small pool of light follows the numerals in B1 and B2 until impact.
  const paper=f>=844 && f<858 ? ease(858,854,f) : 0;
  const cx=portrait ? .695-.178*ease(852,858,f) : .505;
  const radius=portrait ? .135 : .046;
  if(paper)red*=1-.51*paper;
  const intensity=charge ? 1.014+.05*under : 1.02;
  const cold=charge ? .0024-.00175*ease(861,884,f) : 0;
  const gate=ease(846,859,f)*ease(889,874,f)*(portrait ? 1 : 1.32);
  const night=ease(866,884,f)*ease(947,931,f);
  const lights=ease(806,827,f)*ease(875,856,f);
  const chalk=9.5*night+1.80*gate;
  const spatial=lights>0 || chalk>0 || diagonal>0 || approach>0;
  let i=0;
  for(let row=0;row<h;row++){
    const overhead=flag*ease(.56,.14,row/h);
    for(let x=0;x<w;x++,i+=3){
      let r=linear[frame[i]],g=linear[frame[i+1]],b=linear[frame[i+2]];
      const orig=.2126*r+.7152*g+.0722*b;
      const d=red*Math.max(0,.332*r-g-b);
      r-=.47*d;
      g+=.37*d;
      b+=.486*d;
      const y=.2126*r+.7152*g+.0722*b;
      let shoulder=curve+overhead;
      if(spatial){
        // The floor's pale blue rules and the flying pieces pass through
        // the same area repeatedly. Isolate them from the red of the coat.
        const gray=ease(.8,1.2,(b+.015)/(r+.015))*ease(.36,.76,(g+.015)/(r+.015));
        const body=ease(.19,.65,(r-g)/(r+.001));
        shoulder+=(.91+.44*gray-.66*body)*(2.32*lights+(3.21+3.7*sides[x])*gate);
        shoulder+=(gray*.95+.19-.142*body)*chalk*floor[row];
        shoulder+=(2.8*diagonal+3.38*approach)*(1.04-.46*body);
        shoulder+=night*((.63+1.72*sides[x])*sky[row]+(1.6*outer[x]+.38)*lower[row]);
      }
      let a=intensity/(1+shoulder*y);
      if(paper){
        const focus=ease(radius,0.5*radius,Math.abs(x/w-cx))*ease(.58,.531,row/h);
        const ink=focus*ease(.22,.49,y)*ease(856,854,f);
        const light=portrait ? .32 : .312-.086*outer[x];
        a+=paper*(light/(1+.44*y)+.636*ink-a);
      }
      const v=cold/(1+orig*25);
      frame[i]=encode(r*a+.05*v);
      frame[i+1]=encode(g*a+.115*v);
      frame[i+2]=encode(b*a+v);
    }
  }
}
function run(){
  const [w,h,start=0,count=1080]=process.argv.slice(2).map(Number);
  if(![w,h,start,count].every(Number.isSafeInteger) || w<=0 || h<=0 || start<0 ||
      count<=0 || start+count>1080)throw Error('Use grade.cjs WIDTH HEIGHT [FIRST COUNT]');
  const lens=optics(w,h);
  const frame=Buffer.alloc(w*h*3);
  for(let f=start;f<start+count;f++){
    let offset=0;
    while(offset<frame.length){
      const read=fs.readSync(0,frame,offset,frame.length-offset);
      if(!read)throw Error('Unexpected EOF at frame '+f);
      offset+=read;
    }
    grade(frame,f,lens);
    offset=0;
    while(offset<frame.length)offset+=fs.writeSync(1,frame,offset,frame.length-offset);
  }
}
run();

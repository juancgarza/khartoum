"use strict";
// Plain column stores as described in MS-XLDM §§2.3 and 2.7. Keep the
// reader bounded independently of the size advertised by a workbook.
function storageCheck(ok){
  if(!ok)throw Error('Invalid or unsupported column data in the saved model.');
}
function storageReader(bytes){
  const src=new DataView(bytes.buffer,bytes.byteOffset,bytes.length);
  let pos=0;
  function take(n){
    const start=pos;
    storageCheck(Number.isSafeInteger(n)&&n>=0&&n<=bytes.length-pos);
    pos+=n;
    return start;
  }
  function count(limit){
    const i=take(8),v=src.getUint32(i,true);
    storageCheck(!src.getUint32(i+4,true)&&v<=limit);
    return v;
  }
  return {count,byte:()=>src.getUint8(take(1)),uint:()=>src.getUint32(take(4),true),
    int:()=>src.getInt32(take(4),true),real:()=>src.getFloat64(take(8),true),
    long:()=>Number(src.getBigInt64(take(8),true)),
    bytes:n=>bytes.subarray(take(n),pos),done:()=>storageCheck(pos===bytes.length)};
}
function storageAlphabet(lengths){
  const symbols=Array.from({length:16},()=>[]);
  for(let c=0;c<256;c++){
    const width=lengths[c>>>1]>>((c&1)*4)&15;
    if(width)symbols[width].push(c);
  }
  const base=[];
  let code=0;
  for(let w=1;w<=15;w++){
    base[w]=code*=2;
    code+=symbols[w].length;
    storageCheck(code<=2**w);
  }
  return {symbols,base};
}
function storagePage(reader,remaining){
  reader.bytes(9); // Page options and null flag.
  reader.count(1000000);
  const n=reader.count(remaining),compressed=reader.byte();
  storageCheck(compressed<2&&reader.uint()===0xaabbccdd);
  let content;
  if(!compressed){
    reader.bytes(8);
    const used=reader.count(4194304),length=reader.count(8388608);
    storageCheck(used*2<=length);
    const text=new TextDecoder('utf-16le',{fatal:true,ignoreBOM:true}).decode(reader.bytes(length).subarray(0,used*2));
    content={n,text};
  }else{
    const bits=reader.uint(),mode=reader.uint();
    storageCheck(mode===703121||mode===703122);
    const allocated=reader.count(8388608);
    const high=mode===703121?reader.byte():null;
    storageCheck(reader.uint()<=12);
    const alphabet=storageAlphabet(reader.bytes(128));
    const size=reader.count(8388608);
    storageCheck(size===allocated&&bits<=size*8&&size%2===0);
    content={n,bits,high,alphabet,buffer:reader.bytes(size)};
  }
  storageCheck(reader.uint()===0xabcdabcd);
  return content;
}
function storageString(page,offset,end){
  if(page.text!=null){
    storageCheck(offset<end&&end<=page.text.length&&page.text.charCodeAt(end-1)===0);
    return page.text.slice(offset,end-1);
  }
  const {symbols,base}=page.alphabet;
  let out='',size=0,word=0,low=null;
  storageCheck(offset<=end&&end<=page.bits);
  for(let i=offset;i<end;i++){
    // Bit positions descend from the high bit of each little-endian word.
    word=word*2+(page.buffer[(i>>>3)^1]>>>(7-(i&7))&1);
    storageCheck(++size<=15);
    const c=symbols[size][word-base[size]];
    if(c==null)continue;
    if(page.high!=null)out+=String.fromCharCode((page.high<<8)|c);
    else if(low==null)low=c;
    else {out+=String.fromCharCode((c<<8)|low);low=null}
    storageCheck(out.length<=32767);
    size=word=0;
  }
  storageCheck(!size&&low==null);
  return out;
}
function storageStrings(reader){
  const n=reader.count(1000000);
  reader.bytes(9);
  const size=reader.count(16384),pages=[];
  let sum=0;
  for(let j=0;j<size;j++){
    const page=storagePage(reader,n-sum);
    sum+=page.n;pages.push({...page,records:[]});
  }
  storageCheck(sum===n&&reader.count(n)===n&&reader.uint()===8);
  for(let i=0;i<n;i++){
    const offset=reader.uint(),page=pages[reader.uint()];
    storageCheck(page&&page.records.length<page.n);
    page.records.push({offset,i});
  }
  const values=new Array(n);
  for(const page of pages){
    const records=page.records.sort((a,b)=>a.offset-b.offset);
    for(const [j,{offset,i}] of records.entries()){
      const end=records[j+1]?.offset??page.bits??page.text.length;
      const value=storageString(page,offset,end);
      storageCheck(value.length<=32767&&!value.includes('\0'));
      values[i]=value;
    }
  }
  return values;
}
function storageDictionary(bytes){
  const reader=storageReader(bytes);
  const kind=reader.uint();
  reader.bytes(24); // Five fixed hash parameters.
  let values;
  if(kind===2)values=storageStrings(reader);
  else{
    const count=reader.count(1000000),width=reader.uint();
    storageCheck(kind===0&&(width===4||width===8)||kind===1&&width===8);
    const read=kind===1?reader.real:width===4?reader.int:reader.long;
    values=[];
    for(let i=0;i<count;i++){
      const v=read();
      storageCheck(Number.isFinite(v)&&(kind===1||Number.isSafeInteger(v)));
      values.push(v);
    }
  }
  reader.done();
  return values;
}
// Primary entries contain either a repeated data ID or a negative pointer
// to a packed subsegment. A packed item never crosses a 64-bit word.
function storageIds(bytes,segments,limit){
  const reader=storageReader(bytes);
  const ids=new Uint32Array(limit);
  let first=0;
  for(const {records,width,min,packedCount,hybrid} of segments){
    storageCheck(width>=1&&width<=32&&Number.isSafeInteger(width)&&records>0&&records<=1048576);
    const pairs=hybrid?reader.count(1048576):0;
    const primary=reader.bytes(pairs*8),runs=new DataView(primary.buffer,primary.byteOffset,primary.length);
    const length=reader.count(1048576);
    const data=reader.bytes(length*8),words=new DataView(data.buffer,data.byteOffset,data.length);
    const per=Math.floor(64/width),mod=2**width;
    let written=0,packed=0;
    function expand(n){
      storageCheck(packed+n<=length*per);
      for(let i=0;i<n&&first+written+i<limit;i++){
        const k=packed+i,byte=Math.floor(k/per)*8,shift=k%per*width;
        let x;
        if(shift>=32)x=words.getUint32(byte+4,true)>>>(shift-32);
        else{
          x=words.getUint32(byte,true)>>>shift;
          if(shift+width>32)x+=words.getUint32(byte+4,true)*2**(32-shift);
        }
        const id=x%mod+min;
        storageCheck(Number.isSafeInteger(id)&&id>=0&&id<4294967296);
        ids[first+written+i]=id;
      }
      packed+=n;written+=n;
    }
    if(hybrid){
      for(let j=0;j<pairs&&written<records;j++){
        const id=runs.getInt32(j*8,true),n=runs.getUint32(j*8+4,true);
        storageCheck(n>0&&n<=records-written);
        if(id<0){
          storageCheck(id===-1-packed);expand(n);
        }else{
          ids.fill(id,first+written,first+written+n);
          written+=n;
        }
      }
    }else expand(records);
    storageCheck(written===records&&packed===packedCount);
    first+=written;
  }
  reader.done();
  storageCheck(first>=limit);
  return ids;
}

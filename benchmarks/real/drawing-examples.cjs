'use strict';
// Check each drawing against its original OOXML and check interactive edits
// after export. Files are hash pinned. No links or scripts are followed.
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.DRAWING_FILES||path.join(root,'benchmarks/.out/drawings'));
const examples=[
  ["WithChartSheet","792b9f21afdb6b8b1f82345864ee15d55c17a1b54d71c250e82c87304385d362",{"charts":1,"chartSheets":1}],
  ["chartsheet01","e0d086b637aa223e7edb976b5ee412daea53d3dedcb2fb9f2a9fa53249497cb2",{"chartSheets":1,"charts":1}],
  ["chartsheet02","ae692863e7417480094a81d1fbba4a29a5d682e0d7f8bf8856a598123e2d247b",{"chartSheets":1,"charts":1}],
  ["chartsheet03","4a6be9c4a2ccd815dc90ccdbe9d80d881622701e897ea6e9480319eb0dda976e",{"chartSheets":1,"charts":1}],
  ["chartsheet04","c410d4aac2adf0dacc72199076d60b8b3864bb54b7618984ec3a9d47431ea864",{"chartSheets":1,"charts":1}],
  ["chartsheet05","a3e674be3811c0518c57f251cb0d44078618913316231624616399ba15ae14ff",{"chartSheets":1,"charts":1}],
  ["chartsheet06","a9fe7badcda74f6f79073a3aa00331b47cd853e40c4b19e41e78f4703e362316",{"chartSheets":1,"charts":1}],
  ["chartsheet07","b167a34dfb70ce5060875ded38b911f9ebe0088f8b6cdc63f7740c0e5db2fb55",{"chartSheets":1,"charts":1}],
  ["chartsheet08","887e2c5dae54ec7e2c1b2337f972d8e8290b14867945bb7982d5a2b9cfa50b4a",{"chartSheets":1,"charts":1}],
  ["chartsheet09","1493b02cd1b4dae54c62a1892f3b1493c56c9516e1b9e6b5788c7df91750ea93",{"chartSheets":1,"charts":1}],
  ["chartsheet10","70b030a83201dad73aa1e35c619c40b25964814a74077d8538ccd263c26ffe7a",{"chartSheets":1,"pagePictures":1,"charts":1}],
  ["chartsheet11","af2456c3b9df4ac999cfdfe059b097de42ec8f52fc0aa468dfa06911d9e3271b",{"chartSheets":1,"charts":1}],
  ["textbox01","e6aa70a6710f1cf7e8601abdbfcab3b94f2fa44fb434032842d23b8e447239f5",{"textBoxes":1}],
  ["textbox02","93039aa4a6a8f2ae285994f3318acec290a2493b24cf8e93dd1362cc60343034",{"textBoxes":2}],
  ["textbox03","443beab76955974c6d0c38adb795b12ddd555fbb64bad813b117c5265b5b6c92",{"textBoxes":3}],
  ["textbox04","52eddde78016dc3858d9e599727895cf7b2ec0a8a8be0e8893750f85af5c9f4d",{"textBoxes":1,"charts":1}],
  ["textbox05","be864fac9566dcf7e69283d14328d363d3942e8c653913c24b229366dc8d2649",{"textBoxes":1,"pictures":1,"charts":1}],
  ["textbox06","609add39c334d2ef882576517bf2493e03c26a0af27531ae5260602a5b700154",{"textBoxes":1}],
  ["textbox07","3d762e95ef070f9d4b3994acb5d3c0c8af1ba4eeadfd8df35cf7ec96a2a07a40",{"textBoxes":1}],
  ["textbox08","13dd3e1d38898f7bfd68e12f457ebbfbd6e09cf2d67f0360923be261d7c36f15",{"textBoxes":1}],
  ["textbox09","a240583e985d0c07f636c0b7ee44cbc37acb9327ea5b1d6640b5e88ede5a5b18",{"textBoxes":1}],
  ["textbox10","5ecf6c09252ed89678ef94f88e8fd4668ae970f76afe1c4961346bed1937ac88",{"textBoxes":1}],
  ["textbox11","62ca5db404d7e4dfdc1cde3c03c3615336a7b087ce1db0ef0ebb96e6207d5af0",{"textBoxes":1}],
  ["textbox12","c6c1a7092ea114272f8c2dc3cf4fed0132e03c5bf86cbb92cc4fb8b91db3bd48",{"textBoxes":1}],
  ["textbox13","874afbe7b95df93c658581bfec31efad7f5898a7516160d2fadab6cd13df64d9",{"textBoxes":1}],
  ["textbox14","4cb777df97ea4b65f20080378c04e53e863c528b5faf9aa29fb0435a9138b9ad",{"textBoxes":1}],
  ["textbox15","5f77498de1f7dfbcb94a84cd9e9c7e7bb4fed407c179f439290e1dc36174e499",{"textBoxes":1}],
  ["textbox16","4b747e2ed2cadb136be88081100dacc58dde66119431316c6bb71098c32e750d",{"textBoxes":1}],
  ["textbox17","b082615e9956a7161ba395ff4efb977af1bf177618c90718915c13ce05dd6d16",{"textBoxes":1}],
  ["textbox18","8ad3ad667c85002cfb2296658961353a60ff85825897273cbb03eecc9dd70e7d",{"textBoxes":6}],
  ["textbox19","5267ff57e162613436e4985185f5fd021eb75924906103bc99560201930b9a51",{"textBoxes":1,"gradients":1}],
  ["textbox20","11bb491d8a66e6c9465be69c53bc0643d4e8ba991dd77c767dc40343d66033ad",{"textBoxes":1}],
  ["textbox21","84018a976cf7a64cdfed2ef50e79d51997ad9253e16adc5657af3e8bcdb46cae",{"textBoxes":1}],
  ["textbox22","a200869724cb8d8532522aa7f2fbed6e2748b86796de020768f2341b62245cbe",{"textBoxes":1}],
  ["textbox23","b1ca52b70bebab993483c452536f1cc38040a6787e78db3d43f8238ef224bb0f",{"textBoxes":1}],
  ["textbox24","49b48386a9b52de31d02569349b3a874ccc4634f6fdac5aae2cf93ae44789d17",{"textBoxes":1}],
  ["textbox25","5d2eb5dd5f1a65107bac0d046098ea951fb4165532e455354d79429f1cd809cc",{"textBoxes":1}],
  ["textbox26","53b5e7c8e6da71c214bc918d66b14a551fb0df920c4d23f99095149c664438cf",{"textBoxes":1}],
  ["textbox27","cb4f35f0575e2f3d42ea7c91426541659a8f9ef5a30bdd75e87ef5c52f260533",{"chartSheets":1,"textBoxes":1,"charts":1}],
  ["textbox28","7fa4a30a8f921fcd6d47adfcf4fe2fd41c0586058e715e5a2fc8450d4eeeea73",{"links":1,"textBoxes":1,"pictures":1,"charts":1}],
  ["textbox29","b1b9f9d35d9a16fe1fac83ae0f6813ed04559e9984f48294c3f3733861852c06",{"textBoxes":1,"linkedText":1}],
  ["textbox30","1c5e93c22b4fb0a8fb7e978c2dd7d60ce9da7a22e001b83dceefa3cfebca1588",{"textBoxes":1,"linkedText":1}],
  ["textbox31","ce3a2d933a21263d3834c41ae751d5b45d2c8addaca6ae6b7278956a1062e5c8",{"textBoxes":1,"linkedText":1}],
  ["textbox32","49726957495670c2049cf8ac22e594cf4787d0ae6815d0095d43b8e16002e6a9",{"textBoxes":1,"linkedText":1}],
  ["textbox33","b65b93f43abd036be5c8277d416e942f77498a33bb2546e8e94d77ad699e0b71",{"textBoxes":1,"vertical":1}],
  ["textbox34","a6793d715be8db377ca43b12d91907eb889a8560634517094594bb55ec1a3073",{"textBoxes":1,"vertical":1}],
  ["textbox35","5e1c9cde1810df2be9e21020330a1f81dac45783163ec73e0d36b30b10a382a3",{"textBoxes":1,"vertical":1}],
  ["textbox36","f28e19b63466ea63158cc73d21221178adf5b2eb427c95ac5a0bfab20be4dfb2",{"links":1,"textBoxes":1}],
  ["textbox37","b3d86451df5e53ff5dbf580be24399719e1fc578ac19abca7bd7c0c2e80ceffb",{"links":1,"textBoxes":1}],
  ["textbox38","47818a10813b3ecc5019f071d02dab9059e34ca34f6540eedc5555cfee4f68af",{"links":2,"textBoxes":1,"pictures":1,"charts":1}],
  ["textbox39","894785ec6af873c92394c515647d5778248cc146fe068eb15ff150b1067f3c2f",{"links":2,"textBoxes":2}],
  ["textbox40","6b317b8885130a4b68027fd3596bb2c63c8294c0bb79164e1c346cb62513670d",{"links":2,"textBoxes":1,"pictures":1,"charts":1}],
  ["textbox41","3d0572d6790ff3ce5229cae9d030a3e4601e0e7021259a6a2f5ba416beb738a4",{"textBoxes":4}],
  ["textbox42","65b369dd52e34f0d4564ba358df3b4b47608089e799edbe6b5140eda6c0c3bd5",{"textBoxes":1}],
  ["textbox43","b68f1d72750c28c28f4c8b818d3ddcb196b679bf36a7014f9b95cf2793ca268c",{"textBoxes":1}],
  ["textbox44","ace86bac8f92454262181f1e88e8e32101a5e4358aea0b978faaef3316aba585",{"textBoxes":1}]
];
function get(name){
  const prefix=name==='WithChartSheet'?'https://svn.apache.org/repos/asf/poi/trunk/test-data/spreadsheet/':
    'https://raw.githubusercontent.com/jmcnamara/XlsxWriter/6cb4444f8b38c2fe0a8b7668bb7e94d8f57113b3/xlsxwriter/test/comparison/xlsx_files/';
  return download(prefix+name+'.xlsx');
}
function check({encoded}){
  function inspect(bytes){
    const files=unpackWorkbook(bytes),wb='xl/workbook.xml',rels=relationships(files,wb),cases=[];
    const add=(key,...identity)=>cases.push([key,JSON.stringify(identity)]);
    for(const [i,tab] of descendants(xmlPart(files,wb),'sheet').entries()){
      const link=rels.get(relAttr(tab)),part=xmlPart(files,link.target);
      const page=link.type==='chartsheet';
      if(page)add('chartSheets',i,attr(tab,'name'),part.documentElement.localName);
      for(const rel of relationships(files,link.target).values()){
        if(rel.external)continue;
        if(rel.type==='vmlDrawing'){
          const links=relationships(files,rel.target);
          for(const shape of descendants(xmlPart(files,rel.target),'shape')){
            const data=child(shape,'imagedata'),src=links.get(data?.getAttributeNS(officeVML,'relid'));
            if(src&&!src.external)add('pagePictures',i,attr(shape,'id'),toBase64(files[src.target]));
          }
        }
        if(rel.type!=='drawing')continue;
        const doc=xmlPart(files,rel.target),links=relationships(files,rel.target);
        for(const chart of descendants(doc,'chart')){
          const relation=links.get(relAttr(chart)),xml=xmlPart(files,relation.target);
          const kind=Array.from(firstTag(xml,'plotArea').children).find(n=>n.localName.endsWith('Chart'));
          const ranges=descendants(kind,'f').map(v=>v.textContent.replace(/['$]/g,'')).sort();
          add('charts',i,kind.localName,attr(child(kind,'barDir'),'val'),ranges,page&&!!chart.closest('absoluteAnchor'));
        }
        for(const pic of descendants(doc,'pic')){
          const src=links.get(relAttr(firstTag(pic,'blip'),'embed'));
          if(src&&!src.external)add('pictures',i,toBase64(files[src.target]));
        }
        for(const el of descendants(doc,'hlinkClick')){
          const url=links.get(relAttr(el));
          add('links',i,url?.target,url?.type,url?.external,attr(el,'tooltip'));
        }
        for(const sp of descendants(doc,'sp')){
          const nv=firstTag(sp,'cNvPr'),name=attr(nv,'name'),tx=child(sp,'txBody'),link=attr(sp,'textlink');
          const text=childrenNamed(tx,'p').map(n=>descendants(n,'t').map(t=>t.textContent).join('')).join('\n');
          const body=child(tx,'bodyPr'),direction=attr(body,'vert');
          add('textBoxes',i,name,attr(nv,'descr'),attr(firstTag(sp,'prstGeom'),'prst'),link?'':text,attr(body,'anchor')||'t');
          if(link)add('linkedText',i,name,link,attr(firstTag(tx,'fld'),'type'));
          if(direction&&direction!=='horz')add('vertical',i,name,direction);
          for(const g of descendants(sp,'gradFill'))add('gradients',i,name,+attr(child(g,'lin'),'ang'),
            descendants(g,'gs').map(t=>[+attr(t,'pos'),attr(child(t,'srgbClr'),'val')]));
        }
      }
    }
    return cases;
  }
  function snapshot(){
    return book.sheets.map((s,i)=>[
      s.chartSheet||false,(s.plots||[]).map(p=>{
        const {categories,series}=plotData(s,p);
        return [p.kind,p.sheet,p.categoryLevels,categories,series.map(g=>g.data)];
      }),
      (s.shapes||[]).map(p=>[p.kind,p.name,p.x,p.y,p.dx,p.dy,p.width,p.height,shapeText(p,i),p.link,p.fill,p.line,
        p.bold||false,p.italic||false,p.ink,p.size,p.align,p.vertical,p.dash,p.direction,p.hyperlink?.target]),
      (s.drawings||[]).map(p=>[p.x,p.y,p.dx,p.dy,p.width,p.height,p.alt,p.hyperlink?.target])
    ]);
  }
  const bytes=fromBase64(encoded),original=inspect(bytes);
  loadBook(fromExcel(bytes,'Inspect'));
  const source=snapshot(),file=excelBytes();
  const output=inspect(file);
  const counts={},issues=[];
  let matched=0;
  for(const [key,id] of original){
    counts[key]=(counts[key]||0)+1;
    const n=output.findIndex(([k,x])=>k===key&&x===id);
    if(n<0){issues.push(key);continue}
    output.splice(n,1);matched++;
  }
  loadBook(fromExcel(file,'Saved'));
  const result=snapshot();
  const differences=new Set();
  source.forEach((s,i)=>s.forEach((items,j)=>{
    if(JSON.stringify(items)===JSON.stringify(result[i]?.[j]))return;
    differences.add(['chart sheet','plot','shape','picture'][j]);
    if(!Array.isArray(items))return;
    items.forEach((arr,k)=>arr.forEach((v,n)=>{
      if(JSON.stringify(v)!==JSON.stringify(result[i]?.[j]?.[k]?.[n]))differences.add(j+'.'+n);
    }));
  }));
  let updated=0;
  for(const [i,tab] of book.sheets.entries()){
    for(const p of tab.shapes||[])if(p.link){
      const {i:index,range:[x,y]}=formAddress(p.link,i);
      switchTo(index);writeCells(()=>set(x,y,'Updated'));switchTo(i);
      if(shapeText(p,i)==='Updated'&&Array.from($('charts').querySelectorAll('.shape-text')).some(t=>t.textContent==='Updated'))updated++;
    }
  }
  return {cases:original.length,matched,counts,updated,stable:!differences.size&&!output.length,issues,differences:[...differences]};
}
function verify(name,data,counts){
  const {issues,differences,...r}=data;
  console.log(name,r.matched+'/'+r.cases,r.stable?'stable':'changed',issues.join(','),differences.join(','));
  assert.deepEqual(r.counts,counts,name);
  assert.equal(r.updated,counts.linkedText||0,name);
  return r;
}
if(require.main===module)runExamples({suite:'drawings',folder,examples,get,check,verify})
  .catch(e=>{console.error(e);process.exitCode=1});
module.exports={examples};

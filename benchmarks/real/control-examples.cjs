'use strict';
// Compare seven Microsoft 365 checkbox fixtures and classic worksheet controls
// from Contextures. No downloaded VBA, external links or ActiveX is executed.
const path=require('node:path'),assert=require('node:assert/strict');
const {unzipSync}=require('../../khartoum/web/node_modules/fflate');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.CONTROL_FILES||path.join(root,'benchmarks/.out/controls'));
const examples=[
  ['DataValSpinner','059fe3c567b1a5905662f8d9ce6d9102c1036a11591aa70962a9f337bfadc2b4',1,'DataValSpinner.zip'],
  ['ListBoxMultiDays','f127022553bb4c932ad5f61975fe434b5c24fecbd19775fe02650f0aa667e92f',2,'ListBoxMultiDays.zip'],
  ['alexj_MonthScrollBar','8a65520a2ddc2ab5b8aeaa12080a1f4ebd31e56cfc2b4408004c01747cd1c44c',1,'pivotsamples/alexj_MonthScrollBar.zip'],
  ['chartcheckbox','b1113c2d94962a377d05d56d7bb1f36889d92d7766da3ad82358cc4dace3851c',3,'chartsamples/chartcheckbox.zip'],
  ['chartinteractivetotals','c2c539d8c7d2ddddda214716f663c3680950b5b1af4cfcd0191d26e594b2343b',2,'chartsamples/chartinteractivetotals.zip'],
  ['checkbox01','f0eebd8d0e4b184aa3ddb8983f22b80c95e62ff80943bd3f726ac3a7d1dad6b1',1],
  ['checkbox02','c983d317bf9389b11e8b329c3785ccb4823856e8db6461518e21d5c805bd32a0',4],
  ['checkbox03','8f88773eecf8ca4fe91e677f0aae0d64be48b30afc072ca420e100e86e0e1d48',5],
  ['checkbox04','45f4a3a32a1a1052440219ac2edac8be0602e11c3c080bba53840e6ff7875293',1],
  ['checkbox05','6881ba22236c85d397f54a884e545af977b64b4006556d7de5f6d70db823a990',1],
  ['checkbox06','49ff26e3b40418197576492cfd3f29576a47a6799a5ba7ecea155abdecdff80b',4],
  ['checkbox07','fccf2d29673340d5ea92c460feae01a11d39ab88796c7e2b33fda7ecb488f0a1',4],
  ['checkboxtodolist','9eb86fce11011ddbfc30e9efdc74e135fb17ca2bcb1dabb53d7d389c3fc90ffd',8,'vbasamples/checkboxtodolist.zip'],
  ['excel_christmas_tree_scrollbar','52577f699a9e4c1ab6671f643e2d9d4f76e60b8da6878131f0bb2b195090aad7',1,'condformatsamples/excel_christmas_tree_scrollbar.zip'],
  ['excelcomboboxmacros_fc','e881ccac61777705a7246a5bebf3b4d1af26633121f24c28ee87f94d4fd26ecd',3,'vbasamples/excelcomboboxmacros_fc.zip'],
  ['excelsurveytemplatemacros','6ca33a442d811d1679ccb22dd66e497bb14067a268889ca2672a33a9b5fb109c',140,'vbasamples/excelsurveytemplatemacros.zip'],
  ['formbuttonmacros','81ec6ebb0e7f3957074433082d4b27b89296c098e87dc751311178790b57f69e',11,'vbasamples/formbuttonmacros.zip'],
  ['halloweenpumpkin','e67faca83fad659d7933c6c35c30ed6fdc29f4f6d90ed3e8fb00e3039a370ced',2,'condformatsamples/halloweenpumpkin.zip']
];
async function get(name){
  const [,,,archive]=examples.find(([n])=>n===name);
  if(!archive)return download('https://raw.githubusercontent.com/jmcnamara/XlsxWriter/6cb4444f8b38c2fe0a8b7668bb7e94d8f57113b3/xlsxwriter/test/comparison/xlsx_files/'+name+'.xlsx');
  const files=unzipSync(await download('https://contextures.com/'+archive),
    {filter:f=>/\.xls[xm]$/i.test(f.name)&&!f.name.startsWith('__MACOSX')&&f.originalSize<16*1024*1024});
  assert.equal(Object.keys(files).length,1);
  return Buffer.from(Object.values(files)[0]);
}
function check({encoded}){
  // Identify a control by its kind, location, size, selection, cell address
  // and list positions. Only return counts, never cell text or script names.
  function snapshot(){
    const result=[];
    for(const [i,s] of book.sheets.entries()){
      for(const [addr,style] of Object.entries(s.styles))if(style.checkbox){
        const [x,y]=position(addr),cell=model.getCell(i,y+1,x+1);
        result.push([i,'cell',addr,cell?.type,cell?.text]);
      }
      for(const p of s.controls||[]){
        const state=controlState(p,i);
        const choices=p.items?formChoices(p,i):null;
        result.push([i,p.kind,p.x,p.y,p.width,p.height,p.caption,state.value,state.ordinal,state.on,state.target||null,choices]);
      }
    }
    return result.map(c=>JSON.stringify(c)).sort();
  }
  loadBook(fromExcel(fromBase64(encoded),'Examples'));
  const before=snapshot(),file=excelBytes();
  const safe=!Object.keys(Codec.unzipSync(file)).some(path=>/vbaProject|activeX/i.test(path));
  loadBook(fromExcel(file,'Reopened'));
  const after=snapshot();
  const matched=before.filter((key,i)=>key===after[i]).length;
  let links=0,clicks=0,updated=0;
  for(const [i,s] of book.sheets.entries()){
    for(const [j,p] of (s.controls||[]).entries()){
      const q=controlState(p,i);
      if(!q.link)continue;
      links++;
      if(!q.target||q.locked)throw Error('Unresolved control link');
      if(q.ordinal&&q.ordinal!==2)continue;
      const {i:tab,range:[x,y]}=q.target;
      const value=p.kind==='Radio'?q.ordinal:formPicker(p.kind)?(q.value===1?2:1):
        formStepper(p.kind)?(q.value===p.max?p.min:p.max):q.on?0:1;
      switchTo(i);
      const inputs=book.sheets.map(tab=>tab.rows.map(row=>row?.slice()));
      useControl(j,value);clicks++;
      const c=model.getCell(tab,y+1,x+1);
      const ok=p.kind==='CheckBox'?c?.type===4&&c.text===(value?'TRUE':'FALSE'):c?.type===1&&+c.text===value;
      const untouched=book.sheets.every((tabSheet,id)=>tabSheet.rows.every((row,r)=>
        row.every((v,col)=>id===tab&&r===y&&col===x||v===inputs[id][r]?.[col])));
      const live=controlState(current().controls[j],i).value===value;
      if(ok&&untouched&&live)updated++;
    }
  }
  return {cases:before.length,matched,links,clicks,updated,stable:safe&&before.length===after.length&&clicks===updated};
}
function verify(name,r,cases){
  console.log(name,r.matched+'/'+r.cases,'retained',r.links,'linked',r.updated+'/'+r.clicks,'link edits');
  assert.equal(r.cases,cases);return r;
}
if(require.main===module)runExamples({suite:'controls',folder,examples,get,check,verify})
  .catch(e=>{console.error(e);process.exitCode=1});
module.exports={examples};

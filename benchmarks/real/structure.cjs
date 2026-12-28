// Inspect the source OOXML and emitted package independently of the editor
// model. Only counts leave the page. A retained structure here means a match
// on the selected identity fields, never full behavioral or visual parity.
'use strict';
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {pathToFileURL}=require('node:url');
const {root,manifest,write,fs,path,runtime,assert}=require('./common.cjs');
const {sha}=require('./excel-examples.cjs');
const app=path.resolve(__dirname,'../../khartoum/Khartoum.html');
function probe(encoded){
  function inspect(bytes){
    const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml'),links=relationships(files,'xl/workbook.xml');
    const result=new Map(),clean=addr=>addr.replaceAll('$','').replace(/^([A-Z]+\d+):\1$/,'$1');
    const attrs=node=>Array.from(node?.attributes||[],a=>[a.name,a.value]).sort(([a],[b])=>a.localeCompare(b));
    const styleBook=xmlPart(files,'xl/styles.xml',false);
    // Follow xfId to its name, rather than matching an arbitrary style
    // index. Writers can reorder the format records without changing a link.
    const named=new Map(childrenNamed(firstTag(styleBook,'cellStyles'),'cellStyle')
      .filter(n=>attr(n,'builtinId')!=='0')
      .map(n=>[+attr(n,'xfId'),[attr(n,'name').replace(/_x([a-f0-9]{4})_/gi,(_,hex)=>String.fromCharCode(parseInt(hex,16))),
        attr(n,'builtinId'),flag(n,'hidden')]]));
    const xfs=childrenNamed(firstTag(styleBook,'cellXfs'),'xf');
    const styleLinks=xfs.map(xf=>named.get(+attr(xf,'xfId'))?.[0]);
    const cellLocks=xfs.map(xf=>{
      const rule=child(xf,'protection');
      return rule&&(!xf.hasAttribute('applyProtection')||flag(xf,'applyProtection'))?
        [rule.hasAttribute('locked')&&!flag(rule,'locked'),flag(rule,'hidden')]:[false,false];
    });
    for(const [i,tab] of descendants(wb,'sheet').entries()){
      const path=links.get(tab.getAttributeNS(nsRel,'id')).target,rels=relationships(files,path);
      const xml=xmlPart(files,path),sheet=xml.documentElement,view=firstTag(sheet,'sheetView');
      function add(kind,...key){
        if(!result.has(kind))result.set(kind,new Map());
        const values=result.get(kind),id=JSON.stringify([i,...key]);
        values.set(id,(values.get(id)||0)+1);
      }
      add('sheets',attr(tab,'name'),attr(tab,'state')||'visible');
      if(!i)for(const detail of named.values())add('namedStyles',...detail);
      if(sheet.localName==='chartsheet')add('chartSheets',attr(tab,'name'));
      else{
        const fmt=child(sheet,'sheetFormatPr');
        add('gridDefaults',+attr(fmt,'defaultRowHeight')||15,+attr(fmt,'defaultColWidth')||0,
          +attr(fmt,'baseColWidth')||8,flag(fmt,'customHeight'));
      }
      const pane=firstTag(view,'pane');
      if(attr(pane,'state').startsWith('frozen'))add('freeze',+attr(pane,'xSplit'),+attr(pane,'ySplit'));
      if(view?.hasAttribute('showGridLines')&&!flag(view,'showGridLines'))add('gridOff');
      if(view?.hasAttribute('showZeros')&&!flag(view,'showZeros'))add('zerosOff');
      if(+(attr(view,'zoomScale')||100)!==100)add('zoom',+attr(view,'zoomScale'));
      // Compare opaque values only inside the isolated page. The public
      // result includes no XML, field names, passwords or original values.
      const protection=child(sheet,'sheetProtection');
      if(protection){
        const policy=attrs(protection).map(([k,v])=>[k,['false','true'].includes(v)?String(+(v==='true')):v]);
        add('sheetProtection',policy);
        if(flag(protection,'sheet'))add('activeProtection',policy);
      }
      if(!i&&child(wb.documentElement,'workbookProtection'))add('structureProtection',attrs(child(wb.documentElement,'workbookProtection')));
      for(const node of childrenNamed(child(sheet,'protectedRanges'),'protectedRange'))add('protectedRanges',attrs(node));
      if(cellLocks.some(flags=>flags.some(Boolean))||styleLinks.some(Boolean))for(const cell of descendants(sheet,'c')){
        const index=+attr(cell,'s'),flags=cellLocks[index];
        if(styleLinks[index])add('cellStyleLinks',attr(cell,'r'),styleLinks[index]);
        if(flags?.some(Boolean))add('cellProtection',attr(cell,'r'),...flags);
      }
      for(const key of ['rowBreaks','colBreaks']){
        for(const cell of childrenNamed(child(sheet,key),'brk'))if(flag(cell,'man'))add('breakExtents',key,+attr(cell,'id'),+attr(cell,'min'),+attr(cell,'max'));
      }
      for(const node of descendants(sheet,'mergeCell'))add('merged',clean(attr(node,'ref')));
      for(const node of descendants(sheet,'row')){
        const name=styleLinks[+attr(node,'s')];
        if(name)add('rowStyleLinks',+attr(node,'r'),name);
        if(flag(node,'hidden'))add('hiddenRows',+attr(node,'r'));
        if(+attr(node,'outlineLevel'))add('rowOutline',+attr(node,'r'),+attr(node,'outlineLevel'));
      }
      for(const node of descendants(sheet,'col')){
        for(let c=+attr(node,'min');c<=Math.min(16384,+attr(node,'max'));c++){
          const name=styleLinks[+attr(node,'style')];
          if(name)add('columnStyleLinks',c,name);
          if(flag(node,'hidden'))add('hiddenColumns',c);
          if(+attr(node,'outlineLevel'))add('columnOutline',c,+attr(node,'outlineLevel'));
        }
      }
      for(const node of descendants(sheet,'cfRule')){
        if(!node.hasAttribute('priority'))continue;
        const parent=node.parentNode,area=attr(parent,'sqref')||child(parent,'sqref').textContent;
        add('conditions',area.trim().split(/\s+/).map(clean).sort(),attr(node,'type'));
      }
      for(const rule of descendants(sheet,'dataValidation')){
        const area=attr(rule,'sqref')||child(rule,'sqref')?.textContent||'';
        for(const range of area.trim().split(/\s+/))add('validations',clean(range),attr(rule,'type')||'none');
      }
      for(const v of descendants(sheet,'hyperlink'))add('hyperlinks',clean(attr(v,'ref')));
      for(const f of child(sheet,'headerFooter')?.children||[])if(f.textContent)
        add('headersAndFooters',f.localName,f.textContent);
      for(const k of ['rowBreaks','colBreaks'])for(const node of childrenNamed(child(sheet,k),'brk'))if(flag(node,'man'))
        add('manualBreaks',k,+attr(node,'id'));
      function filters(scope){
        for(const n of descendants(scope,'autoFilter')){
          add('filterRanges',clean(attr(n,'ref')));
          for(const v of childrenNamed(n,'filterColumn'))if(v.firstElementChild)add('filterCriteria',+attr(v,'colId'),v.firstElementChild.localName);
        }
        for(const v of descendants(scope,'sortCondition'))add('sortKeys',clean(attr(v,'ref')),flag(v,'descending'));
      }
      filters(sheet);
      for(const v of descendants(sheet,'control')){
        const rel=rels.get(relAttr(v));
        if(rel&&!rel.external&&rel.type==='ctrlProp'){
          const pr=xmlPart(files,rel.target).documentElement;
          add('formControls',attr(v,'name'),attr(pr,'objectType'),attr(pr,'checked')||'Unchecked',attr(pr,'fmlaLink'));
        }
      }
      for(const r of rels.values()){
        if(r.external)continue;
        if(!['table','pivotTable','drawing','comments'].includes(r.type))continue;
        const part=xmlPart(files,r.target).documentElement;
        if(r.type==='table'){
          add('tables',attr(part,'displayName'),clean(attr(part,'ref')));
          filters(part);
        }
        if(r.type==='pivotTable'){
          const name=attr(part,'name');add('pivots',name,clean(attr(child(part,'location'),'ref')));
          const rel=Array.from(relationships(files,r.target).values()).find(v=>v.type==='pivotCacheDefinition'&&!v.external);
          const cache=rel&&xmlPart(files,rel.target).documentElement;
          const fields=childrenNamed(child(cache,'cacheFields'),'cacheField');
          for(const filter of childrenNamed(child(part,'pageFields'),'pageField')){
            const id=+attr(filter,'fld'),field=fields[id],pivot=child(part,'pivotFields')?.children[id];
            const item=child(pivot,'items')?.children[+attr(filter,'item')];
            const selected=filter.hasAttribute('item')&&item?.hasAttribute('x')?child(field,'sharedItems')?.children[+attr(item,'x')]:null;
            add('pivotSelections',name,attr(field,'name'),selected?.localName||'all',attr(selected,'v'));
          }
        }
        if(r.type==='drawing'){
          for(const pic of descendants(part,'pic'))add('pictures');
          for(const chart of descendants(part,'chart'))add('charts');
          const controls=new Set(descendants(sheet,'control').map(n=>attr(n,'shapeId')));
          for(const sp of [...descendants(part,'sp'),...descendants(part,'cxnSp')]){
            const nv=firstTag(sp,'cNvPr');
            if(controls.has(attr(nv,'id'))||sp.closest('Fallback')||flag(nv,'hidden'))continue;
            const text=childrenNamed(child(sp,'txBody'),'p').map(p=>Array.from(p.children).map(el=>
              el.localName==='br'?'\n':child(el,'t')?.textContent||'').join('')).join('\n');
            add('shapes',attr(nv,'name'),attr(firstTag(sp,'prstGeom'),'prst'),text,attr(sp,'textlink'));
          }
        }
        if(r.type==='comments')for(const c of descendants(part,'comment'))add('notes',clean(attr(c,'ref')));
      }
    }
    return result;
  }
  const bytes=fromBase64(encoded),source=inspect(bytes);
  loadBook(fromExcel(bytes,'Check'));
  const output=inspect(excelBytes());
  const counts={};
  for(const key of new Set([...source.keys(),...output.keys()])){
    const a=source.get(key)||new Map(),b=output.get(key)||new Map();
    const total=map=>[...map.values()].reduce((u,n)=>u+n,0);
    counts[key]=[total(a),total(b),[...a].reduce((n,[id,num])=>n+Math.min(num,b.get(id)||0),0)];
  }
  return counts;
}
async function run(){
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  const count=+(process.env.COUNT||400),file=path.resolve(process.env.STRUCTURE_APP||app);
  const chosen=process.env.CASES?new Set(process.env.CASES.split(',')):null;
  const cases=chosen?manifest.items.filter(c=>chosen.has(c.id)):manifest.items.slice(0,count);
  assert.equal(cases.length,chosen?chosen.size:count);
  const receipt={app:sha(fs.readFileSync(file)),wasm:runtime.sha256,chromium:browser.version(),dataset:manifest.sha256,
    total:0,complete:0,counts:{}};
  const issues={},failures=[];
  let page;
  try{
    for(const [i,c] of cases.entries()){
      const buf=fs.readFileSync(path.join(root,'xlsx',c.id+'.xlsx'));
      assert.equal(sha(buf),c.sha256);
      receipt.total++;
      if(!page||i%12===0){
        if(page)await page.context().close();
        page=await browser.newPage({offline:true});
        page.on('pageerror',()=>failures.push('browser'));
        page.on('request',r=>{if(/^https?:/i.test(r.url()))failures.push('network')});
        await page.goto(pathToFileURL(file).href,{timeout:60000});
        await page.waitForFunction(()=>window.khartoumReady);
      }
      let timer;
      try{
        const timeout=new Promise((_,reject)=>{timer=setTimeout(()=>reject(Error('timeout')),60000)});
        const counts=await Promise.race([page.evaluate(probe,buf.toString('base64')),timeout]);
        receipt.complete++;
        for(const [key,[source,output,matched]] of Object.entries(counts)){
          const row=receipt.counts[key]??={files:0,source:0,output:0,matched:0};
          if(source)row.files++;
          row.source+=source;row.output+=output;row.matched+=matched;
          if(matched!==source||matched!==output)(issues[key]??=[]).push([c.id,source,output,matched]);
        }
      }catch{
        failures.push('case');
        await page.context().close().catch(()=>{});
        page=null;
      }finally{clearTimeout(timer)}
      if((i+1)%25===0||i+1===cases.length){
        console.log(receipt.complete+'/'+receipt.total,'inspected',failures.length,'failures');
        write(chosen?'selection-local':'structure-local',{receipt,issues,failures});
      }
    }
  }finally{await browser.close()}
  console.table(receipt.counts);
  assert.equal(receipt.complete,cases.length);assert.equal(failures.length,0);
  if(process.argv.includes('--receipt')){
    assert(!chosen);assert.equal(file,app);assert.equal(count,400);assert.equal(sha(fs.readFileSync(app)),receipt.app);
    fs.writeFileSync(path.resolve(__dirname,'../results/structure.json'),JSON.stringify(receipt,null,2)+'\n');
  }
}
run().catch(()=>{console.error('Workbook structure check failed.');process.exitCode=1});

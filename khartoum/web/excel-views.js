'use strict';
// Excel stores the display state in customSheetView. Criteria are ordinary
// AutoFilters, but the ranges, print titles and manual hides use sheet-local
// names. MS-XLS UserBView and MS-XLSB BrtUserBookView describe .wvu. names.
const customViewName=/^Z_([a-f\d]{8}(?:_[a-f\d]{4}){3}_[a-f\d]{12})_\.wvu\.(Rows|Cols|FilterData|PrintTitles|PrintArea)$/i;
const customViewNS='urn:khartoum:custom-view:1';
const viewOff=(node,key)=>node?.hasAttribute(key)&&!flag(node,key);
function readCustomWorkbook(wb,meta,warnings){
  const views=new Map(),names=new Set();
  for(const node of childrenNamed(child(wb.documentElement,'customWorkbookViews'),'customWorkbookView')){
    const id=attr(node,'guid').toUpperCase(),name=readExcelString(attr(node,'name')),sheet=attr(node,'activeSheetId');
    const index=meta.findIndex(t=>t.id===sheet);
    if(views.size>=1024||index<0||meta[index].chartSheet||meta[index].skip||!name.trim()||name.length>255||
       !/^\{[A-F0-9]{8}(?:-[A-F0-9]{4}){3}-[A-F0-9]{12}\}$/.test(id)||!/[1-9A-F]/.test(id)||
       views.has(id)||names.has(name.toUpperCase())){
      warnings.add('an unsupported or duplicate custom view');continue;
    }
    names.add(name.toUpperCase());
    views.set(id,{id,name,index,print:!viewOff(node,'includePrintSettings'),hidden:!viewOff(node,'includeHiddenRowCol'),refs:new Map()});
  }
  if(!views.size)return views;
  for(const node of descendants(wb,'definedName')){
    const match=customViewName.exec(attr(node,'name'));if(!match)continue;
    const id='{'+match[1].toUpperCase().replaceAll('_','-')+'}',v=views.get(id),i=+attr(node,'localSheetId');
    if(!v||!meta[i])continue;
    if(!v.refs.has(i))v.refs.set(i,new Map());
    v.refs.get(i).set(match[2].toLowerCase(),node.textContent);
  }
  return views;
}
function readViewRanges(part,info,s,index){
  const entries=info.refs.get(index);
  if(!entries)return;
  for(const [key,value] of entries){
    const ranges=pageRefParts(value,s.name).map(pageRange);
    if(info.hidden){
      if(key==='rows'||key==='cols'){
        const axis=key==='rows'?1:0,ids=new Set();
        let count=0;
        for(const r of ranges){
          count+=r[axis+2]-r[axis]+1;
          if(count>(axis?maxRows:maxCols))throw Error('Invalid view visibility range.');
          for(let n=r[axis];n<=r[axis+2];n++)ids.add(n);
        }
        part[axis?'hiddenRows':'hiddenCols']=Array.from(ids).sort((a,b)=>a-b);
      }else if(key==='filterdata')part.autoFilter=ranges[0];
    }
    if(info.print){
      if(key==='printarea')(part.page??={}).areas=ranges;
      if(key==='printtitles')for(const [l,t,r,d] of ranges){
        if(!l&&r===maxCols-1)(part.page??={}).rows=[t,d];
        else if(!t&&d===maxRows-1)(part.page??={}).columns=[l,r];
      }
    }
  }
}
function readCustomSheets(views,s,index,xml,formats,warnings){
  const list=child(xml.documentElement,'customSheetViews');
  for(const node of childrenNamed(list,'customSheetView')){
    const id=attr(node,'guid').toUpperCase(),info=views.get(id);
    if(!info||viewPart(s,id))continue;
    try{
      const pane=child(node,'pane'),split=readSplit(node,pane);
      const sel=split?childrenNamed(node,'selection').find(el=>(attr(el,'pane')||'topLeft')===split.active):child(node,'selection');
      const part={id,active:index===info.index};
      const scale=+attr(node,'scale');
      if(scale&&scale!==100)part.zoom=scale;
      if(flag(node,'showFormulas'))part.showFormulas=true;
      if(viewOff(node,'showGridLines'))part.hideGrid=true;
      if(viewOff(node,'zeroValues'))part.hideZeros=true;
      if(viewOff(node,'outlineSymbols'))part.hideOutline=true;
      if(attr(node,'view')==='pageBreakPreview')part.pageBreakPreview=true;
      if(['frozen','frozenSplit'].includes(attr(pane,'state'))){
        if(+attr(pane,'xSplit'))part.freezeCols=+attr(pane,'xSplit');
        if(+attr(pane,'ySplit'))part.freezeRows=+attr(pane,'ySplit');
      }
      if(split)part.split=split;
      part.topLeft=split?paneOrigin(split,split.active):position(attr(pane,'topLeftCell')||attr(node,'topLeftCell')||'A1');
      part.ranges=(attr(sel,'sqref').trim()||attr(sel,'activeCell')||'A1').split(/\s+/).map(rangeOf);
      part.cell=attr(sel,'activeCell')?position(attr(sel,'activeCell')):part.ranges[0].slice(0,2);
      if(!sel&&split){part.cell=[...split.cells[split.active]];part.ranges=[[...part.cell,...part.cell]]}
      if(info.print){
        readPrintOptions(part,node);part.print??={};
        readExcelPage(part,{documentElement:node},null,index,warnings,flag(node,'fitToPage'));
        if(part.page?.headers&&s.page?.images){
          const ids=pageImageIds(part.page.headers);
          part.page.images=Object.fromEntries(Object.entries(s.page.images).filter(([k])=>ids.has(k)));
        }
      }
      readViewRanges(part,info,s,index);
      if(info.hidden){
        const auto=child(node,'autoFilter');
        if(attr(auto,'ref'))part.autoFilter=rangeOf(attr(auto,'ref'));
        if(auto&&part.autoFilter){
          const rules=readFilterRules(auto,part.autoFilter,warnings,formats);
          if(rules.length)part.filters=rules;
        }
      }
      const extra=child(node,'extLst')?.getElementsByTagNameNS(customViewNS,'options')[0];
      if(extra?.textContent){
        const options=JSON.parse(extra.textContent);
        if(info.print)for(const k of ['repeat','titles','charts'])if(typeof options[k]==='boolean')part.print[k]=options[k];
        if(info.hidden){
          for(const k of ['folds','advancedHidden','tableFilters'])if(options[k]!=null)part[k]=options[k];
          if(options.implicitFilter===true)delete part.autoFilter;
        }
        for(const k of ['normalZoom','breakZoom'])if(options[k]!=null)part[k]=options[k];
      }
      checkCustomView(part);(s.customViews??=[]).push(part);
    }catch{warnings.add('unsupported custom view settings')}
  }
}
function attachCustomViews(source,views,warnings){
  for(const {id,name,index,hidden,print} of views.values()){
    const s=source.sheets[index];
    if(!viewPart(s,id)){
      for(const t of source.sheets)if(t.customViews)t.customViews=t.customViews.filter(p=>p.id!==id);
      warnings.add('a custom view missing its original worksheet');continue;
    }
    (source.customViews??=[]).push({id,name,hidden,print});
  }
}

function viewFilterRange(s,p){
  if(p.autoFilter)return p.autoFilter;
  if(!p.filters?.length)return;
  const end=usedBounds(s);
  return [0,0,Math.max(end.x,...p.filters.map(f=>f.x)),end.y];
}
function viewAxisRanges(ids,vertical){
  const out=[];
  for(const id of [...new Set(ids)].sort((a,b)=>a-b)){
    const last=out.at(-1);
    if(last&&id===last[1]+1)last[1]=id;else out.push([id,id]);
  }
  return out.map(([l,r])=>vertical?[0,l,maxCols-1,r]:[l,0,r,maxRows-1]);
}
function customViewNames(){
  const out=[];
  for(const [scope,s] of book.sheets.entries())for(const p of s.customViews||[]){
    const prefix='Z'+p.id.replace(/[{}-]/g,'_')+'.wvu.';
    const add=(key,ranges)=>{
      if(!ranges?.length)return;
      out.push({name:prefix+key,scope,hidden:true,formula:ranges.map(r=>nameAddress(r,s)).join(',')});
    };
    if(p.hiddenRows?.length)add('Rows',viewAxisRanges(p.hiddenRows,true));
    if(p.hiddenCols?.length)add('Cols',viewAxisRanges(p.hiddenCols,false));
    const auto=viewFilterRange(s,p);
    if(auto)add('FilterData',[auto]);
    const rows=p.page?.rows,cols=p.page?.columns;
    add('PrintArea',p.page?.areas);
    add('PrintTitles',[...(cols?[[cols[0],0,cols[1],maxRows-1]]:[]),...(rows?[[0,rows[0],maxCols-1,rows[1]]]:[])]);
  }
  return out;
}
function writeCustomSheets({s,xml,styles,warnings}){
  if(!s.customViews?.length)return;
  const list=sheetTag(xml,'customSheetViews');
  for(const p of s.customViews){
    const auto=viewFilterRange(s,p),x=p.freezeCols,y=p.freezeRows,topLeftCell=ref(...p.topLeft);
    const pane=x&&y?'bottomRight':x?'topRight':y?'bottomLeft':null;
    const prefs=p.print?{...printPreferences(s),...p.print}:null;
    const node=xmlChild(list,'customSheetView',{guid:p.id,scale:p.zoom||null,
      showGridLines:p.hideGrid?0:null,showFormulas:p.showFormulas?1:null,zeroValues:p.hideZeros?0:null,
      outlineSymbols:p.hideOutline?0:null,view:p.pageBreakPreview?'pageBreakPreview':null,
      fitToPage:prefs&&prefs.fit!=='actual'?1:null,printArea:p.page?.areas?.length?1:null,
      hiddenColumns:p.hiddenCols?.length?1:null,hiddenRows:p.hiddenRows?.length?1:null,
      filter:auto?1:null,showAutoFilter:auto?1:null,topLeftCell:pane||topLeftCell==='A1'?null:topLeftCell});
    if(pane)xmlChild(node,'pane',{xSplit:x||null,ySplit:y||null,topLeftCell,activePane:pane,state:'frozen'});
    const activeCellId=p.ranges.findIndex(r=>inRect(...p.cell,r));
    if(p.split)writeSplit(node,p.split,p);
    else xmlChild(node,'selection',{pane,activeCell:ref(...p.cell),activeCellId:activeCellId>0?activeCellId:null,
      sqref:p.ranges.map(r=>selectionAddress(r)).join(' ')});
    if(prefs){
      const temp=newDocument('worksheet');
      excelPageLayout({xml:temp,s:{print:prefs,page:p.page}},prefs);
      // The child order in a custom view differs from a normal worksheet.
      for(const key of ['rowBreaks','colBreaks','pageMargins','printOptions','pageSetup','headerFooter']){
        const item=child(temp.documentElement,key);if(item)node.append(item);
      }
      if(p.page?.images&&JSON.stringify(p.page.images)!==JSON.stringify(s.page?.images))
        warnings.add('Alternate header pictures are saved only in Khartoum workbooks.');
    }
    if(auto)writeFilterColumns(xmlChild(node,'autoFilter',{ref:selectionAddress(auto)}),auto,p.filters||[],styles);
    // Print-preview switches and table filters have no counterpart on
    // customSheetView. Native Excel fields above always remain authoritative.
    const options={};
    for(const key of ['repeat','titles','charts'])if(p.print?.[key]===false)options[key]=false;
    for(const key of ['normalZoom','breakZoom','folds','tableFilters','advancedHidden'])if(p[key]!=null)options[key]=p[key];
    if(auto&&!p.autoFilter)options.implicitFilter=true;
    if(Object.keys(options).length){
      const ext=xmlChild(xmlChild(node,'extLst'),'ext',{uri:customViewNS});
      const item=xml.createElementNS(customViewNS,'kh:options');item.textContent=JSON.stringify(options);ext.append(item);
    }
  }
}
function writeCustomWorkbook(root,warnings){
  if(!book.customViews?.length)return;
  if(book.sheets.some(s=>s.tables?.length))warnings.add('Excel disables Custom Views while a workbook contains tables.');
  const list=xmlChild(root,'customWorkbookViews');
  for(const view of book.customViews){
    xmlChild(list,'customWorkbookView',{guid:view.id,name:escapeExcelText(view.name),
      activeSheetId:book.sheets.indexOf(viewHome(view.id))+1,windowWidth:1280,windowHeight:800,maximized:1,
      includeHiddenRowCol:view.hidden?null:0,includePrintSettings:view.print?null:0});
  }
}

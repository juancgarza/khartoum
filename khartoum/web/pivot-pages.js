"use strict";
// Excel can store a report with only page fields. Its location is the
// otherwise empty pivot anchor two rows below the last report filter.
function pivotPageArea(view){
  const [l,t]=view.range;
  return [l,t-view.pageFields.length-1,l+1,t-2];
}
function pivotPageItems(view,field){
  const source=pivotSource(view);
  const rows=pivotSourceRows(source,view.pages.filter(p=>p.field!==field));
  return pivotDimensions(source,[field],rows,false,false).map(g=>g.items[0]);
}
function writePageLabels(dest,view){
  const [x,y]=pivotPageArea(view);
  for(const [i,field] of view.pageFields.entries()){
    const item=view.pages.find(p=>p.field===field);
    put(dest,x,y+i,excelLiteral(field));put(dest,x+1,y+i,excelLiteral(item?.label??item?.value??'(All)'));
    dest.styles[ref(x,y+i)]??={bg:'#53212b',color:'#ffffff',bold:true};
    dest.styles[ref(x+1,y+i)]??={bg:'#ffe6e8',color:'#38131b',bold:true};
  }
}
function pivotFilterSheet(view,title){
  const s=sheet(title,[]);
  s.pivotViews=[view];s.widths={0:165,1:200};writePageLabels(s,view);
  return s;
}
function pivotFilterPanel(prior,source){
  const view=prior?structuredClone(prior):{filterOnly:true,source,values:[],rowFields:[],colFields:[],
    pageFields:pivotSource({source}).headings.slice(0,1),pages:[],rows:[],cols:[],range:[0,2,0,2],first:[0,2],name:nextPivotName()};
  const panelUI=panel('Pivot report filters',prior?'Apply':'Create',()=>{
    const pages=selection();
    if(prior){
      if(!current().pivotViews?.includes(prior))throw Error('This report moved. Choose it again.');
      change(()=>{prior.pages=pages;writePageLabels(current(),prior)});
    }else{
      view.pages=pages;add(pivotFilterSheet(view,uniqueName('Pivot filter')));
    }
  });
  const list=[],count=element('small');
  function selection(){
    return list.filter(v=>v.control.value!=='all').map(({items,control})=>items[+control.value]);
  }
  function update(){
    const rows=pivotSourceRows(pivotSource(view),selection());
    count.textContent=rows.length.toLocaleString('en-US')+' matching source rows';
  }
  panelUI.content.append(element('p','',view.name+' · '+view.source.sheet+'!'+selectionAddress(view.source.range)));
  for(const field of view.pageFields){
    const items=pivotPageItems({...view,pages:[]},field),active=view.pages.find(p=>p.field===field);
    let index=active?items.findIndex(item=>item.value===active.value):-1;
    if(active&&index<0){index=items.length;items.push(active)}
    const choices=items.map((item,i)=>[i,item.label||item.value||'(blank)']);
    const control=selectInput('Report filter '+field,[['all','(All)'],...choices],index<0?'all':index);
    list.push({items,control});control.onchange=update;
    panelUI.content.append(labelled(field,[control]));
  }
  panelUI.content.append(count);update();panelUI.open(list[0].control);
}
function pivotPagesPanel(view){
  const field=selectInput('Report filter',view.pageFields),status=element('p');
  const panelUI=panel('Show report filter pages','Create sheets',()=>{
    const items=options();
    if(items.length+book.sheets.length>maxSheets)throw Error('This would exceed '+maxSheets+' worksheets.');
    const spec=pivotOptions(view),all=[],used=new Set(model.pivots.flat().map(v=>v.name.toUpperCase()));
    let index=1,cells=0,cost=0;
    for(const item of items){
      while(used.has(('PivotTable'+index).toUpperCase()))index++;
      const pages=[...spec.pages.filter(p=>p.field!==field.value),item];
      const opts={...spec,name:'PivotTable'+index++,pages,at:[0,spec.pageFields.length+1]};
      let dest;
      if(view.filterOnly){
        const n=view.pageFields.length+1;
        const next={...structuredClone(view),name:opts.name,range:[0,n,0,n],first:[0,n],pages};
        dest=pivotFilterSheet(next,'');
      }else{
        const layout=buildPivotLayout(opts);
        const {view:generated,width,height,data,styles}=layout;
        cells+=width*height;cost+=generated.rows.length*generated.cols.length*(generated.source.range[3]-generated.source.range[1]);
        if(cells>blockLimit||cost>30000000)throw Error('Choose fewer report items or a smaller pivot.');
        dest=sheet('',[]);dest.pivotViews=[generated];dest.styles=styles;dest.widths={0:180,1:170};
        for(const [j,row] of data.entries())dest.rows[generated.range[1]+j]=row;
        writePageLabels(dest,generated);dest.freezeRows=generated.first[1];dest.freezeCols=generated.first[0];
      }
      all.push({dest,name:item.label||item.value||'Blank'});
    }
    if(!all.length)throw Error('No matching source rows.');
    const first=book.sheets.length;
    rememberTab();
    change(()=>{
      for(const {dest,name} of all){
        dest.name=uniqueName(name);book.sheets.push(dest);
      }
      book.index=first;
    });
    switchTo(first);notice('Created '+all.length+' report sheets. Undo removes the whole set.');
  });
  function options(){return pivotPageItems(view,field.value)}
  function update(){
    const items=options(),count=items.length;
    panelUI.ok.disabled=count<1||count+book.sheets.length>maxSheets;
    const labels=items.slice(0,5).map(v=>v.label||v.value||'(blank)').join(', ')+(count>5?'…':'');
    status.textContent=count+' new sheets · '+labels;
    panelUI.message.textContent=count+book.sheets.length>maxSheets?'This would exceed '+maxSheets+' worksheets.':'';
  }
  field.onchange=update;
  panelUI.content.append(labelled('Create one sheet per item',[field]),status,
    element('small','','The original stays in place. Each new sheet keeps a PivotTable connected to the same source.'));
  update();panelUI.open(field);
}

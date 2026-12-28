"use strict";
// Write controls in both worksheet/ctrlProp and VML forms. Each receives a
// non-overlapping ID and an inert DrawingML placeholder for newer readers.
function controlPosition(grid,p){
  const axis=(i,offset,size,sizes,base,limit)=>{
    let end=i,rest=offset+size;
    while(end<limit-1&&rest>=(sizes?.[end]||base)){
      rest-=sizes?.[end]||base;end++;
    }
    return [end,rest];
  };
  const [r,rx]=axis(p.x,p.dx,p.width,grid.widths,grid.w,maxCols);
  const [d,dy]=axis(p.y,p.dy,p.height,grid.heights,grid.h,maxRows);
  return [[p.x,p.dx,p.y,p.dy],[r,rx,d,dy]];
}
function controlMarkers(anchor,points,drawing=false){
  for(const [j,[col,x,row,y]] of points.entries()){
    const key=j?'to':'from',item=drawing?drawNode(anchor,'xdr:'+key):xmlChild(anchor,key);
    for(const [field,v] of Object.entries({col,colOff:x*emu,row,rowOff:y*emu}))drawNode(item,'xdr:'+field,{},v);
  }
}
function controlShapeID(ctx,index){return 1025+index+ctx.i*2048}
function controlDrawing(ctx,doc,p,index){
  const id=controlShapeID(ctx,index),anchor=drawNode(doc.documentElement,'xdr:twoCellAnchor',{editAs:'oneCell'});
  controlMarkers(anchor,controlPosition(ctx.drawingGrid,p),true);
  const shape=drawNode(anchor,'xdr:sp',{macro:'',textlink:''}),nv=drawNode(shape,'xdr:nvSpPr');
  const mark=drawNode(nv,'xdr:cNvPr',{id,name:p.name,hidden:1});
  const ext=drawNode(drawNode(mark,'a:extLst'),'a:ext',{uri:'{63B3BB69-23CF-44E3-9099-C40C66FF867C}'});
  const compat=doc.createElementNS('http://schemas.microsoft.com/office/drawing/2010/main','a14:compatExt');
  compat.setAttribute('spid','_x0000_s'+id);ext.append(compat);
  drawNode(nv,'xdr:cNvSpPr');
  const props=drawNode(shape,'xdr:spPr');
  drawNode(drawNode(props,'a:prstGeom',{prst:'rect'}),'a:avLst');
  drawNode(props,'a:noFill');drawNode(drawNode(props,'a:ln'),'a:noFill');
  if(p.caption){
    const body=drawNode(shape,'xdr:txBody');drawNode(body,'a:bodyPr');drawNode(body,'a:lstStyle');
    drawNode(drawNode(drawNode(body,'a:p'),'a:r'),'a:t',{},escapeExcelText(p.caption));
  }
  drawNode(anchor,'xdr:clientData',{fPrintsWithSheet:p.print===false?0:null});
}
function controlExportFields(ctx,p,valuesOnly){
  const state=controlState(p,ctx.i),kind=p.kind;
  const props={objectType:kind},vml={};
  if(formToggle(kind)){
    const mixed=kind==='CheckBox'&&state.value===2;
    if(mixed||state.on){props.checked=mixed?'Mixed':'Checked';vml.Checked=mixed?2:1}
    if(kind==='Radio'&&state.ordinal===1){props.firstButton=1;vml.FirstButton=''}
    props.noThreeD=1;vml.NoThreeD='';
  }
  if(kind==='GBox'||kind==='Button'||formToggle(kind))props.lockText=1;
  if(formStepper(kind)){
    const horiz=p.horizontal&&kind==='Scroll';
    Object.assign(props,{val:state.value,min:p.min,max:p.max,inc:p.step,page:p.page,dx:16,horiz:horiz?1:null});
    Object.assign(vml,{Val:state.value,Min:p.min,Max:p.max,Inc:p.step,Page:p.page,Dx:16,Horiz:horiz?'':null});
  }
  if(formPicker(kind)){
    const sel=Math.max(0,Math.min(65535,state.value));
    props.sel=sel;props.val=0;props.noThreeD=1;
    if(kind==='Drop'){props.dropStyle='combo';props.dropLines=p.lines||8;vml.DropStyle='Combo';vml.DropLines=props.dropLines}
    vml.Sel=sel;vml.SelType='Single';vml.NoThreeD2='';
    if(!valuesOnly&&p.items){
      try{formAddress(p.items,ctx.i,true);props.fmlaRange=vml.FmlaRange=p.items}
      catch{ctx.warnings.add('A list range could not be saved.')}
    }
  }
  if(state.link&&!valuesOnly&&(kind!=='Radio'||state.ordinal===1)){
    if(state.target)props.fmlaLink=vml.FmlaLink=state.link;
    else ctx.warnings.add('A form control link could not be saved.');
  }
  if(p.script&&!valuesOnly)ctx.warnings.add('Form buttons keep Blood scripts only in Khartoum files.');
  return {props,vml};
}
function writeFormControls(ctx,valuesOnly){
  const {s,types,files,xml}=ctx;
  if(!s.controls?.length)return '';
  const host=sheetTag(xml,'controls');
  // Consumers predating Office 2010 use the VML fallback.
  const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
  const alternate=xml.createElementNS(mc,'mc:AlternateContent');
  const choice=xml.createElementNS(mc,'mc:Choice');
  alternate.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:x14',nsExcel14);
  choice.setAttribute('Requires','x14');alternate.append(choice);host.before(alternate);choice.append(host);
  const grid=ctx.drawingGrid;
  const encoded=v=>String(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'')
    .replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
  let legacy='<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">'+
    '<v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>'+
    '<o:lock v:ext="edit" shapetype="t"/></v:shapetype>';
  for(const [j,p] of s.controls.entries()){
    const id=controlShapeID(ctx,j),part='xl/ctrlProps/ctrlProp'+id+'.xml',points=controlPosition(grid,p);
    const {props,vml}=controlExportFields(ctx,p,valuesOnly);
    const doc=newDocument('formControlPr',nsExcel14);
    for(const [k,v] of Object.entries(props))if(v!=null)doc.documentElement.setAttribute(k,String(v));
    savePart(files,part,doc);
    xmlChild(types.documentElement,'Override',{PartName:'/'+part,ContentType:'application/vnd.ms-excel.controlproperties+xml'});
    const item=xmlChild(host,'control',{shapeId:id,'r:id':addRelationship(ctx,'ctrlProp','../'+part.slice(3)),name:p.name});
    const opt=xmlChild(item,'controlPr',{defaultSize:0,autoPict:0,print:p.print===false?0:null});
    controlMarkers(xmlChild(opt,'anchor',{moveWithCells:1}),points);
    const {x:left,y:top}=drawingLocation(ctx,p);
    const style='position:absolute;margin-left:'+left*.75+'pt;margin-top:'+top*.75+'pt;width:'+p.width*.75+'pt;height:'+p.height*.75+'pt;z-index:'+(j+1);
    legacy+='<v:shape id="_x0000_s'+id+'" type="#_x0000_t201" style="'+style+'" o:insetmode="auto"'+
      (formToggle(p.kind)||formPassive(p.kind)?' filled="f" stroked="f"':'')+'><o:lock v:ext="edit" rotation="t"/>';
    if(p.caption)legacy+='<v:textbox><div style="text-align:'+(p.kind==='Button'?'center':'left')+'">'+encoded(p.caption)+'</div></v:textbox>';
    legacy+='<x:ClientData ObjectType="'+controlName(p.kind)+'"><x:SizeWithCells/><x:Anchor>'+points.flat().join(', ')+'</x:Anchor>';
    if(p.print===false)legacy+='<x:PrintObject>False</x:PrintObject>';
    if(p.kind==='Button')legacy+='<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign>';
    for(const [name,value] of Object.entries(vml))if(value!=null)
      legacy+=value===''?'<x:'+name+'/>':'<x:'+name+'>'+encoded(value)+'</x:'+name+'>';
    legacy+='</x:ClientData></v:shape>';
  }
  return legacy;
}

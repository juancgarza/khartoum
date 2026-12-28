"use strict";
function shapePanel(index=-1,initial='roundRect'){
  const s=current(),prior=s.shapes?.[index];
  const base=prior||{...shapeDefaults(initial),x:a.x,y:a.y,dx:3,dy:3,width:202,height:78,
    name:newShapeName(s,shapeType(initial)),text:initial==='textBox'?'Text box':''};
  const ui=panel('Shapes and text boxes',prior?'Save changes':'Insert shape',()=>{
    const next=read();
    if(next.link)formAddress(next.link);
    hyperlink.apply(next);
    change(()=>{
      if(prior)s.shapes[index]=next;else(s.shapes??=[]).push(next);
      validateShapes(s);
    },true);
    revealCell(next.x,next.y);
  });
  ui.dialog.classList.add('shape-panel','object-panel');
  const selector=selectInput('Select shape',[[-1,'New shape'],...(s.shapes||[]).map((v,i)=>[i,v.name])],index);
  selector.onchange=()=>{ui.dialog.close();shapePanel(+selector.value)};
  const kind=selectInput('Shape',shapeTypes,base.kind);
  const name=textInput('Shape name',base.name);
  const size=objectDimensions(base);
  const num=(label,value,min,max,step='any')=>{
    const el=textInput(label,value,'number');Object.assign(el,{min,max,step});return el;
  };
  const text=textInput('Shape text',base.text||'','textarea');text.rows=3;
  const link=textInput('Linked cell',base.link||'');link.placeholder="Optional · A1 or 'Data sheet'!D3";
  const alt=textInput('Alternative text',base.alt||'');
  const fill=textInput('Fill color',base.fill||'#b91c40','color'),outline=textInput('Outline color',base.line||'#842338','color');
  const noFill=checkBox('No fill',!base.fill),noLine=checkBox('No outline',!base.line);
  const ink=textInput('Text color',base.ink,'color'),bold=checkBox('Bold',base.bold),italic=checkBox('Italic',base.italic);
  const font=num('Font size',base.size,1,546),weight=num('Line width',base.weight,0,128);
  const opacity=num('Transparency',Math.round((1-(base.opacity??1))*100),0,100,1);
  const angle=num('Rotation',base.angle||0,-360,360);
  const direction=selectInput('Text direction',shapeTextModes,base.direction||'horz');
  const gradient=checkBox('Gradient',!!base.gradient);
  const endColor=textInput('End color',base.gradient?.stops.at(-1).color||'#fb855a','color');
  const slope=num('Gradient angle',base.gradient?.angle??90,0,359.99999);
  const shade=group(labelled('End color',[endColor]),labelled('Angle (°)',[slope]));
  const align=selectInput('Alignment',[['left','Left'],['center','Center'],['right','Right']],base.align);
  const vertical=selectInput('Vertical',[['top','Top'],['center','Middle'],['bottom','Bottom']],base.vertical);
  const flipX=checkBox('Flip horizontally',base.flipX),flipY=checkBox('Flip vertically',base.flipY);
  const print=checkBox('Print with sheet',base.print!==false),hide=checkBox('Hide shape',!!base.hidden);
  const dash=selectInput('Line style',shapeDashes,base.dash);
  const head=selectInput('Start',shapeEnds,base.head),tail=selectInput('End',shapeEnds,base.tail);
  const preview=element('div','shape-preview');
  const swatch=element('div','shape-swatch');
  const caption=element('small','shape-caption');
  preview.append(swatch,caption);
  const fillBox=labelled('Fill',[fill,noFill.row]),lineBox=labelled('Outline',[outline,noLine.row]);
  const arrows=group(labelled('Start',[head]),labelled('End',[tail]));
  const fonts=group(labelled('Text',[ink]),labelled('Size',[font]),labelled('Align',[align]),labelled('Vertical',[vertical]));
  const underline=checkBox('Underline',base.underline),strike=checkBox('Strikethrough',base.strike);
  const style=group(bold.row,italic.row,underline.row,strike.row);style.classList.add('shape-styles');
  const textArea=labelled('Text',[text]);
  const hyperlink=drawingLinkEditor(base.hyperlink);
  const format=element('details','shape-more');
  format.append(element('summary','','Size, position and accessibility'),size.row,group(labelled('Rotation (°)',[angle]),
    labelled('Text direction',[direction])),labelled('Alternative text',[alt]),group(flipX.row,flipY.row),group(print.row,hide.row));
  const inputs=element('div','shape-settings');
  if(s.shapes?.length)inputs.append(labelled('Select shape',[selector]));
  inputs.append(group(labelled('Shape',[kind]),labelled('Name',[name])),textArea,labelled('Linked cell',[link]),fonts,style,
    group(fillBox,lineBox,labelled('Line width',[weight])),group(labelled('Line style',[dash]),labelled('Transparency (%)',[opacity])),arrows,gradient.row,shade,hyperlink.pane,format);
  ui.content.append(preview,inputs);
  function read(){
    const data={...base,...size.read(),kind:kind.value,name:name.value.trim(),text:text.value,link:link.value.trim().replace(/^=/,''),
      ink:ink.value,size:+font.value,weight:+weight.value,angle:+angle.value,fill:noFill.el.checked||shapeLine(kind.value)?'':fill.value,
      opacity:1-Number(opacity.value)/100,line:noLine.el.checked?'':outline.value,alt:alt.value.trim(),dash:dash.value,
      head:head.value,tail:tail.value,align:align.value,vertical:vertical.value,flipX:flipX.el.checked,flipY:flipY.el.checked,
      print:print.el.checked,hidden:hide.el.checked,bold:bold.el.checked,italic:italic.el.checked};
    data.direction=direction.value;
    if(gradient.el.checked&&data.fill){
      const stops=base.gradient?.stops.map(s=>({...s}))||[{at:0,alpha:1},{at:1,alpha:1}];
      stops[0].color=data.fill;stops.at(-1).color=endColor.value;
      data.gradient={angle:+slope.value,scaled:!!base.gradient?.scaled,stops};
    }else delete data.gradient;
    data.underline=underline.el.checked?base.underline||true:false;data.strike=strike.el.checked;
    if(!data.link)delete data.link;
    if(base.runs){
      const runs=spliceTextRuns(base.text,data.text,base.runs),clear={};
      for(const k of ['bold','italic','underline','strike','size','ink']){
        if((k==='ink'?base[k].toLowerCase():base[k]||false)!==data[k])clear[k==='ink'?'color':k]=null;
      }
      const changed=patchTextRuns(runs,0,data.text.length,clear);
      if(changed.some(r=>Object.keys(r.style).length))data.runs=changed;
      else delete data.runs;
    }
    return data;
  }
  function refresh(){
    const line=shapeLine(kind.value);
    arrows.hidden=!line;
    text.disabled=!!link.value.trim();
    textArea.hidden=text.disabled;
    fill.disabled=noFill.el.checked||line;outline.disabled=noLine.el.checked;
    noFill.el.disabled=line;opacity.disabled=fill.disabled;
    gradient.row.hidden=fill.disabled;shade.hidden=fill.disabled||!gradient.el.checked;
    slope.disabled=shade.hidden;endColor.disabled=shade.hidden;
    try{
      const data=read();
      const ratio=Math.min(1,202/data.width,(matchMedia('(max-width:680px)').matches?106:134)/data.height);
      const node=shapeContent(data);
      node.style.width=data.width+'px';node.style.height=data.height+'px';
      node.style.transform='scale('+ratio+') '+node.style.transform;
      swatch.replaceChildren(node);
      caption.textContent=(data.link||shapeType(data.kind))+' · '+data.width+' × '+data.height;
    }catch(error){swatch.replaceChildren();caption.textContent=error.message}
  }
  kind.onchange=()=>{
    const props=shapeDefaults(kind.value);
    if(!prior){
      name.value=newShapeName(s,shapeType(kind.value));
      noFill.el.checked=!props.fill;noLine.el.checked=!props.line;
      fill.value=props.fill||'#b91c40';outline.value=props.line||'#842338';
      ink.value=props.ink;bold.el.checked=props.bold;
      align.value=props.align;weight.value=props.weight;
    }
    if(shapeLine(kind.value)){
      noLine.el.checked=false;tail.value=props.tail;
    }else{head.value='none';tail.value='none'}
    refresh();
  };
  if(prior)ui.footer.prepend(action('Remove',()=>{
    change(()=>s.shapes.splice(index,1),true);ui.dialog.close();
  },'remove-object','Trash2'));
  inputs.oninput=()=>{ui.message.textContent='';refresh()};inputs.onchange=refresh;
  ui.open(!base.link&&(prior||initial==='textBox')?text:kind);refresh();
}

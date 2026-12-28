"use strict";
function validatePage(s){
  for(const v of [s.zoom,s.normalZoom,s.breakZoom])if(v!=null&&(!Number.isInteger(v)||v<10||v>400))throw Error('Invalid sheet zoom.');
  if(s.pageBreakPreview!=null&&typeof s.pageBreakPreview!=='boolean')throw Error('Invalid sheet view.');
  const p=s.page;if(!p)return;
  const requirePage=ok=>{if(!ok)throw Error('Invalid print settings for '+s.name+'.')};
  requirePage(typeof p==='object'&&!Array.isArray(p));
  if(p.areas){
    requirePage(Array.isArray(p.areas)&&p.areas.length<=1024);
    for(const range of p.areas){
      requirePage(Array.isArray(range)&&range.length===4);
      safeArea(...range,Number.MAX_SAFE_INTEGER);
    }
  }
  for(const [title,key,limit] of [['rows','rowBreaks',maxRows],['columns','colBreaks',maxCols]]){
    const a=p[title],b=p[key];
    if(a)requirePage(Array.isArray(a)&&a.length===2&&a.every(n=>Number.isInteger(n)&&n>=0&&n<limit)&&a[0]<=a[1]);
    if(b)requirePage(Array.isArray(b)&&b.length<=1026&&b.every((n,i)=>Number.isInteger(n)&&n>(b[i-1]||0)&&n<limit));
  }
  if(p.margins)for(const k of Object.keys(defaultMargins)){
    const n=p.margins[k];requirePage(Number.isFinite(n)&&n>=0&&n<=100);
  }
  if(p.headers)for(const k of pageFields){
    if(p.headers[k]!=null)requirePage(typeof p.headers[k]==='string'&&p.headers[k].length<=32767);
  }
  if(p.first!=null)requirePage(Number.isInteger(p.first)&&p.first>=1&&p.first<=4294967295);
  if(p.scale!=null)requirePage(Number.isInteger(p.scale)&&p.scale>=10&&p.scale<=400);
  if(p.order)requirePage(['downThenOver','overThenDown'].includes(p.order));
}
function shiftPage(p,horizontal,shiftRange,shift){
  const axis=horizontal?'columns':'rows',key=horizontal?'colBreaks':'rowBreaks',limit=horizontal?maxCols:maxRows;
  if(p.areas)p.areas=p.areas.map(range=>{
    const j=horizontal?0:1;
    return range[j]===0&&range[j+2]===limit-1?range:shiftRange(range);
  }).filter(Boolean);
  if(p[axis]){
    const [l,r]=p[axis],range=shiftRange(horizontal?[l,0,r,0]:[0,l,0,r]);
    if(range)p[axis]=horizontal?[range[0],range[2]]:[range[1],range[3]];
    else delete p[axis];
  }
  if(p[key])p[key]=p[key].map(shift).filter(n=>n>0&&n<limit);
}
function pageBreakList(raw,rows){
  if(!raw.trim())return [];
  const breaks=raw.trim().toUpperCase().split(/[\s,;]+/).map(str=>{
    const valid=rows?/^\d+$/:/^[A-Z]{1,3}$/;
    if(!valid.test(str))throw Error(rows?'Use numbers to break before rows.':'Use letters to break before columns.');
    const id=rows?Number(str)-1:position(str+'1')[0];
    if(id<1||id>=(rows?maxRows:maxCols))throw Error('Add a break after the first row or column.');
    return id;
  });
  return [...new Set(breaks)].sort((a,b)=>a-b);
}
function pageDialog(refresh){
  const s=current(),p=s.page||{},headers={...p.headers},images={...p.images};
  const ui=panel('Page setup','Apply',apply);
  ui.dialog.classList.add('page-options');
  const tabs=group(),bodies=[];
  function tab(label){
    const block=element('div','page-fields');
    const toggle=action(label,()=>{
      for(const [node,b] of bodies){
        node.hidden=node!==block;b.setAttribute('aria-pressed',String(node===block));
      }
    });
    tabs.append(toggle);bodies.push([block,toggle]);return block;
  }
  const sheet=tab('Sheet'),caption=tab('Headers & footers'),margins=tab('Layout');
  ui.content.append(tabs,sheet,caption,margins);bodies[0][1].click();
  const areas=textInput('Print ranges',p.areas?.map(a=>selectionAddress(a)).join(', ')||'');
  areas.placeholder='Entire sheet';
  const pick=action('Use selection',()=>{areas.value=selectionAddress(rect())},'outline');
  const add=action('Add',()=>{areas.value=[areas.value.trim(),selectionAddress(rect())].filter(Boolean).join(', ')},'outline');
  const clear=action('Clear',()=>{areas.value=''},'outline');
  const rows=textInput('Rows to repeat',p.rows?.map(n=>n+1).join(':')||'');
  const cols=textInput('Columns to repeat',p.columns?.map(col).join(':')||'');
  rows.placeholder='1:2';cols.placeholder='A:B';
  const rb=textInput('Break before rows',p.rowBreaks?.map(n=>n+1).join(', ')||'');
  const cb=textInput('Break before columns',p.colBreaks?.map(col).join(', ')||'');
  rb.placeholder='25, 49';cb.placeholder='F, K';
  const order=selectInput('Page order',[['downThenOver','Down, then across'],['overThenDown','Across, then down']],p.order||'downThenOver');
  const scale=textInput('Print scale',p.scale||100,'number');scale.min=10;scale.max=400;
  const fit=selectInput('Fit to page',[['width','Fit columns'],['page','Fit sheet'],['actual','Scale by percent']],printPreferences(s).fit);
  fit.onchange=()=>{scale.disabled=fit.value!=='actual'};fit.onchange();
  sheet.append(labelled('Print areas',[areas]),group(pick,add,clear),
    element('small','','Separate areas with commas. Each starts on a new page.'),
    group(labelled('Rows to repeat',[rows]),labelled('Columns to repeat',[cols])),
    group(labelled('Break before rows',[rb]),labelled('Break before columns',[cb])),
    group(labelled('Scaling',[fit]),labelled('Percent',[scale])),
    element('small','','Fit columns ignores column breaks. Fit sheet ignores both kinds of breaks.'));
  const first=checkBox('Different first page',headers.differentFirst),even=checkBox('Odd and even pages',headers.differentOddEven);
  const variant=selectInput('Edit header and footer',[['odd','Default'],['first','First page'],['even','Even pages']],'odd');
  const header=textInput('Page header','','textarea'),footer=textInput('Page footer','','textarea');
  const preview=element('div','caption-sample');
  const tools=group();
  let active=header;
  function update(){
    const key=variant.value;
    const ctx={index:key==='even'?2:1,total:4,sheet:s.name,date:new Date()};
    headers[key+'Header']=header.value;headers[key+'Footer']=footer.value;
    preview.replaceChildren(pageCaption(header.value,{...ctx,field:key+'Header',images}),
      pageCaption(footer.value,{...ctx,field:key+'Footer',images}));
  }
  function choose(){
    variant.options[0].text=even.el.checked?'Odd pages':'Default';
    variant.options[1].disabled=!first.el.checked;variant.options[2].disabled=!even.el.checked;
    if(variant.selectedOptions[0].disabled)variant.value='odd';
    header.value=headers[variant.value+'Header']||'';footer.value=headers[variant.value+'Footer']||'';
    update();
  }
  for(const el of [variant,first.el,even.el])el.onchange=choose;
  for(const el of [header,footer]){
    el.onfocus=()=>active=el;el.oninput=update;el.rows=2;el.maxLength=255;
  }
  for(const [name,code] of [['Left','&L'],['Center','&C'],['Right','&R'],['Sheet','&A'],['File','&F'],['Page','&P / &N'],['Date','&D'],['Time','&T']]){
    tools.append(action(name,()=>{
      active.setRangeText(code,active.selectionStart,active.selectionEnd,'end');active.focus();update();
    },'outline'));
  }
  tools.append(action('Picture…',()=>pagePictureEditor(images,variant.value,header,footer,active===footer?'CF':'CH',update),'outline','FileImage'));
  choose();tools.classList.add('page-codes');
  caption.append(group(first.row,even.row),variant,tools,labelled('Header',[header]),labelled('Footer',[footer]),
    element('small','','Choose a field to insert it at the cursor. Use && for a literal ampersand.'),preview);
  const inputs={};
  for(const k of Object.keys(defaultMargins)){
    const el=textInput(k+' margin',p.margins?.[k]??defaultMargins[k],'number');
    el.min=0;el.max=100;el.step='any';inputs[k]=el;
  }
  const h=checkBox('Horizontally',p.horizontalCentered),v=checkBox('Vertically',p.verticalCentered);
  const number=textInput('First page number',p.first||'','number');number.min=1;number.placeholder='Automatic';
  margins.append(group(labelled('Page order',[order]),labelled('First page number',[number])),
    labelled('Center on page',[group(h.row,v.row)]),element('small','','Margins in inches'));
  for(const [l,r] of [['left','right'],['top','bottom'],['header','footer']]){
    const field=k=>labelled(k[0].toUpperCase()+k.slice(1),[inputs[k]]);
    margins.append(group(field(l),field(r)));
  }
  function apply(){
    if(s!==current())throw Error('The sheet changed. Open Page setup again.');
    const page={order:order.value,margins:{}};
    if(areas.value.trim())page.areas=areas.value.split(',').map(pageRange);
    if(rows.value.trim())page.rows=pageAxisRange(rows.value,true);
    if(cols.value.trim())page.columns=pageAxisRange(cols.value,false);
    if(rb.value.trim())page.rowBreaks=pageBreakList(rb.value,true);
    if(cb.value.trim())page.colBreaks=pageBreakList(cb.value,false);
    if(h.el.checked)page.horizontalCentered=true;
    if(v.el.checked)page.verticalCentered=true;
    if(number.value)page.first=+number.value;
    if(+scale.value!==100)page.scale=+scale.value;
    for(const [k,el] of Object.entries(inputs))page.margins[k]=el.value?+el.value:defaultMargins[k];
    const text=Object.fromEntries(Object.entries(headers).filter(([k,v])=>!pageFields.includes(k)||v));
    if(pageFields.some(k=>text[k]))page.headers={...text,differentFirst:first.el.checked,differentOddEven:even.el.checked};
    validatePage({name:s.name,page});
    const prefs={...printPreferences(s),fit:fit.value};
    if(page.headers)prefs.titles=true;
    if(page.rows||page.columns)prefs.repeat=true;
    paperSize(prefs,page);
    change(()=>{savePagePictures(page,images);s.page=page;s.print=prefs},true);
    refresh?.(prefs);
  }
  ui.open(areas);
}

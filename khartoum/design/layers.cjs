// Turn the running, disposable demo into editable design layers. Keep text,
// strokes, fills and controls as DOM. A chart or logo is one vector layer.
module.exports=function designLayers({selector}){
  const start=document.querySelector(selector),clip=new DOMRect(0,0,innerWidth,innerHeight);
  const S=n=>getComputedStyle(n);
  const text=(str)=>String(str).replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;");
  const clean=c=>c.replace(/color\(srgb (\S+) (\S+) (\S+)\)/g,(_,r,g,b)=>"#"+[r,g,b].map(a=>Math.round(+a*255).toString(16).padStart(2,"0")).join("")).replace(/rgb\((\d+), (\d+), (\d+)\)/g,(_,r,g,b)=>"#"+[r,g,b].map(n=>(+n).toString(16).padStart(2,"0")).join(""));
  function coords(r,x0,y0){
    const rnd=Math.round;
    return 'position:absolute;left:'+(rnd(r.x)-rnd(x0))+'px;top:'+(rnd(r.y)-rnd(y0))+'px;width:'+(rnd(r.right)-rnd(r.left))+'px;height:'+(rnd(r.bottom)-rnd(r.top))+'px;';
  }
  function common(n){
    const css=S(n);
    return 'font-family:'+(/mono|kinky/i.test(css.fontFamily)?'monospace':'Arial')+';font-size:'+css.fontSize+';font-weight:'+css.fontWeight+';color:'+clean(css.color)+';';
  }
  function visible(r,bounds){
    return r.width>0&&r.height>0&&r.right>bounds.left&&r.bottom>bounds.top&&r.left<bounds.right&&r.top<bounds.bottom;
  }
  function svg(n){
    const clone=n.cloneNode(true),src=[n,...n.querySelectorAll("*")];
    for(const [i,part] of [clone,...clone.querySelectorAll("*")].entries()){
      const css=S(src[i]);
      part.removeAttribute("class");part.removeAttribute("style");
      if(part.hasAttribute("fill")||part===clone||part.tagName==="text")part.setAttribute("fill",clean(css.fill));
      if(part.hasAttribute("stroke"))part.setAttribute("stroke",clean(css.stroke));
      if(part.tagName==="text")part.setAttribute("font-family","monospace");
    }
    const r=n.getBoundingClientRect();
    clone.setAttribute("width",Math.round(r.width));clone.setAttribute("height",Math.round(r.height));
    return clone.outerHTML;
  }
  function div(style,content,tag="div"){
    return "<"+tag+' style="'+style+'">'+content+"</"+tag+">";
  }
  function walk(n,x,y,bounds){
    if(n.nodeType===3){
      if(!n.data.trim())return "";
      const r=document.createRange();r.selectNodeContents(n);
      const b=r.getBoundingClientRect();
      if(!visible(b,bounds))return "";
      const owner=S(n.parentElement);
      const style=common(n.parentElement)+'letter-spacing:'+owner.letterSpacing+';text-transform:'+owner.textTransform+';white-space:nowrap;';
      if(r.getClientRects().length===1||!n.data.includes('\n')){
        const line=r.getClientRects().length>1?S(n.parentElement).lineHeight:Math.round(b.height)+'px';
        const str=n.parentElement.matches('.sql-ink,.sql-ink span')?n.data:n.data.trim();
        return div(coords(b,x,y)+style+'line-height:'+line+';overflow:visible;',text(str).replaceAll(' ','&nbsp;'),'span');
      }
      let out="",i=0;
      for(const str of n.data.split('\n')){
        if(str.trim()){
          r.setStart(n,i);r.setEnd(n,i+str.length);
          const rect=r.getBoundingClientRect();
          if(visible(rect,bounds))out+=div(coords(rect,x,y)+style+'line-height:'+Math.round(rect.height)+'px;',text(str).replaceAll(' ','&nbsp;'),'span');
        }
        i+=str.length+1;
      }
      return out;
    }
    if(n.nodeType!==1)return "";
    const style=S(n);
    if(style.display==="none"||style.visibility==="hidden"||style.opacity==="0"||n.matches("br,script,option,.sql-editor textarea,.visually-hidden"))return "";
    const r=n.getBoundingClientRect();
    // These are layout containers for the sparse grid, with intentionally
    // zero-sized boxes or content far outside its viewport.
    const flatten=n.matches("#canvas,#grid,thead,tbody,#charts,#grid tr");
    if(flatten||style.display==="contents")return Array.from(n.childNodes,c=>walk(c,x,y,bounds)).join("");
    if(!visible(r,bounds))return "";
    let pos=coords(r,x,y),decoration="";
    if(n.tagName==="svg")return div(pos,svg(n));
    if(style.backgroundColor!=="rgba(0, 0, 0, 0)")decoration+="background:"+clean(style.backgroundColor)+";";
    if(style.borderRadius!=="0px")decoration+="border-radius:"+style.borderRadius+";";
    if(style.borderWidth&&style.borderWidth!=="0px"&&!style.borderWidth.includes(" ")){
      decoration+="border:"+style.borderTopWidth+" solid "+clean(style.borderTopColor)+";";
    }else{
      for(const side of ["Top","Right","Bottom","Left"])if(parseFloat(style["border"+side+"Width"]))
        decoration+="border-"+side.toLowerCase()+":"+style["border"+side+"Width"]+" solid "+clean(style["border"+side+"Color"])+";";
    }
    const left=r.x+parseFloat(style.borderLeftWidth),top=r.y+parseFloat(style.borderTopWidth);
    const crop=(style.overflowX!=="visible"||style.overflowY!=="visible")&&!n.matches(".studio-object-top h2,.studio-message,.studio-query-label,.studio-item b");
    const box=!crop?bounds:{left:Math.max(bounds.left,r.left),top:Math.max(bounds.top,r.top),right:Math.min(bounds.right,r.right),bottom:Math.min(bounds.bottom,r.bottom)};
    if(style.opacity!=="1")decoration+="opacity:"+style.opacity+";";
    let body="";
    if(n.matches("#grid td,#grid th")){
      const align=n.tagName==="TH"?"center":style.textAlign==="right"||n.classList.contains("num")?"right":"left";
      const value=n.firstElementChild?.matches(".visually-hidden")?"":text(n.textContent.trim());
      if(!value&&n.tagName==="TD")return "";
      if(n.matches(".focus"))decoration+="box-shadow:inset 0 0 0 2px #ff4258;";
      return div(pos+decoration+common(n)+"text-align:"+align+";padding:0 11px;line-height:"+Math.round(r.height-1)+"px;",value);
    }
    if(n.matches("select,input,textarea")){
      const value=n.tagName==="SELECT"?n.selectedOptions[0]?.text:n.value;
      const pad=parseFloat(style.paddingLeft);
      const size=(n.matches("#address")?"text-align:center;":"padding-left:"+pad+"px;");
      body=div('position:absolute;left:0px;top:0px;width:'+Math.round(r.width-2)+'px;line-height:'+Math.round(r.height-2)+'px;'+size+common(n)+(!value?'color:#969295;':''),text(value||n.placeholder||""));
      if(n.tagName==="SELECT")body+=div('position:absolute;right:6px;top:5px;color:#a8a6a4;','⌄');
    }else{
      body=Array.from(n.childNodes,c=>walk(c,left,top,box)).join("");
    }
    if(n.matches(".workspace-nav button.on"))body+=div("position:absolute;left:10px;right:10px;bottom:0;height:3px;background:#ff4258;","");
    if(n.matches(".studio-item.selected"))body+=div("position:absolute;left:0;top:0;bottom:0;width:2px;background:#ff5067;","");

    if(!decoration&&!body)return "";
    if(n.id==="viewport"){
      const paths=[];
      for(const td of n.querySelectorAll("#grid td")){
        if(td.textContent)continue;
        const rect=td.getBoundingClientRect();
        if(rect.x>=innerWidth||rect.y>=innerHeight)continue;
        paths.push("M"+Math.round(rect.x-left)+" "+Math.round(rect.bottom-top)+"H"+Math.round(rect.right-left)+"V"+Math.round(rect.y-top));
      }
      body='<svg width="'+Math.round(r.width)+'" height="'+Math.round(r.height)+'" viewBox="0 0 '+Math.round(r.width)+' '+Math.round(r.height)+'" fill="none"><path stroke="#303033" d="'+paths.join("")+'"/></svg>'+body;
    }
    return div(pos+decoration+(crop?"overflow:hidden;":""),body);
  }
  return '<style>*{box-sizing:border-box}</style>'+walk(start,0,0,clip);
}

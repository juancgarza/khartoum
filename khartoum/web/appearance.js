"use strict";
// These preferences affect the interface only. Rendering the same workbook on
// another device or exporting an .xlsx must retain the author's cell styles.
const appearanceKey="khartoum.appearance.v1";
const lookGroups=[
  ["theme","Theme",[["blood","Blood"],["paper","Paper"]]],
  ["density","Row spacing",[["compact","Compact"],["auto","Auto"],["touch","Touch"]]],
  ["face","Table text",[["mono","OpenMono"],["sans","Sans"]]],
  ["lines","Grid contrast",[["subtle","Subtle"],["normal","Standard"],["bold","Strong"]]]
];
const defaultLook={theme:"blood",density:"auto",face:"mono",lines:"normal"};
// A note on the design board can travel to the full app as plain text.
// Only the four enumerated interface values are accepted.
function parseAppearance(text){
  const parts=text.split("/").map(s=>s.trim().toLowerCase());
  if(parts.length!==lookGroups.length)return null;
  const look={};
  for(const [index,[key,,options]] of lookGroups.entries()){
    const found=options.find(([value,label])=>label.toLowerCase()===parts[index]||value===parts[index]);
    if(!found)return null;
    look[key]=found[0];
  }
  return look;
}
function surfaceLook(data=document.documentElement.dataset){
  return Object.fromEntries(lookGroups.map(([key,,options])=>
    [key,options.some(([value])=>value===data?.[key])?data[key]:defaultLook[key]]));
}
function loadLook(){
  let data;
  try{data=JSON.parse(localStorage.getItem(appearanceKey))}catch{}
  const root=document.documentElement;
  Object.assign(root.dataset,{...surfaceLook(data),theme:surfaceLook().theme});
}
function setLook(data,save=false){
  const next=surfaceLook(data);
  Object.assign(document.documentElement.dataset,next);
  if(save){
    const {density,face,lines}=next;
    try{localStorage.setItem(appearanceKey,JSON.stringify({density,face,lines}))}catch{}
  }
  changeTheme(next.theme,save);
}
function appearanceDialog(){
  if(document.querySelector(".appearance[open]"))return;
  const saved=surfaceLook(),sandbox=!!document.getElementById("hintBox");
  const dialog=element("dialog","appearance");
  dialog.setAttribute("aria-label","Appearance");
  const title=element("h2","","Appearance");
  const close=button("Close appearance","X",()=>dialog.close());
  let proposal=saved;
  const full=action("Preview",()=>compare(true),"outline","Eye");
  const head=group(iconSpan("SlidersHorizontal"),title,flexSpace(),full,close);
  const body=element("div","look-options"),inputs=[];
  const summary=textInput("Current appearance");
  summary.maxLength=96;summary.spellcheck=false;summary.onclick=()=>summary.select();
  const share=element("div","look-share"),message=element("small","");
  message.setAttribute("role","status");
  const copy=button("Copy appearance","Copy",async()=>{
    summary.select();
    try{
      if(sandbox)throw Error();
      await navigator.clipboard.writeText(summary.value);
      message.textContent="Settings copied.";
    }catch{message.textContent="Text selected. Use Copy or Ctrl / Cmd + C."}
  });
  function issue(text=""){
    message.textContent=text;
    summary.setAttribute("aria-invalid",String(!!text));
    copy.disabled=full.disabled=apply.disabled=!!text;
  }
  function reflect(look){
    issue();
    for(const item of inputs)item.checked=look[item.name]===item.value;
    const parts=lookGroups.map(([key,,items])=>items.find(([value])=>value===look[key])[1]);
    summary.value=parts.join(" / ");
  }
  function preview(value){
    proposal=surfaceLook(value);
    setLook(proposal);reflect(proposal);
  }
  for(const [key,label,options] of lookGroups){
    const set=element("fieldset","look-"+key);
    set.append(element("legend","",label));
    const choices=element("div","look-choices");
    for(const [value,caption] of options){
      const input=element("input");input.name=key;input.value=value;input.type="radio";
      input.onchange=()=>{if(input.checked)preview({...surfaceLook(),[key]:value})};
      const option=element("label"),name=element("span","",caption);
      inputs.push(input);
      if(key==="theme"){
        const tile=element("span","look-sample "+value);
        tile.setAttribute("aria-hidden","true");
        tile.append(element("span","","A"),element("span","","B"),element("span","","Hay"),element("span","","620"));
        name.prepend(tile);
      }
      if(key==="face")name.className="look-"+value;
      option.append(input,name);choices.append(option);
    }
    set.append(choices);body.append(set);
  }
  const help=element("p","",sandbox?
    "Copy this line to a board note or paste it into Appearance in the app. Paste a different combination here to try it.":
    "Paste a combination from the design board to preview it. These settings affect all four tabs in this browser. Your workbook stays the same.");
  const reset=action("Reset",()=>preview(defaultLook),"reset-look","RotateCcw");
  const cancel=action("Cancel",()=>dialog.close());
  const apply=action("Apply",()=>{
    setLook(proposal,!sandbox);dialog.close("apply");
  },"primary","Check");
  const end=group(reset,flexSpace(),cancel,apply);
  end.classList.add("look-footer");
  reflect(saved);
  function loadText(){
    const next=parseAppearance(summary.value);
    if(!next){issue("Use theme / row spacing / table text / grid contrast.");return}
    preview(next);
    message.textContent="Preview updated. Choose Apply to keep it.";
  }
  summary.oninput=loadText;
  summary.onpaste=e=>{
    if(!e.clipboardData)return;
    e.preventDefault();
    summary.value=e.clipboardData.getData("text/plain").trim().slice(0,128);
    loadText();
  };
  share.append(group(element("span","","Share settings"),flexSpace(),copy),summary,message,help);
  body.append(share);
  const original=action("Original",()=>compare(false));
  const changed=action("Preview",()=>compare(true));
  const settings=action("Settings",()=>{
    dialog.classList.remove("compare");
    setLook(proposal);full.focus();
  },"outline","SlidersHorizontal");
  const switcher=group(original,changed,settings);
  switcher.classList.add("look-compare");
  function compare(active){
    dialog.classList.add("compare");
    original.setAttribute("aria-pressed",String(!active));
    changed.setAttribute("aria-pressed",String(active));
    setLook(active?proposal:saved);
    (active?changed:original).focus({preventScroll:true});
  }
  dialog.append(head,body,end,switcher);
  dialog.onclose=()=>{
    dialog.remove();
    if(dialog.returnValue!=="apply")setLook(saved);
    const active=document.activeElement;
    if(!active||active===document.body){
      (document.querySelector('#studio[open] .command-open')||document.getElementById('viewport')||document.querySelector(".sheet-preview"))?.focus({preventScroll:true});
    }
  };
  dialog.addEventListener("pointerdown",e=>{
    const r=dialog.getBoundingClientRect();
    if(e.target===dialog&&(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)){
      if(dialog.classList.contains("compare"))settings.click();else dialog.close();
    }
  });
  document.body.append(dialog);
  dialog.showModal();
  dialog.querySelector("input:checked").focus({preventScroll:true});
}

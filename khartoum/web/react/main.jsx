import {createRoot} from "react-dom/client";
import {flushSync} from "react-dom";
import {useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import mark from "../mark.svg?raw";
import wordmark from "../wordmark.svg?raw";

// All SVG strings here are bundled artwork from the project. Workbook names,
// cell text, saved queries and other user content are rendered as plain text.
function Icon({icon,name}) {
  return <span className="studio-icon" style={{display:"inline-flex"}} aria-hidden="true" dangerouslySetInnerHTML={{__html:icon(name)}}/>;
}
function subscribeTheme(update){
  window.addEventListener("kh-theme",update);
  return ()=>window.removeEventListener("kh-theme",update);
}
const paperTheme=()=>document.documentElement.dataset.theme==="paper";

function WorkspaceBar({active,sections,choose,icon,palette,appearanceDialog,toggleTheme,connections,attempt,terminal}){
  const paper=useSyncExternalStore(subscribeTheme,paperTheme);
  const theme=paper?"Use Blood theme":"Use Paper theme";
  return <>
    <button type="button" className="wordmark" title="Appearance" aria-label="Khartoum appearance"
      onClick={appearanceDialog} dangerouslySetInnerHTML={{__html:mark+wordmark}}/>
    <nav className="workspace-nav" aria-label="Workspace">
      {sections.map(([id,label,image],i)=>
        <button type="button" key={id} data-name={id} aria-label={label} aria-keyshortcuts={"Alt+"+(i+1)}
          title={label+"   Alt+"+(i+1)} aria-pressed={id===active} className={id===active?"on":""}
          onClick={()=>attempt(()=>choose(id))}>
          <Icon icon={icon} name={image}/>{label}
        </button>)}
    </nav>
    <div className="grow"/>
    <button className="command-open" aria-label="Command palette" title="Command palette"
      aria-keyshortcuts="F1 Control+Shift+P Meta+Shift+P" onClick={palette}>
      <Icon icon={icon} name="Search"/><span>Commands</span><kbd>F1</kbd>
    </button>
    <button className="theme-switch" data-react="" title={theme} aria-label={theme} onClick={()=>toggleTheme()}>
      <Icon icon={icon} name={paper?"Moon":"Sun"}/>
    </button>
    <button type="button" className="workspace-origin" aria-label="Connection details"
      title={terminal.title} onClick={connections}>
      <svg viewBox="0 0 31 20" fill="none" stroke="currentColor" strokeWidth="1.6" aria-hidden="true">
        <path d="M0 11h6l2-5 4 12 5-16 3 12 3-6 2 3h6"/>
      </svg>{terminal.textContent==="Offline"?"On device":terminal.textContent}
    </button>
    <h1 className="visually-hidden">Khartoum · {sections.find(([id])=>id===active)?.[1]}</h1>
  </>;
}

function SheetTab({sheet,i,index,icon,bindTab,choose}){
  const ref=useRef(null);
  useLayoutEffect(()=>{bindTab(ref.current,i)},[bindTab,i]);
  return <button ref={ref} data-sheet={i} title={sheet.name} aria-label={sheet.name}
    className={i===index?"on":""} aria-current={i===index?"true":undefined}
    style={{"--tab-color":sheet.tabColor}} onClick={event=>choose(i,event.currentTarget,event)}>
    {sheet.name}{i===index&&<Icon icon={icon} name="ChevronDown"/>}
  </button>;
}

function CommandPalette({dialog,items,commandChoices,icon}){
  const [query,setQuery]=useState("");
  const [active,setActive]=useState(0);
  const choices=commandChoices(items,query);
  const input=useRef(null);
  const selected=useRef(null);
  useLayoutEffect(()=>{
    dialog.showModal();
    input.current.focus();
  },[dialog]);
  useLayoutEffect(()=>{selected.current?.scrollIntoView({block:"nearest"})},[query,active]);
  function run(item){
    if(!item)return;
    dialog.close();
    item.run();
  }
  function keys(event){
    if(event.nativeEvent.isComposing)return;
    if(event.key==="Enter"){event.preventDefault();run(choices[active])}
    if(choices.length&&(event.key==="ArrowDown"||event.key==="ArrowUp")){
      event.preventDefault();
      setActive((active+choices.length+(event.key==="ArrowDown"?1:-1))%choices.length);
    }
  }
  return <>
    <div className="row command-search">
      <Icon icon={icon} name="Search"/>
      <input ref={input} value={query} role="combobox" aria-label="Find command" autoComplete="off"
        aria-autocomplete="list" aria-controls="commandList" aria-expanded="true" spellCheck={false}
        placeholder="Find a command, sheet or cell…" onKeyDown={keys}
        aria-activedescendant={choices.length?"command-"+active:undefined}
        onChange={event=>{setQuery(event.target.value);setActive(0)}}/>
      <button aria-label="Close palette" onClick={()=>dialog.close()}><Icon icon={icon} name="X"/></button>
    </div>
    <div id="commandList" className="command-list" role="listbox" aria-label="Commands">
      {choices.map((item,i)=>
        <div key={i} id={"command-"+i} role="option" aria-selected={i===active}
          ref={i===active?selected:null} className={"command-row"+(i===active?" chosen":"")}
          onMouseDown={e=>e.preventDefault()} onClick={()=>run(item)}>
          <Icon icon={icon} name={item.image}/><span>{item.label}</span><div className="grow"/>
          {item.note&&<small>{item.note}</small>}{item.key&&<kbd>{item.key}</kbd>}
        </div>)}
    </div>
    {!choices.length&&<p className="command-none" role="status">No matching command</p>}
    <div className="row command-help"><kbd>↑ ↓</kbd>Move<kbd>↵</kbd>Run<div className="grow"/><kbd>Esc</kbd>Close</div>
  </>;
}

// The engine reads focus targets and positions menus immediately after these
// calls. Only the small control surfaces are synchronized with the DOM here.
let tabsRoot;
window.khartoumUI={
  navigation(props){
    const top=document.createElement("div");
    top.className="workspace-bar";
    const root=createRoot(top);
    function show(active){
      top.dataset.section=active;
      flushSync(()=>root.render(<WorkspaceBar {...props} active={active}/>));
    }
    show(props.where);
    return {top,nav:top.querySelector("nav"),jump:top.querySelector(".command-open"),
      show,go:props.choose,dispose:()=>root.unmount()};
  },
  tabs(container,props){
    tabsRoot??=createRoot(container);
    flushSync(()=>tabsRoot.render(props.sheets.map((sheet,i)=>sheet.hidden?null:
      <SheetTab key={i} {...props} sheet={sheet} i={i}/>)));
  },
  commands(props){
    const dialog=document.createElement("dialog");
    dialog.className="command-picker";
    dialog.setAttribute("aria-label","Commands");
    document.body.append(dialog);
    const root=createRoot(dialog);
    dialog.onclose=()=>{root.unmount();dialog.remove()};
    dialog.onclick=e=>{if(e.target===dialog&&e.clientY<dialog.getBoundingClientRect().top)dialog.close()};
    flushSync(()=>root.render(<CommandPalette dialog={dialog} {...props}/>));
  }
};

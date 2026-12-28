"use strict";
// Excel's Solver persists one model per sheet in hidden, worksheet-scoped
// names. Keep them in the normal name graph so row edits and sheet renames
// update the references just as they do for an ordinary formula.
const solverRelations=[[1,'≤'],[2,'='],[3,'≥'],[4,'Integer'],[5,'Binary']];
const solverDirections=[[1,'Maximize'],[2,'Minimize'],[3,'Value of']];
const solverField=n=>n.scope===book.index&&n.hidden&&/^solver_/i.test(n.name);
const solverOwned=/^solver_(?:opt|adj|typ|val|eng|neg|khstarts|num|ver|rlx|(?:lhs|rel|rhs)\d+)$/i;
function solverNumber(raw){
  const value=String(raw).trim();
  if(!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?%?$/i.test(value))return null;
  const n=value.endsWith('%')?+value.slice(0,-1)/100:+value;
  return Number.isFinite(n)?n:null;
}
function solverParts(raw){
  // Quoted sheet names can contain commas. Bracketed column names can too.
  const text=String(raw).trim().replace(/^=/,'');
  let quoted=false,nesting=0,first=0;
  const parts=[];
  for(let i=0;i<text.length;i++){
    const ch=text[i];
    if(ch==="'"&&!nesting)quoted=!quoted;
    if(quoted)continue;
    if(ch==='[')nesting++;
    if(ch===']')nesting--;
    if(!nesting&&(ch===','||ch===';')){
      parts.push(text.slice(first,i).trim());first=i+1;
    }
  }
  parts.push(text.slice(first).trim());
  if(quoted||nesting||parts.some(s=>!s))throw Error('Choose cells or rectangular ranges, separated by commas.');
  return parts;
}
function solverLocal(formula){
  const text=String(formula??'').replace(/^=/,''),name=current().name;
  for(const prefix of [sheetPrefix(name),name+'!'])if(text.slice(0,prefix.length).toUpperCase()===prefix.toUpperCase())
    return text.slice(prefix.length).replaceAll('$','');
  return text;
}
function savedSolver(){
  const names=(book.names||[]).filter(solverField);
  if(!names.length)return null;
  const fields=Object.fromEntries(names.map(n=>[n.name.slice(7).toLowerCase(),n.formula]));
  if(!fields.opt||!fields.adj)return null;
  const n=Number(fields.num||0);
  if(!Number.isInteger(n)||n<0||n>1024)throw Error('This Solver model has an unsupported number of constraints.');
  const constraints=seq(n).map(j=>{
    const id=j+1,relation=+fields['rel'+id];
    if(!solverRelations.some(([key])=>key===relation))throw Error('Unsupported Excel Solver relation in constraint '+id+'.');
    return {left:solverLocal(fields['lhs'+id]),relation,right:relation>=4?'':solverLocal(fields['rhs'+id])};
  });
  return {objective:solverLocal(fields.opt),direction:+fields.typ||1,goal:fields.val||'0',
    changing:solverParts(fields.adj).map(solverLocal).join(', '),constraints,
    nonnegative:fields.neg!=='2',relax:fields.rlx==='1',method:fields.eng||'2',
    starts:fields.msl==='1'?(+fields.khstarts||5):1,forward:fields.drv==='1',
    iterations:+fields.itr>0&&+fields.itr<2147483647?Math.min(+fields.itr,500):200};
}
function solverArea(text,limit=1024){
  const {i,range}=sourceArea(text);
  safeArea(...range,limit);
  const [l,t,r,d]=range,qualified=quoteSheet(book.sheets[i].name)+'!',addresses=[];
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    const address=ref(x,y),id=i*tabStride+cellKey(y+1,x+1);
    const label=(i===book.index?'':qualified)+address;
    addresses.push({x,y,i,address,id,label});
  }
  const formula=qualified+absolute(l,t)+(l===r&&t===d?'':':'+absolute(r,d));
  return {addresses,formula,width:r-l+1,height:d-t+1};
}
function prepareSolver(options){
  const {direction,nonnegative,relax}=options,method=String(options.method??'2');
  if(!['1','2'].includes(method))throw Error('Choose a supported solving method.');
  if(!solverDirections.some(([k])=>k===direction))throw Error('Choose how to optimize the objective.');
  const goal=direction===3?solverNumber(options.goal):0;
  if(goal===null)throw Error('Enter a number or percentage as the target.');
  const output=solverArea(options.objective,1),objective=output.addresses[0];
  if(!model.getCellContent(objective.i,objective.y+1,objective.x+1).startsWith('='))
    throw Error('Choose a formula cell as the objective.');
  const inputs=[],columns=new Map(),parts=[];
  for(const text of solverParts(options.changing)){
    const {addresses,formula}=solverArea(text,200);
    parts.push(formula);
    for(const item of addresses){
      const {x,y,i,id,address}=item;
      if(i!==book.index)throw Error('All changing cells must be on the current sheet.');
      if(columns.has(id))throw Error('Changing ranges overlap at '+address+'.');
      if(inputs.length>=200)throw Error('Use at most 200 changing cells.');
      changingCell(address);requireWritable(current(),x,y);
      if(raw(x,y)!==''&&model.getCellType(i,y+1,x+1)!==1)throw Error('Use a number or an empty cell in '+address+'.');
      columns.set(id,inputs.length);
      inputs.push(item);
    }
  }
  const task={method,objective:objective.id,direction,goal,nonnegative,cells:inputs.map(c=>c.id),domains:inputs.map(()=>0),rules:[]};
  const fields={opt:output.formula,adj:parts.join(','),typ:direction,val:goal,neg:nonnegative?1:2,rlx:relax?1:2,ver:3,eng:method};
  if(method==='1'){
    const {starts=1,iterations=200,forward=false}=options;
    if(!Number.isInteger(starts)||starts<1||starts>16)throw Error('Choose between 1 and 16 starting points.');
    if(!Number.isInteger(iterations)||iterations<1||iterations>500)throw Error('Choose between 1 and 500 iterations per start.');
    if(inputs.length>64)throw Error('Use up to 64 changing cells in nonlinear models.');
    Object.assign(task,{starts,iterations,forward});
    Object.assign(fields,{drv:forward?1:2,itr:iterations,msl:starts>1?1:2,khstarts:starts});
  }
  const rows=[];
  let count=0;
  for(const constraint of options.constraints){
    const {left,relation,right}=constraint;
    if(!left.trim()&&(!right.trim()||relation>=4))continue;
    if(!left.trim()||(!right.trim()&&relation<4))throw Error('Complete both sides of constraint '+(count+1)+'.');
    if(!solverRelations.some(([key])=>key===relation))throw Error('Select a constraint type.');
    const source=solverArea(left);
    count++;
    if(count>1024)throw Error('Use up to 1,024 constraints.');
    fields['lhs'+count]=source.formula;
    fields['rel'+count]=relation;
    if(relation>=4){
      fields['rhs'+count]=relation===5?'"binary"':'"integer"';
      for(const {id,label} of source.addresses){
        const col=columns.get(id);
        if(col==null)throw Error(label+' must be a changing cell for integer or binary constraints.');
        if(!relax)task.domains[col]=Math.max(task.domains[col],relation-3);
      }
      continue;
    }
    const v=solverNumber(right),target=v===null?solverArea(right):null;
    if(target&&target.addresses.length>1&&(target.width!==source.width||target.height!==source.height))
      throw Error('Use one limit or a range with the same dimensions on both sides of constraint '+count+'.');
    fields['rhs'+count]=target?.formula??String(v);
    for(const [j,c] of source.addresses.entries()){
      if(rows.length>=1024)throw Error('Use at most 1,024 individual comparisons.');
      const other=target?.addresses[j]??target?.addresses[0];
      task.rules.push({left:c.id,relation,right:other?.id,number:v});
      rows.push({left:c,relation,right:other,number:v});
    }
  }
  if(method==='1'){
    if(task.domains.some(Boolean))throw Error('Use Simplex LP for integer or binary choices, or ignore integer constraints.');
    if(rows.length>512)throw Error('Use up to 512 comparisons in nonlinear models.');
  }
  fields.num=count;
  return {task,fields,inputs,rows,objective};
}
function setSolverNames(spec){
  const names=(book.names||[]).filter(n=>!solverField(n)||
    spec&&!solverOwned.test(n.name)&&!Object.hasOwn(spec.fields,n.name.slice(7).toLowerCase()));
  if(spec)for(const [key,v] of Object.entries(spec.fields)){
    const name='solver_'+key;
    if(names.some(n=>n.scope===book.index&&n.name.toLowerCase()===name))
      throw Error('Rename the existing worksheet name '+name+' before saving Solver settings.');
    names.push({name,formula:String(v),scope:book.index,hidden:true});
  }
  book.names=names;
}

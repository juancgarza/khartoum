// Small expression interpreter for the editable board. Its grammar and
// reference limits fit the sample frame. The app embeds the full engines.
function previewFormula(text,sheetIndex,read){
  const tokens=/\s*(?:(\d+(?:\.\d*)?(?:e[+-]?\d+)?|\.\d+(?:e[+-]?\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z_][A-Z0-9_.$]*)|(<>|<=|>=|.))/iy;
  const ops={"=":1,"<>":1,"<":1,">":1,"<=":1,">=":1,"&":2,"+":3,"-":3,"*":4,"/":4,"^":5};
  let token="",next=null;
  function advance(){
    const match=tokens.exec(text);
    token=match?.[0].trim().toUpperCase()||"";
    next=match;
  }
  function fail(code="#VALUE!"){throw Error(code)}
  function eat(t){if(t!==token)return false;advance();return true}
  function need(t){if(!eat(t))fail()}
  function finite(n){return Number.isFinite(n)?n:fail("#NUM!")}
  function scalar(v){return Array.isArray(v)?fail():v}
  function numeric(v){return Number.isFinite(+scalar(v))?+v:fail()}
  function reference(id){
    const m=/^\$?([A-Z])\$?([1-9]\d*)$/.exec(id);
    if(!m||+m[2]>100)fail("#REF!");
    return [m[1].charCodeAt(0)-65,+m[2]-1];
  }
  function field(index,first){
    const [x,y]=reference(first);
    if(index<0)fail("#REF!");
    if(!eat(":"))return ()=>read(index,x,y);
    const [c,r]=reference(token);advance();
    return ()=>{
      const out=[];
      for(let j=Math.min(y,r);j<=Math.max(y,r);j++)
        for(let k=Math.min(x,c);k<=Math.max(x,c);k++)out.push(read(index,k,j));
      return out;
    };
  }
  function call(name,args){
    const value=i=>args[i]?args[i]():fail();
    if(name==="IF")return scalar(value(0))?value(1):args.length>2?value(2):false;
    if(name==="IFERROR"){try{return value(0)}catch(e){if(e.message==="#CYCLE!")throw e;return value(1)}}
    const all=args.map(get=>get()).flat();
    const nums=all.filter(v=>typeof v==="number");
    const a=()=>numeric(all[0]),b=()=>numeric(all[1]);
    const total=()=>nums.reduce((s,v)=>s+v,0);
    switch(name){
      case "SUM":return finite(total());
      case "AVERAGE":return nums.length?finite(total()/nums.length):fail("#DIV/0!");
      case "COUNT":return nums.length;
      case "COUNTA":return all.filter(v=>v!=="").length;
      case "PRODUCT":return nums.length?finite(nums.reduce((s,v)=>s*v,1)):0;
      case "MIN":return nums.length?Math.min(...nums):0;
      case "MAX":return nums.length?Math.max(...nums):0;
      case "ABS":return Math.abs(a());
      case "INT":return Math.floor(a());
      case "SQRT":return finite(Math.sqrt(a()));
      case "POWER":return finite(a()**b());
      case "ROUND":{
        const n=a(),p=10**(all.length>1?Math.trunc(b()):0);
        return finite(Math.sign(n)*Math.round(Math.abs(n)*p)/p);
      }
      case "NOT":return !scalar(all[0]);
      case "AND":return all.every(Boolean);
      case "OR":return all.some(Boolean);
      case "LEN":return String(scalar(value(0))).length;
      default:fail("#NAME?");
    }
  }
  function atom(){
    if(!next)fail();
    if(eat("(")){const expr=expression(1);need(")");return expr}
    if(eat("-")){const expr=atom();return ()=>-numeric(expr())}
    if(eat("+")){const expr=atom();return ()=>numeric(expr())}
    const m=next,name=token;advance();
    if(m[1])return ()=>finite(+m[1]);
    if(m[2])return ()=>m[2].slice(1,-1).replaceAll('""','"');
    if(!m[3])fail();
    if(name==="TRUE"||name==="FALSE")return ()=>name==="TRUE";
    if(eat("(")){
      const args=[];
      if(token!==")")do {args.push(expression(1))}while(eat(","));
      need(")");return ()=>call(name,args);
    }
    if(eat("!")){
      const other=sheets.findIndex(s=>s.name.toUpperCase()===name);
      const id=token;advance();return field(other,id);
    }
    if(!/\d$/.test(name))fail("#NAME?");
    return field(sheetIndex,name);
  }
  function combine(op,a,b){
    if(op==="&")return String(scalar(a))+String(scalar(b));
    if(ops[op]===1){
      scalar(a);scalar(b);
      if(typeof a==="string")a=a.toUpperCase();
      if(typeof b==="string")b=b.toUpperCase();
      return {"=":a===b,"<>":a!==b,">":a>b,"<":a<b,">=":a>=b,"<=":a<=b}[op];
    }
    const x=numeric(a),y=numeric(b);
    if(op==="/"&&!y)fail("#DIV/0!");
    return finite(op==="+"?x+y:op==="-"?x-y:op==="*"?x*y:op==="/"?x/y:x**y);
  }
  function expression(level){
    let left=atom();
    while(eat("%")){const item=left;left=()=>numeric(item())/100}
    while(Object.hasOwn(ops,token)&&ops[token]>=level){
      const op=token,lhs=left;advance();
      const rhs=expression(ops[op]+1);
      left=()=>combine(op,lhs(),rhs());
    }
    return left;
  }
  text=text.trim();
  advance();
  const result=expression(1);
  if(next)fail();
  return scalar(result());
}

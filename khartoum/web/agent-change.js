'use strict';
// Match two calculations by sheet name and cell address. A different tab
// order is fine. Treat a single formula change as a separate
// opt-in. Keep sources, typed values and workbook objects inside this module.
const changeScopeError='The whole calculation must use visible cells in the granted sheets. Check hidden rows, filters and protected or suppressed values.';
const changeGraphError='Choose a traceable, nonvolatile calculation without external data, calculated names or indirect references.';
const changeSizeError='Choose a smaller calculation with at most 4,096 cells, 16,384 references and 24 levels.';
function changeCell(scope,point,unsupported=changeGraphError,arrayMember=false){
  const {i,x,y}=point;
  agentRequire(scope.visible(i,x,y),changeScopeError);
  const source=model.getCellContent(i,y+1,x+1),cell=model.getCell(i,y+1,x+1);
  agentRequire((arrayMember||model.getCellArrayStructure(i,y+1,x+1)==='SingleCell')&&!cell?.rich,unsupported);
  const raw=transformCell(book,model,i,x,y);
  agentRequire(changeValueVisible(i,x,y,cell),changeScopeError);
  // Query dates use a shared epoch. Retain the original serial separately
  // for exact worksheet comparisons, especially fractions near 1904-01-01.
  return {source,formula:source.startsWith('='),raw,serial:cell?.type===1?cell.text:null};
}
function changeValueVisible(i,x,y,cell){
  if(cell?.type===1||cell?.type===4||cell?.type===2){
    const s=book.sheets[i];
    const st=withAgentWorkbook({...book,index:i},model,()=>{
      const style=sheetCellStyle(s,x,y);
      // A text color or border cannot suppress the value. Re-evaluating
      // those rules per input can repeat a workbook probe thousands of
      // times. If a mask is possible, evaluate the complete priority chain
      // (including Stop If True) for this cell.
      if(!s.rules?.some(entry=>(entry.rule.format?.numFmt||entry.rule.show_value===false)&&
        conditionalContains(entry,x,y)))return style;
      prepareRuleWindow(model,i,[x],[y]);
      return conditionalStyle(x,y,style);
    });
    return !st.hideValue&&(cell.type!==2||formattedLabel('\u2713',st).includes('\u2713'))&&(cell.type!==1||!(s.hideZeros&&+cell.text===0)&&
      (!st.numFmt||!!renderedValue(cell.text,+cell.text,st).trim()));
  }
  return true;
}
// Resolve the owner of every spill or fixed-array child in this calculation.
// Visiting a single child authorizes the complete output rectangle first,
// even if the other children are absent from the final path. Cache each
// rectangle once for this pass. Never reuse authorization across trials.
const changeArrayError='Use arrays or spills with the same dimensions and anchor cells in both workbooks and all trials.';
function changeReader(scope,bounds=null){
  const checked=new Map(),arrays=[];
  const unsupported=bounds?'Choose ordinary cells or complete visible arrays and spills outside data types.':changeGraphError;
  function read(point){
    const {i,x,y}=point,id=auditId(i,x,y);
    if(checked.has(id))return checked.get(id);
    const shape=model.getCellArrayStructure(i,y+1,x+1);
    if(shape==='SingleCell'){
      agentRequire(checked.size<4096,changeSizeError);
      const cell=changeCell(scope,point,unsupported);
      checked.set(id,cell);
      return cell;
    }
    const owner=shape.ArrayChild||shape.DynamicChild;
    const left=owner?owner[1]-1:x,top=owner?owner[0]-1:y;
    agentRequire(scope.visible(i,left,top),changeScopeError);
    const root=model.getCellArrayStructure(i,top+1,left+1);
    const fixed=!!root.ArrayAnchor,extent=root.ArrayAnchor||root.DynamicAnchor;
    agentRequire(extent,changeArrayError);
    const [width,height]=extent,right=left+width-1,bottom=top+height-1;
    agentRequire(width>0&&height>0&&right<maxCols&&bottom<maxRows&&x>=left&&x<=right&&y>=top&&y<=bottom,changeArrayError);
    if(bounds){
      const [l,t,r,d]=bounds;
      agentRequire(left>=l&&top>=t&&right<=r&&bottom<=d,'Select the complete array or spill, including its first cell.');
      arrays.push({offset:(top-t)*(r-l+1)+left-l,width,height,fixed});
    }
    const origin=auditId(i,left,top);
    agentRequire(width*height+checked.size<=4096,changeSizeError);
    agentRequire(scope.visibleRange(origin,auditId(i,right,bottom)),changeScopeError);
    // Exclude the tab index. Worksheets can be reordered between versions.
    const signature=width*height>1?[left,top,width,height].join('/'):undefined;
    for(let row=top;row<=bottom;row++)for(let col=left;col<=right;col++){
      const slot=auditId(i,col,row);
      agentRequire(!checked.has(slot),changeArrayError);
      const value=changeCell(scope,{i,x:col,y:row},unsupported,true);
      if(slot===origin){
        agentRequire(value.formula,changeArrayError);
        value.mode=fixed?'fixed':'spill';
      }else{
        const child=model.getCellArrayStructure(i,row+1,col+1);
        const start=fixed?child.ArrayChild:child.DynamicChild;
        agentRequire(start?.[0]===top+1&&start[1]===left+1&&!value.source,changeArrayError);
        value.origin=origin;
        value.formula=true;
      }
      value.signature=signature;
      checked.set(slot,value);
    }
    return checked.get(id);
  }
  return {read,arrays};
}
// An A1# reference covers the whole output even in an inactive branch.
// Resolve it before checking the reads. A function call, name, child or
// computed address followed by # is outside this contract.
function changeSpillReads(scope,point,{formula,reads}){
  const chars=Array.from(formula.slice(1));
  for(const {token,end} of tokensOf(formula)){
    const ref=token.Reference;
    if(!ref)continue;
    let next=end;
    while(next<chars.length&&/\s/.test(chars[next]))next++;
    if(chars[next]!=='#')continue;
    const i=ref.sheet?scope.sheetId(ref.sheet):point.i,x=ref.column-1,y=ref.row-1;
    if(!scope.visible(i,x,y))return false;
    const shape=model.getCellArrayStructure(i,y+1,x+1);
    const size=shape.DynamicAnchor||shape.ArrayAnchor;
    if(!size||shape.ArrayAnchor&&size[0]*size[1]===1)return false;
    reads.push([auditId(i,x,y),auditId(i,x+size[0]-1,y+size[1]-1)]);
    chars[next]=' ';
  }
  // Ignore literal # characters in text, sheet names and table selectors.
  const remaining=maskedTables(chars.join('')).replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g,'');
  return !remaining.includes('#');
}
function changeEdges(scope,point,formula,index,bindings){
  const {i,x,y,id}=point,pairs=index.get(id)||[],reads=[];
  agentRequire(pairs.length<=32768,changeSizeError);
  for(let j=0;j<pairs.length;j+=2)reads.push([pairs[j],pairs[j+1]]);
  const state={formula,reads,steps:[],events:[]};
  agentRequire(explanationAllowed(scope,point,state,changeSpillReads,bindings.named),changeGraphError);
  bindings.tables(point,formula);
  for(const {token} of tokensOf(formula)){
    agentRequire(!token.call||!/^(RAND|RANDARRAY|RANDBETWEEN|TODAY|NOW|SHEET|SHEETS)$/i.test(token.Ident),changeGraphError);
  }
  // Include dormant branches too. In a mixed scenario IF may read an
  // address that neither of the two saved versions needed to evaluate.
  for(const {i:tab,range:[l,t,r,d]} of directReferences(formula,i,x,y)){
    agentRequire(l>=0&&t>=0&&r<maxCols&&d<maxRows,changeGraphError);
    reads.push([auditId(tab,l,t),auditId(tab,r,d)]);
  }
  return reads;
}
// A whole column covers a million rows but may contain just two numbers.
// Authorize the entire rectangle first. For a large reference, follow the
// union of filled positions on both sides, including cells added or cleared.
// Source positions are one-based in the column index.
function changeRegion(scope,first,last,peer,visit){
  agentRequire(scope.visibleRange(first,last),changeScopeError);
  const width=last%maxCols-first%maxCols+1,height=Math.floor(last/maxCols)-Math.floor(first/maxCols)+1;
  agentRequire(width>0&&height>0,changeGraphError);
  if(width*height<=4096){
    for(let row=0;row<height;row++)for(let col=0;col<width;col++)visit(first+row*maxCols+col);
    return;
  }
  const {i,x,y}=auditPoint(first),columns=[model.results[i].columns];
  if(peer){
    const title=book.sheets[i].name.toLowerCase();
    const tab=peer.workbook.sheets.findIndex(s=>s.name.toLowerCase()===title);
    agentRequire(tab>=0,changeGraphError);
    columns.push(peer.calc.results[tab].columns);
  }
  for(const index of columns)for(const [col,rows] of index){
    if(col<=x||col>x+width)continue;
    for(let n=lowerBound(rows,y+1);n<rows.length&&rows[n]<=y+height;n++)
      visit(auditId(i,col-1,rows[n]-1));
  }
}
// A comparison can evaluate a wider set of workbook-supplied formulas than
// a repair can write. Validate every token in BOTH sheet contexts. Qualified
// addresses must resolve inside that version and the approved scope.
// Strings can hold criteria (including escaped quotes), never references.
const changeFunctions=new Set(('SUMIF SUMIFS AVERAGEIF AVERAGEIFS MAXIFS MINIFS COUNTIF COUNTIFS COUNTBLANK '+
  'SUMPRODUCT IFNA ISNA ISNUMBER ISTEXT ISBLANK ISERROR ISERR SEARCH FIND MATCH XMATCH LOOKUP VLOOKUP HLOOKUP '+
  'XLOOKUP INDEX CEILING FLOOR DATE YEAR MONTH DAY DAYS YEARFRAC EOMONTH EDATE DAYS360 '+
  'TIME HOUR MINUTE SECOND WEEKDAY WEEKNUM ISOWEEKNUM WORKDAY WORKDAY.INTL NETWORKDAYS NETWORKDAYS.INTL '+
  'ROW ROWS COLUMN COLUMNS ISODD ISEVEN TRANSPOSE SEQUENCE UNIQUE SORT SORTBY FILTER TAKE DROP CHOOSECOLS CHOOSEROWS '+
  'SMALL LARGE MEDIAN AGGREGATE SUBTOTAL TRIM SUBSTITUTE REPLACE CLEAN LEFT RIGHT MID LEN VALUE NUMBERVALUE TEXT LOWER UPPER').split(' '));
function changeFormulaReferences(scope,point,formula,bindings){
  const {i,x,y}=point;
  if(formula.length>1024||!formula.startsWith('='))return null;
  // Validate the selectors separately. The expression lexer sees the
  // same spaces in place of each selector as the reference tokenizer.
  const tableRefs=bindings.tables(point,formula),seen=new Set();
  const chars=Array.from(maskedTables(formula).slice(1)),allowed=/\s+|"(?:[^"\r\n]|""){0,255}"|(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?|[,;{}+*/%^=<>()&-]/iy;
  function validGap(start,end){
    const gap=chars.slice(start,end).join('');
    allowed.lastIndex=0;
    while(allowed.lastIndex<gap.length)if(!allowed.exec(gap))return false;
    return true;
  }
  let last=0,refs=tableRefs,dimensions=0;
  for(const {token,start,end,raw} of tokensOf(formula)){
    if(!validGap(last,start)||raw!==chars.slice(start,end).join(''))return null;
    last=end;
    const ref=token.Reference||token.Range;
    if(ref){
      if(ref.sheet&&(/[:\[\]]/.test(ref.sheet)||
        !scope.tabs().some(tab=>book.sheets[tab].name.toLowerCase()===ref.sheet.toLowerCase())))return null;
      // ROWS($C$4:C80) in C80 is a common fill pattern. Accept an
      // overlap only when this entire literal is the sole argument of
      // a position or dimension call. All other self references still
      // fail, including a second use of the very same address.
      const first=ref.left||ref,second=ref.right||ref;
      if((!ref.sheet||ref.sheet.toLowerCase()===book.sheets[i].name.toLowerCase())&&
        Math.min(first.column,second.column)<=x+1&&Math.max(first.column,second.column)>=x+1&&
        Math.min(first.row,second.row)<=y+1&&Math.max(first.row,second.row)>=y+1&&
        /\b(?:ROWS?|COLUMNS?)\s*\(\s*$/i.test(chars.slice(0,start).join(''))&&
        /^\s*\)/.test(chars.slice(end).join('')))dimensions++;
      refs++;
    }else{
      const name=token.Ident?.toUpperCase();
      if(!name||token.local)return null;
      const named=bindings.named(point,token);
      if(named){
        if(!seen.has(named))refs++;
        seen.add(named);
        continue;
      }
      if(token.sheet||lookupDefinition(name,i))return null;
      if(token.call){
        if(!bloodFunctions.has(name)||!(repairFunctions.has(name)||changeFunctions.has(name)))return null;
        // Extraction is for worksheet text. A string constant can still be
        // a criterion, a search term or a substitution argument.
        if(/^(?:LEFT|RIGHT|MID|LEN|TRIM|CLEAN|LOWER|UPPER|VALUE|NUMBERVALUE|SUBSTITUTE|REPLACE)$/.test(name)&&
          /^\s*\(\s*"/.test(chars.slice(end).join('')))return null;
      }else if(name!=='TRUE'&&name!=='FALSE')return null;
    }
  }
  if(!validGap(last,chars.length)||!refs&&!/^=[\d.()+*/^%eE\s-]+$/.test(formula))return null;
  const addresses=directReferences(formula,i,x,y);
  if(addresses.length!==refs||addresses.filter(a=>a.i===i&&inRect(x,y,a.range)).length!==dimensions)return null;
  return addresses;
}
function changeGraph(grant,address,peer,alternative=null,index=model.observedReads||model.dependencies?.reads){
  const scope=agentScope(grant),start=scope.point(address),{read}=changeReader(scope);
  agentRequire(index,changeGraphError);
  const bindings=changeBindings(scope);
  const nodes=new Map(),queue=[{point:start,path:[start.address]}],seen=new Set([start.id]);
  let count=0,formulas=0;
  for(const {point,path} of queue){
    const node=read(point),name=point.address.toLowerCase();
    if(node.formula&&node.origin==null)node.marker=model.arrayTargets[point.i].get(point.id%tabStride);
    nodes.set(name,{...node,point,path});
    if(!node.formula&&name!==alternative?.key)continue;
    if(node.formula&&node.origin==null)formulas++;
    const children=new Set(),regions=new Set();
    const edges=!node.formula?[]:node.origin==null?changeEdges(scope,point,node.source,index,bindings):[[node.origin,node.origin]];
    // A revised formula can extend or shorten a range. Authorize its
    // complete set of literal references before the first substitution.
    if(name===alternative?.key){
      const {i,x,y}=point;
      // A literal contributes no edges. Both versions must still authorize
      // the entire union, including dormant branches and newly reached cells.
      if(node.formula!==alternative.formula){
        agentRequire(!node.mode&&!node.marker&&node.origin==null,
          'Compare a literal with an ordinary scalar formula outside arrays.');
        agentScalarSlot(scope,point.address,node.formula);
        if(!node.formula)changeLiteral(node);
      }
      const extra=alternative.formula?changeFormulaReferences(scope,point,alternative.source,bindings):[];
      agentRequire(extra&&(!node.formula||changeFormulaReferences(scope,point,node.source,bindings))&&
        !tableAt(x,y,book.sheets[i])&&editableCell(book.sheets[i],x,y),
        'Both formulas must use supported arithmetic, criteria or lookups with visible worksheet references outside tables.');
      for(const {i:tab,range:[l,t,r,d]} of extra){
        edges.push([auditId(tab,l,t),auditId(tab,r,d)]);
      }
    }
    for(const [first,last] of edges){
      const region=first+'/'+last;
      if(regions.has(region))continue;
      regions.add(region);
      changeRegion(scope,first,last,peer,id=>{
        if(children.has(id))return;
        children.add(id);
        agentRequire(++count<=16384,changeSizeError);
        if(seen.has(id))return;
        seen.add(id);
        agentRequire(seen.size<=4096&&path.length<=24,changeSizeError);
        const {i,x,y}=auditPoint(id),child=scope.at(i,x,y);
        queue.push({point:child,path:[child.address,...path]});
      });
    }
    Object.assign(nodes.get(name),{children,regions});
  }
  const target=nodes.get(start.address.toLowerCase());
  return {nodes,target,formulas,bindings:bindings.keys};
}
// The query representation may add 1,462 days. Never feed that adjusted
// serial to the calculation, the proposal, or the exact receipt check.
function changeResult(cell,kind){
  agentRequire(cell?.formula&&cell.raw[0]===kind&&cell.serial!=null&&Number.isFinite(+cell.serial),
    'The formula must return a visible number of the same kind in every combination.');
  if(kind==='d')agentRequire(+cell.serial>=0&&+cell.serial<2958466-excelOffset(),
    'Use a valid Excel date in every combination.');
  return 'n'+cell.serial;
}
function changeValue(raw){
  agentRequire(raw==='b0'||raw==='b1'||raw[0]==='n'&&Number.isFinite(+raw.slice(1)),
    'Choose a visible numeric formula and finite inputs.');
  return raw[0]==='n'?+raw.slice(1):raw==='b1';
}
// Text and calendar inputs can affect a numeric total. A private trial
// uses the exact literal already stored in the chosen source. No client
// supplies replacement text or sees it in a reply, proposal or export.
function changeLiteral(cell){
  const {raw,source}=cell;
  if(!raw&&!source)return {type:'blank',value:null};
  const kind=raw[0];
  if(kind==='n'||kind==='b')return {type:kind==='n'?'number':'logical',value:changeValue(raw)};
  const type=({s:'text',d:'date',t:'time'})[kind];
  agentRequire(type&&source.length<=32767&&!inputText(source).startsWith('='),
    'Use literal inputs without error values.');
  return {type,value:null};
}
function changeDefinition(item){
  return item.earlierType==='formula'||item.currentType==='formula';
}
function changeLiteralLabel(item,latest){
  const type=latest?item.currentType:item.earlierType;
  if(type==='blank')return 'Blank';
  if(type!=='formula'&&changeDefinition(item))return 'Typed '+type;
  if(type==='number'||type==='logical')return String(latest?item.current:item.earlier);
  const mode=latest?item.currentMode:item.earlierMode;
  if(mode)return {fixed:'Fixed array',spill:'Dynamic spill',implicit:'Implicit intersection',regular:'Regular formula'}[mode];
  return (latest?'Current ':'Earlier ')+type;
}
// Opt in to ONE model change as a separate factor. Both formulas have
// to come from the operator's two files. Never take an expression from
// the calling agent. Only report an effect after checking both formulas
// and all of their referenced cells in both workbook contexts.
function changedExpression(grant,address,earlier,current,includeFormula,includeReplacement){
  let key=null;
  for(const [name,cell] of current.graph.nodes){
    const previous=earlier.graph.nodes.get(name);
    if(!previous)continue;
    agentRequire(previous.signature===cell.signature,changeArrayError);
    if(previous.formula!==cell.formula){
      agentRequire(includeReplacement,'A formula was added or replaced by an input. Enable the option to test one replacement.');
    }else{
      if(!cell.formula||cell.source===previous.source&&cell.mode===previous.mode)continue;
      // A spill can turn into a scalar just because its inputs changed.
      // Only a real change of source or entry mode is a formula revision.
      if(cell.source===previous.source)agentRequire(String(cell.marker)!==String(previous.marker),changeArrayError);
      agentRequire(includeFormula,'A formula changed. Enable the option to test one revised formula.');
    }
    agentRequire(!key,'More than one formula changed. Compare a smaller calculation.');
    key=name;
  }
  if(key)for(const [ver,peer] of [[earlier,current],[current,earlier]]){
    const {source,formula}=peer.graph.nodes.get(key);
    ver.graph=withAgentWorkbook(ver.workbook,ver.observed,()=>changeGraph(grant,address,peer,{key,source,formula}));
  }
  for(const ver of [earlier,current])delete ver.observed;
  return key;
}
function changeInputs(grant,earlier,current,expression){
  const left=earlier.graph.nodes,right=current.graph.nodes,inputs=[];
  const layout='The formula references changed. Compare versions with the same sheet names and cell layout.';
  const altered='The revised formula path includes additional formula changes.';
  // Do not quote a formula or reveal where the other version stores it.
  for(const [name,cell] of right){
    const previous=left.get(name);
    if(!previous)continue;
    agentRequire(previous.signature===cell.signature,changeArrayError);
    agentRequire(name===expression||previous.formula===cell.formula&&(!cell.formula||
      previous.source===cell.source&&previous.mode===cell.mode),altered);
  }
  agentRequire(sameChangeBindings(earlier.graph.bindings,current.graph.bindings)&&
    left.size===right.size&&[...left.keys()].every(key=>right.has(key)),layout);
  for(const [key,after] of right){
    const before=left.get(key);
    if(key===expression){
      const type=cell=>cell.formula?'formula':changeLiteral(cell).type;
      inputs.push({key,before,after,earlierType:type(before),currentType:type(after),earlier:null,current:null});
      continue;
    }
    if(after.formula||after.raw===before.raw)continue;
    const a=changeLiteral(before),b=changeLiteral(after);
    agentRequire(a.type===b.type||a.type==='blank'||b.type==='blank','Keep each input the same type in both versions.');
    if(a.value!==null&&a.value===b.value)continue;
    inputs.push({key,before,after,earlierType:a.type,currentType:b.type,earlier:a.value,current:b.value});
  }
  agentRequire(inputs.length<=5,'More than five inputs changed. Choose a smaller subtotal.');
  for(const ver of [earlier,current])withRevision(ver,()=>{
    const scope=agentScope(grant);
    for(const input of inputs){
      if(input.key===expression)continue;
      const addr=input.after.point.address;
      if(input.earlier==null||input.current==null)agentLiteralSlot(scope,addr);
      else agentInput(scope,addr,ver===earlier?input.current:input.earlier);
    }
  });
  return inputs;
}

// Reuse the checked formula paths, never the results. A new read outside
// that closure, a hidden value or a filtered row invalidates the comparison.
function changeOutcome(grant,graph,chosen){
  const scope=agentScope(grant),index=model.observedReads,{read}=changeReader(scope);
  agentRequire(index,changeGraphError);
  let result;
  for(const [key,node] of graph.nodes){
    const {point,children}=node,cell=read(point);
    const expected=chosen.get(key)||node;
    agentRequire(cell.signature===node.signature&&cell.origin===node.origin&&cell.mode===expected.mode,changeArrayError);
    agentRequire(cell.formula===expected.formula,changeGraphError);
    if(!expected.formula){
      agentRequire(cell.raw===expected.raw,'An input changed type or precision during the comparison.');
      continue;
    }
    agentRequire(cell.source===expected.source,changeGraphError);
    const pairs=index.get(point.id)||[];
    agentRequire(pairs.length<=32768,changeSizeError);
    const checked=new Set();
    const newPath='A formula followed a new path. Review its references before comparing versions.';
    for(let j=0;j<pairs.length;j+=2){
      const first=pairs[j],last=pairs[j+1],region=first+'/'+last;
      if(checked.has(region))continue;
      checked.add(region);
      // A different direct read is allowed when it falls inside a known
      // reference. A new large area cannot be proved from the members alone.
      if((last%maxCols-first%maxCols+1)*(Math.floor(last/maxCols)-Math.floor(first/maxCols)+1)>4096)
        agentRequire(node.regions.has(region),newPath);
      changeRegion(scope,first,last,null,id=>agentRequire(children.has(id),newPath));
    }
    if(node===graph.target)result=changeResult(cell,node.raw[0]);
  }
  agentRequire(result,changeGraphError);
  return result;
}
// Compare just the authorized result to the cache present when the file
// was opened. Never use a cache to calculate an endpoint or reveal its
// original contents. A user edit after import can also cause a difference.
// Only compare an additional output with its own saved scalar. Matching
// values alone are insufficient if a spill moved or changed its size.
function changeSavedIndex(i,[l,t,r,d]){
  const report=importChecks.get(book),audit=incomingResults.get(book);
  const tab=report?book.sheets[i].name:i,slots=new Map();
  function visit(list,output){
    for(const record of list||[]){
      if(record[0]!==tab)continue;
      const key=record[1],x=key%maxCols,y=Math.floor(key/maxCols);
      if(x<l||x>r||y<t||y>d)continue;
      const shape=model.getCellArrayStructure(i,y+1,x+1);
      if(output){
        const owner=record[4],p=owner.fixed?shape.ArrayChild:shape.DynamicChild;
        if(!p||p[0]!==owner.y+1||p[1]!==owner.x+1)continue;
        const root=model.getCellArrayStructure(i,p[0],p[1]);
        const extent=owner.fixed?root.ArrayAnchor:root.DynamicAnchor;
        if(!extent||extent[0]!==owner.r-owner.x+1||extent[1]!==owner.d-owner.y+1)continue;
      }else if(shape.ArrayChild||shape.DynamicChild)continue;
      // Duplicate coordinates cannot serve as an unambiguous receipt.
      slots.set(key,slots.has(key)?null:record);
    }
  }
  visit(importBaselines.get(report)||audit?.anchors,false);
  visit(importArrayBaselines.get(report)||audit?.outputs,true);
  return slots;
}
function changeSavedResult({i,x,y}){
  const record=changeSavedIndex(i,[x,y,x,y]).get(y*maxCols+x);
  return changeSavedStatus(record,model.getCell(i,y+1,x+1));
}
function changeSavedStatus(record,cell){
  if(!record)return 'unavailable';
  if(record[2]===cell?.type&&(record[2]===1?Number(record[3])===Number(cell.text):record[3]===cell.text))return 'matched';
  // A scale-dependent tolerance can hide a cent on a large amount.
  // Reserve a strict match for exactly the same parsed number.
  return sameExcelResult(record[2],record[3],cell)?'close':'different';
}
function* changeSteps(grant,{address,includeFormula=false,includeCalendar=false,includeReplacement=false,requireSaved=false},reference){
  agentRequire(grant.formulas===true,'Allow formula access before explaining a change.');
  agentRequire(reference,'Choose an earlier workbook before explaining a change.');
  const earlier={...reference,side:'earlier'},current={workbook:book,calc:model,side:'current'};
  const versions=[earlier,current],now=model.lastCalculation;
  agentRequire(!!earlier.calc.precisionAsDisplayed===!!current.calc.precisionAsDisplayed,
    'Use the same calculation precision in both workbooks.');
  const disagreement='The two files give different answers for identical inputs. Check settings, dates and references.';
  let size=0;
  for(const ver of versions){
    const original=withRevision(ver,()=>{
      agentRequire(!model.pendingCalculation?.size,'Recalculate both workbooks before explaining a change.');
      agentRequire(!model.iteration&&model.lastCalculation===now,changeGraphError);
      const scope=agentScope(grant),point=scope.point(address);
      const cell=changeReader(scope).read(point);
      const kind=cell.raw[0];
      agentRequire(cell.formula&&(kind==='n'||includeCalendar&&(kind==='d'||kind==='t')),
        'Select the same visible numeric formula in both workbooks. For dates and times, enable calendar results.');
      ver.kind=kind;
      if(ver===current){
        agentRequire(kind===earlier.kind,'The result must have the same type in both workbooks.');
        agentRequire(kind==='n'||!!earlier.workbook.date1904===!!book.date1904,
          'Use the same Excel date system in both workbooks for calendar results.');
      }
      ver.signature=cell.signature;ver.mode=cell.mode;
      ver.saved=changeSavedResult(point);
      if(requireSaved)agentRequire(ver.saved==='matched',
        'Both files must have a saved result exactly matching the fresh calculation. Recalculate and save them, then reopen both originals.');
      return changeResult(cell,kind);
    });
    ver.original=original;
    size+=ver.calc.inputs.reduce((n,map)=>n+map.size,0);
    agentRequire(size<=500000,'Use a smaller pair of workbooks for a full comparison.');
  }
  // For a large file, check literal references before paying for two
  // full tracing passes. This inspection may only reject. Every accepted
  // comparison still gets a fresh evaluation and the complete read graph.
  if(size>4096)for(const ver of versions)withRevision(ver,()=>{
    changeGraph(grant,address,ver===earlier?current:earlier,null,new Map());
  });
  for(const ver of versions){
    // A compiled numeric plan may have no retained graph. Run the ordinary
    // Blood evaluator with read tracking, even for those workbooks.
    const trial=trialModel([],ver.calc);
    trial.captureReads=true;
    const calc=yield {copy:ver.workbook,trial,now,operation:'Explain a change',phase:'Tracing the '+ver.side+' formula…'};
    if(includeFormula||includeReplacement)ver.observed=calc;
    ver.graph=withAgentWorkbook(ver.workbook,calc,()=>changeGraph(grant,address,ver===earlier?current:earlier));
    agentRequire(ver.graph.target.signature===ver.signature&&ver.graph.target.mode===ver.mode,changeArrayError);
    agentRequire(withAgentWorkbook(ver.workbook,calc,()=>changeResult(ver.graph.target,ver.kind))===ver.original,'Recalculation changed the result. Refresh both versions before comparing.');
  }
  const expression=changedExpression(grant,address,earlier,current,includeFormula,includeReplacement);
  const inputs=changeInputs(grant,earlier,current,expression);
  const n=inputs.length,total=1<<n;
  agentRequire(size*total<=4000000,'Choose smaller workbooks or a subtotal with fewer changes.');
  const paired={inputs:n,earlier:[],current:[]};
  for(let mask=0;mask<total;mask++){
    const chosen=new Map(inputs.map((p,j)=>[p.key,mask&(1<<j)?p.after:p.before]));
    for(const ver of versions){
      // The two original calculations above are also the endpoint trials.
      if(mask===(ver===earlier?0:total-1)){
        paired[ver.side].push(ver.original);
        continue;
      }
      const nodes=ver.graph.nodes,edits=inputs.map(input=>nodes.get(input.key).point);
      const trial=trialModel(edits.map(p=>p.i),ver.calc);
      trial.captureReads=true;
      for(const [j,{i,x,y}] of edits.entries()){
        const key=inputs[j].key,value=chosen.get(key);
        // Excel's CSE and implicit-intersection markers belong to the
        // expression, even when both files contain the same formula text.
        // Never mutate the original target maps shared by trialModel.
        if(key===expression){
          trial.arrayTargets=trial.arrayTargets.slice();
          const map=trial.arrayTargets[i]=new Map(trial.arrayTargets[i]),slot=cellKey(y+1,x+1);
          if(value.marker)map.set(slot,value.marker.slice());else map.delete(slot);
        }
        trial.setUserInput(i,y+1,x+1,value.source);
      }
      const phase='Testing combination '+(mask+1)+' of '+total+' · '+ver.side+' file';
      const calc=yield {copy:ver.workbook,trial,now,phase,operation:'Explain a change'};
      paired[ver.side].push(withAgentWorkbook(ver.workbook,calc,()=>changeOutcome(grant,ver.graph,chosen)));
    }
    agentRequire(+paired.earlier[mask].slice(1)===+paired.current[mask].slice(1),disagreement);
  }
  let review={orders:1,difference:'0',residual:'0',effects:[]};
  if(n)try{review=agentTableCalculate(engine.explain_change,paired)}
  catch{throw new WorkbookToolError('The contributions could not be reconciled at worksheet precision. Check the input magnitudes.')}
  const trials=paired.current.map((raw,mask)=>({mask,earlierResult:changeValue(paired.earlier[mask]),result:changeValue(raw)}));
  const items=inputs.map((input,j)=>{
    const {point,path}=input.after,{effect,low,high,alone,reverted}=review.effects[j];
    const mode=node=>node.mode||(node.marker?'implicit':'regular');
    const modes=input.key===expression&&input.before.mode!==input.after.mode?
      {earlierMode:mode(input.before),currentMode:mode(input.after)}:{};
    return {address:point.address,path,earlierType:input.earlierType,currentType:input.currentType,...modes,
      earlier:input.earlier,current:input.current,
      effect:+effect,low:+low,high:+high,alone:+alone,reverted:+reverted};
  });
  const literals=items.filter(item=>!changeDefinition(item));
  const replacement=expression&&earlier.graph.nodes.get(expression).formula!==current.graph.nodes.get(expression).formula;
  const canRestore=!!literals.length&&literals.every(item=>item.earlier!=null&&item.current!=null)&&
    model.calculationMode==='auto'&&!groupedSheets().length;
  const calendar=current.kind==='n'?{}:{
    resultType:current.kind==='d'?'date':'time',dateSystem:book.date1904?'1904':'1900',unit:'days'
  };
  return {address:current.graph.target.point.address,...calendar,verified:true,basis:'recalculated',savedResults:{earlier:earlier.saved,current:current.saved},
    canRestore,inputs:n,formulas:current.graph.formulas,
    ...(expression?{revisedFormula:current.graph.nodes.get(expression).point.address}:{}),
    ...(replacement?{replacement:current.graph.nodes.get(expression).formula?'added':'removed'}:{}),
    cells:current.graph.nodes.size,combinations:total,orders:review.orders,calculations:total*2,
    earlier:trials[0].result,current:trials.at(-1).result,difference:+review.difference,
    residual:+review.residual,items,trials};
}
function changeReply(report,{includeValues=false}){
  if(includeValues)return report;
  const {earlier,current,difference,residual,items,trials,canRestore,...publicInfo}=report;
  return {...publicInfo,items:items.map(({address,path})=>({address,path}))};
}
function agentExplainChange(grant,args,reference){
  const result=finishWorkbookSteps(changeSteps(grant,args,reference),agentCalculateStep);
  return changeReply(result,args);
}

"use strict";
function modelPanel(){
  const tables=book.sheets.flatMap(s=>s.tables||[]);
  if(!tables.length){
    const p=panel('Data model','Create table',()=>{tablePanel()});
    p.content.append(element('p','','Start with a table of transactions. Select the rows and headings you want to analyze, then turn that range into a table. You can connect lookup tables and define measures here afterward.'));
    p.open(p.ok);return;
  }
  const options=tables.map(t=>[t.name,t.name+'  ·  '+book.sheets[tableByName(t.name).i].name]);
  const source=selectInput('Transaction table',options,book.dataModel?.table||tableAt()?.name||tables[0].name);
  const fact=()=>tableByName(source.value).table;
  const fields=t=>t.columns.map(c=>c.name);
  function defaultMeasure(){
    const t=fact(),[left,y]=tableBody(t),{i}=tableByName(t.name);
    const col=t.columns.findLastIndex((c,j)=>model.getCellType(i,y+1,left+j+1)===1);
    return col<0?{op:'COUNTROWS',name:'Rows',column:''}:{op:'SUM',name:'Sum of '+t.columns[col].name,column:t.columns[col].name};
  }
  const fresh=()=>({table:source.value,links:[],measures:[defaultMeasure()]});
  let data=book.dataModel?structuredClone(book.dataModel):fresh();
  const original=new Map(data.measures.map(m=>[m,m.name]));
  const drafts=new Map([[source.value,data]]);
  const rank=selectInput('Rank members by field',[]),top=textInput('Maximum members','20','number');
  top.min=1;top.max=1000;top.step=1;
  const preview=element('div','model-sample'),stats=element('small'),expression=element('code','summary-expression');
  const links=element('div','model-lines'),measures=element('div','model-lines');
  const left=element('div','model-fields'),right=element('div','model-report'),layout=element('div','model-layout');
  let axes=[];
  const p=panel('Data model','Create report',()=>apply(true));
  p.dialog.classList.add('model-panel');
  function build(){
    if(axes[+rank.value]==null)throw Error('Choose the field to rank.');
    return modelReport(data,axes[+rank.value],+top.value);
  }
  function apply(create){
    checkModel({...book,dataModel:data});
    const report=create?build():null;
    if(report){
      if(book.sheets.length>=maxSheets)throw Error('Make room for a report sheet.');
      modelPreview(data,report);
      rememberTab();
    }
    change(()=>{
      for(const m of data.measures){
        const old=original.get(m);
        if(old&&old!==m.name)rewriteBook(v=>rewriteCubeArguments(v,fact(),'measure',m.name,old));
      }
      book.dataModel=structuredClone(data);
      if(report){book.sheets.push(report);book.index=book.sheets.length-1}
    });
    if(report){switchTo(book.index);select(0,3)}
    notice(report?'Edit A4 to change the ranked set.':'Model saved. Use "ThisWorkbookDataModel" in cube formulas.');
  }
  function attempt(fn){
    try{fn();p.dialog.close()}catch(error){p.message.textContent=error.message}
  }
  const save=action('Save model',()=>attempt(()=>apply(false)),'outline');
  p.footer.insertBefore(save,p.ok);
  if(book.dataModel){
    const clear=action('Disconnect',()=>attempt(()=>{
      change(()=>{delete book.dataModel});
      notice('Local model disconnected. Undo to restore it.');
    }),'outline');
    p.footer.prepend(clear);
  }
  function update(){
    preview.replaceChildren();stats.textContent='';expression.textContent='';p.message.textContent='';
    p.ok.disabled=true;save.disabled=true;
    try{
      const invalid=measures.querySelector('[aria-invalid="true"]');
      if(invalid)throw Error(invalid.dataset.error);
      checkModel({...book,dataModel:data});save.disabled=false;
      if(!data.measures.length){stats.textContent='Add a measure to rank members.';return}
      const report=build();
      const {values,height,width}=modelPreview(data,report);
      const [l,t,r,d]=tableBody(fact());
      stats.textContent=(d-t+1).toLocaleString('en-US')+' records  /  '+height.toLocaleString('en-US')+' shown';
      const sample=element('div','summary-sample');
      sample.style.gridTemplateColumns='repeat('+width+',minmax(88px,1fr))';
      const label=(cell,x)=>{
        if(cell?.type!==1||!x)return cell?.text||'';
        const format=data.measures[x-1]?.format;
        const plain=(+cell.text).toLocaleString('en-US',{maximumFractionDigits:2});
        return format?renderedValue(plain,+cell.text,{numFmt:format}):plain;
      };
      for(const [j,row] of [values[1],...values.slice(2),values[0]].entries())for(const [x,cell] of row.entries()){
        const text=label(cell,x),el=element('span',j===0?'head':j===values.length-1?'total':'',text);
        el.title=text;if(x)el.classList.add('amount');sample.append(el);
      }
      preview.append(sample);
      expression.textContent=report.rows[3][0];
      p.ok.disabled=false;
    }catch(error){
      if(error.message.startsWith('Check '))save.disabled=true;
      p.message.textContent=error.message;
    }
  }
  function rankOptions(prefer){
    const last=axes[+rank.value];
    axes=[];rank.replaceChildren();
    for(const table of [source.value,...data.links.map(l=>l.table)]){
      for(const field of fields(tableByName(table).table)){
        rank.add(new Option(table+' · '+field,String(axes.length)));
        axes.push({table,field});
      }
    }
    const selected=axes.findIndex(a=>a.table===(prefer||last?.table)&&a.field===(prefer?fields(tableByName(prefer).table)[1]:last?.field));
    rank.value=String(Math.max(0,selected));update();
  }
  const addLink=action('Add relationship',()=>{
    const t=unused()[0],options=fields(t),names=fields(fact());
    const other=options.find(o=>names.includes(o))||options[0];
    data.links.push({field:names.includes(other)?other:names[0],table:t.name,key:other});
    editLinks();rankOptions(t.name);
  },'outline','Plus');
  const unused=()=>tables.filter(t=>t!==fact()&&!data.links.some(l=>l.table===t.name));
  function removeButton(label,fn){
    const del=button(label,'X',fn);
    del.type='button';del.className='model-remove';return del;
  }
  function editLinks(){
    links.replaceChildren();addLink.disabled=!unused().length||data.links.length>=64;
    if(!data.links.length)links.append(element('small','',tables.length===1?'Create a second table to connect a lookup field.':'Optional. Connect each transaction to one matching row in another table.'));
    data.links.forEach((l,i)=>{
      const sources=[data.table,...data.links.slice(0,i).map(k=>k.table)];
      const origin=selectInput('Source table '+(i+1),sources,l.from||data.table);
      const from=selectInput('Transaction key '+(i+1),fields(tableByName(origin.value).table),l.field);
      origin.onchange=()=>{
        if(origin.value===data.table)delete l.from;else l.from=origin.value;
        const inputs=fields(tableByName(origin.value).table);
        l.field=[l.key,l.field].find(field=>inputs.includes(field))||inputs[0];
        editLinks();update();
      };
      const to=selectInput('Lookup table '+(i+1),[l.table,...unused().map(t=>t.name)],l.table);
      const key=selectInput('Unique key '+(i+1),fields(tableByName(l.table).table),l.key);
      from.onchange=()=>{l.field=from.value;update()};
      key.onchange=()=>{l.key=key.value;update()};
      to.onchange=()=>{
        for(const next of data.links)if(next.from===l.table)next.from=to.value;
        l.table=to.value;const options=fields(tableByName(l.table).table);
        l.key=options.includes(l.field)?l.field:options[0];
        editLinks();rankOptions(l.table);
      };
      const del=removeButton('Remove relationship '+(i+1),()=>{
        if(data.links.some(k=>k.from===l.table)){
          p.message.textContent='Move or remove the relationships starting at '+l.table+' first.';return;
        }
        data.links.splice(i,1);editLinks();rankOptions();
      });
      const row=group(labelled('Source table',[origin]),labelled('From',[from]),labelled('Look up in',[to]),labelled('Unique key',[key]),del);
      row.classList.add('model-branch');origin.disabled=!i;
      links.append(row);
    });
  }
  const addMeasure=action('Add measure',()=>{
    const base=defaultMeasure();
    base.name='Measure '+(data.measures.length+1);
    while(data.measures.some(m=>m.name.toUpperCase()===base.name.toUpperCase()))base.name+='_';
    data.measures.push(base);editMeasures();update();measures.lastChild.querySelector('input').select();
  },'outline','Plus');
  const addExpression=action('Formula measure…',()=>formula(-1),'outline','Plus');
  function formula(index){
    measureEditor(data,tables,index,(next,metric)=>{
      const remaining=data.measures.filter((m,i)=>i!==index);
      for(const m of next.measures){
        const prev=m===metric?data.measures[index]:remaining.shift();
        if(original.has(prev))original.set(m,original.get(prev));
      }
      data.measures=next.measures;
      editMeasures();update();
    });
  }
  function editMeasures(){
    addMeasure.disabled=addExpression.disabled=data.measures.length>=256;
    measures.replaceChildren();
    data.measures.forEach((m,i)=>{
      const del=removeButton('Remove measure '+(i+1),()=>{
        const next={...data,measures:data.measures.filter(v=>v!==m)};
        try{checkModel({...book,dataModel:next})}catch(error){p.message.textContent=error.message;return}
        data.measures=next.measures;editMeasures();update();
      });
      if(m.op==='FORMULA'){
        const edit=action(m.name,()=>formula(i),'model-formula-name');
        const code=element('code','','='+m.formula);code.title=code.textContent;
        const row=group(labelled(i?'Measure':'Rank by',[edit]),code,del);
        row.classList.add('model-formula-row');measures.append(row);return;
      }
      const title=textInput('Measure name '+(i+1),m.name);
      const op=selectInput('Calculation '+(i+1),modelAggregates,m.op);
      const col=selectInput('Value field '+(i+1),fields(fact()),m.column||fields(fact())[0]);
      col.disabled=op.value==='COUNTROWS';
      title.onchange=()=>{
        try{changeMeasureName(data,tables,m.name,title.value.trim())}
        catch(error){title.setAttribute('aria-invalid','true');title.dataset.error=error.message;update();return}
        title.removeAttribute('aria-invalid');delete title.dataset.error;
        m.name=title.value.trim();title.value=m.name;
        let j=0;
        for(const f of data.measures)if(f.op==='FORMULA'){
          const code=measures.querySelectorAll('code')[j++];code.title=code.textContent='='+f.formula;
        }
        update();
      };
      op.onchange=col.onchange=()=>{
        m.op=op.value;col.disabled=m.op==='COUNTROWS';
        m.column=col.disabled?'':col.value;update();
      };
      measures.append(group(labelled(i?'Name':'Rank by',[title]),labelled('Calculation',[op]),labelled('Values',[col]),del));
    });
  }
  source.onchange=()=>{
    data=drafts.get(source.value)||fresh();drafts.set(source.value,data);
    editLinks();editMeasures();rankOptions();
  };
  rank.onchange=top.onchange=update;
  const header=(text,control)=>group(element('strong','',text),element('div','grow'),control);
  left.append(labelled('Transaction table',[source]),header('Relationships',addLink),links,
    header('Measures',group(addMeasure,addExpression)),measures,element('small','','The first measure ranks the report. Save the model to use all seven CUBE functions in your own formulas.'));
  right.append(element('strong','','Leaderboard'),group(labelled('Group by',[rank]),labelled('Top',[top])),
    stats,preview,expression,element('small','','The report updates when you edit the tables. It includes a formula fallback for Microsoft 365 without a model connection.'));
  layout.append(left,right);p.content.append(layout);
  editLinks();editMeasures();rankOptions();p.open(source);
}

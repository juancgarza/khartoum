'use strict';
// Exercise every row layout with one, two and three nested fields. Values
// appear on columns or in every position in the row hierarchy.
require('./harness.cjs')('351 PivotTable layout and refresh combinations',async({run,assert})=>{
  const matrix=[];
  for(const form of ['compact','outline','tabular'])for(const count of [1,2,3]){
    const flags=count>1?[true,false]:[false];
    for(let position=-1;position<=count;position++)for(const totals of ['none','top','bottom'])
      for(const collapse of flags)for(const space of flags)matrix.push({form,count,position,totals,collapse,space});
  }
  assert.equal(matrix.length,351);
  for(let k=0;k<matrix.length;k+=28){
    const failures=await run(specs=>{
      const rows=[['Zone','Town','Room','N','Gross'],
        ['East','Opera','Main','4','100'],['West','Loft','Gallery','2','50'],['East','Opera','Gallery','3','90'],
        ['East','Loft','Gallery','6','180'],['West','Apollo','Main','7','210']];
      loadBook({name:'Reports',index:0,sheets:[sheet('Seats',rows)]});
      const reports=specs.map(({form,count,position,totals,collapse,space},j)=>{
        const spec={name:'Report'+j,source:{sheet:'Seats',range:[0,0,4,5]},
          rowFields:rows[0].slice(0,count),colFields:[],values:[pivotValue('N','SUM'),pivotValue('Gross','SUM')],
          pages:[],subtotals:totals!=='none',subtotalTop:totals==='top',totals:true,
          blankRows:space,reportLayout:form,measurePosition:Math.max(0,position),byRow:position>=0,
          collapsed:collapse?[{field:'Zone',value:'East'}]:[]};
        const layout=buildPivotLayout(spec),s=sheet(spec.name,layout.data);
        s.pivotViews=[layout.view];s.styles=layout.styles;
        book.sheets.push(s);return layout;
      });
      validateWorkbook(book);compute();
      loadBook(fromExcel(excelBytes(),'Again'));
      const errors=[];
      function labels(v){
        return v.rows.map(r=>[r.items.map(i=>i.value),r.measure||0,r.headerMeasure||0,!!r.header,!!r.bottom]);
      }
      for(const [j,before] of reports.entries()){
        const v=book.sheets[j+1].pivotViews?.[0];
        if(!v){errors.push([specs[j],'missing']);continue}
        if(JSON.stringify(labels(before.view))!==JSON.stringify(labels(v)))errors.push([specs[j],'labels']);
        const rebuilt=buildPivotLayout(pivotOptions(v),v);
        if(JSON.stringify(before.data)!==JSON.stringify(rebuilt.data))errors.push([specs[j],'refresh']);
        for(let y=v.first[1];y<=v.range[3];y++)for(let x=v.first[0];x<=v.range[2];x++){
          const hit=pivotIntersection(v,x,y),cell=model.getCell(j+1,y+1,x+1);
          if(!hit){
            if(cell)errors.push([specs[j],'unexpected subtotal',ref(x,y)]);
            continue;
          }
          const source=rows.slice(1).filter(r=>hit.items.every(c=>r[rows[0].indexOf(c.field)]===c.value));
          const sum=source.reduce((n,r)=>n+Number(r[rows[0].indexOf(hit.measure.field)]),0);
          if(cell?.type!==1||+cell.text!==sum)errors.push([specs[j],ref(x,y),sum,cell?.text]);
        }
      }
      return errors;
    },matrix.slice(k,k+28));
    assert.deepEqual(failures,[]);
  }
},{offline:true});

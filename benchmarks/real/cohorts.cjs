'use strict';
const cohorts=['arrayOrDataTable','arrayConstant','definedName','specialLiteral','structuredOrLinked'];
const other=['external','volatileOrLinked','missingCache'];

function totals(cases){
  const out={files:cases.length,complete:0,formulas:0,cached:0,live:0,matched:0,spills:0,shape:0,reconnected:0};
  for(const c of cases){
    for(const k of ['formulas','cached','live','matched','spills','shape','reconnected'])out[k]+=c[k];
    if(c.formulas===c.matched&&c.formulas===c.live&&c.spills===c.shape)out.complete++;
  }
  return out;
}
module.exports={cohorts,other,totals};

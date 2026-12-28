'use strict';
// The caller supplies bytes once. There are no path lookups, refreshes,
// deferred writes or macro callbacks inside a workbook session.
let opened=false,book={index:0,sheets:[sheet('Sheet1')]},values=[],a={x:0,y:0},b={x:0,y:0};
const vault=false,bloodFunctions=supportedFunctions(engine);
function openWorkbook(bytes,kind,name,permissions,now,against){
  if(opened)throw Error('Expected one session.');
  opened=true;
  book=readWorkbookData(bytes,kind,name);
  model=freshModel(null,now);
  checkImportedResults();
  const reference=against?revisionWorkbook(readWorkbookData(against.source,against.kind,against.name),model.lastCalculation):null;
  return agentSession(permissions,reference,true);
}

function validateRecipe(job,grant){
  return agentRecipeAccess(agentToolAccess(grant,true)).validate(job);
}

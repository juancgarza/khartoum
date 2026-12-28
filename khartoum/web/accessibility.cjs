// Test keyboard behavior as well as the names and roles Chromium exposes.
// axe is a developer dependency. No part of it ships in the HTML workbook.
const test=require("./harness.cjs"),{withVault}=require("./studio-harness.cjs");
const {pathToFileURL}=require("node:url"),path=require("node:path");

test("Keyboard and accessibility checks",async({p,run,press,assert,go})=>{
  const failures=[],checked=[];
  async function audit(where){
    if(process.env.SHOTS)console.log("Checking",where);
    await p.evaluate(()=>document.fonts.ready);
    if(!await run(()=>!!window.axe))await p.addScriptTag({path:require.resolve("axe-core/axe.min.js")});
    const issues=await run(async()=>{
      const tags=["wcag2a","wcag2aa","wcag21a","wcag21aa","best-practice"];
      const {violations}=await axe.run({runOnly:{type:"tag",values:tags},resultTypes:["violations"]});
      return violations.map(({id,nodes})=>[id,nodes[0].target,nodes[0].failureSummary]);
    });
    checked.push(where);
    if(issues.length)failures.push([where,issues]);
  }
  async function focusIs(selector){
    assert(await run(s=>!!document.activeElement.closest(s),selector),"Expected keyboard focus in "+selector);
  }
  async function active(address,value){
    const grid=p.getByRole("grid",{name:"Expenses worksheet"});
    await focusIs('[role="grid"]');
    assert.equal(await grid.getAttribute("aria-activedescendant"),"cell-"+address);
    const name=address+" "+value;
    const cell=grid.getByRole("gridcell",{name,selected:true,exact:true});
    assert.equal(await cell.count(),1,"Selected cell should be announced as "+name);
    assert.match(await cell.ariaSnapshot(),/gridcell.*selected/);
  }
  async function keyboard(){
    await active("D10","$4,280");
    await press("Tab");await active("E10","$5,475");
    await press("Shift+Tab");await active("D10","$4,280");
    await press("F6");await focusIs("#tabs .on");
    await press("F6");await focusIs(".workspace-nav .on");
    await press("Shift+F6");await focusIs("#tabs .on");
    await press("Shift+F6");await active("D10","$4,280");
    await press("Shift+F6");await focusIs("#address");
    await press("F6");await active("D10","$4,280");
    await press("ArrowUp");await active("D9","$210");
    await press("ArrowDown");
  }
  const click=name=>p.getByRole("button",{name,exact:true}).last().click();
  await withVault(async url=>{
    await p.goto(url);await p.waitForFunction(()=>window.khartoumReady);
    await keyboard();
    await go("XFD1048576");await active("XFD1048576","blank");
    await press("F6");await focusIs("#tabs .on");await press("Shift+F6");await active("XFD1048576","blank");
    await go("D2");await press("F2");await focusIs("#editor");
    await p.fill("#editor","2500");await press("Enter");await go("D10");
    await active("D10","$4,980");await press("Control+z");await go("D10");await active("D10","$4,280");
    await audit("Sheet");await press("F1");await audit("Commands");await press("Escape");
    await run(()=>toggleSplit());await audit("Split panes");await run(()=>toggleSplit());
    await run(()=>openNavigation());await audit('Navigation');
    await p.locator('#navigationSearch').fill('horses');await audit('Navigation results');
    await press('Escape');await press('Escape');
    await run(()=>worksheetRelationships());await audit('Worksheet relationships');await press('Escape');
    await go('D2');await run(()=>agentWorkbench());await audit('Agent workbench');
    await click('Tool session');await audit('Agent tool access');
    await click('Start local session');await click('Run command');await click('Replay');await audit('Agent command history');
    await click('Compare inputs');await audit('Agent comparison inputs');
    const agent=p.locator('.agent-workbench[open]');
    for(const [key,value] of [['Input cell','D2'],['Values to compare','1800, 2200'],['Watch cells','D10']])
      await agent.getByLabel(key,{exact:true}).fill(value);
    await click('Run comparison');await agent.getByText('Review 2200').waitFor();await audit('Agent comparison results');
    await click('Review 2200');await audit('Agent input changes');
    const address=await run(()=>agentAddress(book.index,3,1));
    const proposalChecks={format:'khartoum.recipe/v1',steps:[{tool:'check_cells',args:{checks:[{address,expected:2200}]}}]};
    await agent.locator('input[type=file]').setInputFiles({
      name:'Review.khrecipe.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(proposalChecks))
    });
    await agent.getByRole('button',{name:'Run checks',exact:true}).waitFor();await audit('Proposal rules');
    await click('Run checks');await agent.getByRole('table',{name:'Proposal checks'}).waitFor();await audit('Proposal check results');
    await click('Recipes');await audit('Agent recipes');
    await click('Check files…');await audit('Agent file picker');
    await agent.locator('input[type=file]').setInputFiles({
      name:'Test.khartoum',mimeType:'application/json',buffer:Buffer.from(await run(()=>serializeBook()))
    });
    await click('Run on files');await agent.getByRole('button',{name:'Excel report',exact:true}).waitFor();
    await audit('Agent file results');await click('Recipes');
    await click('Run recipe');await agent.getByRole('button',{name:'Save results',exact:true}).waitFor();await audit('Agent recipe results');
    await click('Goal Seek');await audit('Agent Goal Seek');
    await click('Review proposal');await audit('Agent proposal import');await press('Escape');
    await run(()=>{selectRect([0,0,7,8]);agentWorkbench('tables')});
    await audit('Agent table rules');
    await agent.getByRole('button',{name:'Add rule',exact:true}).click();
    await agent.getByRole('button',{name:'Run checks',exact:true}).click();
    await agent.getByText('Table check',{exact:true}).waitFor();await audit('Agent table outcomes');await press('Escape');
    await run(()=>{selectRect([0,0,7,8]);agentWorkbench('reconcile')});
    const pairLabel=label=>agent.getByLabel(label,{exact:true});
    await audit('Reconciliation sources');
    for(const side of ['Left','Right']){
      await pairLabel(side+' source').selectOption('');
      await pairLabel(side+' range').fill('A1:H9');
    }
    await click('Match columns');await pairLabel('Compare amounts').check();await audit('Reconciliation options');
    await click('Reconcile');await pairLabel('Filter groups').selectOption('all');await audit('Reconciliation results');
    await click('Group 1');await audit('Reconciliation sources for one group');await press('Escape');
    await run(()=>{selectRect([0,0,7,8]);analyzeDataPanel()});
    const analysis=p.locator('.analyze-data[open]');
    await analysis.locator('.ad-bar').first().waitFor();await audit('Analyze data');
    await analysis.locator('.ad-bar').first().click();await audit('Analysis source records');
    await press('Escape');
    await run(()=>{selectRect([0,0,7,8]);columnProfilePanel()});
    await audit('Column profile');await press('Escape');
    await run(()=>{selectRect([0,0,7,8]);dataForm()});
    await audit('Data form');await click('Criteria');await audit('Data form criteria');
    await press('Escape');await click('New');await audit('New record');
    await press('Escape');await press('Escape');await go('D10');
    await run(()=>loanPlanner());await audit('Loan planner');await press('Escape');
    await run(()=>transformEditor({from:'combine'}));
    const nav=p.locator(".query-navigator[open]");
    await nav.getByLabel("Choose files",{exact:true}).setInputFiles([
      {name:"May.csv",mimeType:"text/csv",buffer:Buffer.from("Day,Amount\nTuesday,10")},
      {name:"June.csv",mimeType:"text/csv",buffer:Buffer.from("Day,Amount\nWednesday,22")}
    ]);
    await nav.locator(".file-sample").waitFor();await audit("Combine files");await press("Escape");
    await go("D10");await run(()=>openExplanation());await audit("Formula explanation");await press("Escape");
    await run(()=>formulaLanguagePanel());await audit("Formula language");await press("Escape");
    await run(()=>cellStyleGallery());await audit("Cell styles");
    await click("New style…");await audit("New cell style");await press("Escape");await press("Escape");
    await press("Control+Shift+g");await audit("Workbook statistics");
    await click("Check performance…");await audit("Workbook performance");await press("Escape");
    await go('J8');await press('Shift+F3');await p.fill('#functionQuery','XLOOKUP');
    await audit('Guided function search');await press('Enter');
    await p.locator('.arg-result:not([aria-busy])').waitFor();
    await audit('Function Arguments');await click('Select range for lookup_array');
    await audit('Function range');await press('Escape');
    await p.locator('.argument-range').waitFor({state:'detached'});
    await press('Escape');await p.locator('.argument-panel').waitFor({state:'detached'});
    await go('J8');await run(()=>{
      clipboard=readClipboardTable('<table><tr><td data-sheets-formula="=RC[-1]+2">14</td><td x:fmla="=SUM(RC[-2]:RC[-1])">26</td></tr></table>');
      pasteDialog();
    });
    await audit('External Paste Special');await click('Review 2 formulas…');
    await audit('Clipboard formulas');await press('Escape');
    await go('A1:H9');await run(()=>pivotFieldsPanel());
    const fieldPane=p.locator('#pivotFieldList');
    await fieldPane.getByRole('checkbox',{name:'Category',exact:true}).check();
    await fieldPane.getByRole('checkbox',{name:'Mar',exact:true}).check();
    await audit('PivotTable Fields');await click('Sum of Mar');await click('Value Field Settings…');
    await audit('Value Field Settings');await press('Escape');await click('Close PivotTable Fields');
    await go('D10');
    for(const id of ["macro","fx","publishSheet"]){
      await p.click("#"+id);
      const front=p.locator("dialog[open]:not(.data-studio)").last();
      await front.waitFor();await audit(id);
      await press("Escape");await front.waitFor({state:"detached"});
      if(id==="publishSheet"){
        await press("Alt+1");await p.locator("#studio").waitFor({state:"detached"});
      }
    }
    await press("Alt+2");await p.locator(".sql-table").waitFor();await audit("SQL");
    await press("Alt+3");await p.locator(".studio-grid").waitFor();await audit("Buckets");
    await press("Alt+4");await p.locator(".key-detail table").waitFor();await audit("Redis");
    await click("Consumer groups");await p.locator(".stream-groups").waitFor();
    await audit("Groups");await press("Escape");
    await click("Khartoum appearance");await audit("Appearance");await press("Escape");
    await click("Use Paper theme");await audit("Paper Redis");
    await press("Alt+2");await p.locator(".sql-table").waitFor();await audit("Paper SQL");
    await press("Alt+1");await p.locator("#studio").waitFor({state:"detached"});await audit("Paper sheet");
    await run(()=>cellStyleGallery());await audit("Paper cell styles");await press("Escape");
    await run(()=>{
      const source={kind:'series',series:'dates',name:'Date',start:45350,count:365,delta:1};
      saveTransform('Calendar',{source,steps:[]});exportPowerQueryDialog();
    });
    await p.locator('.power-code summary').click();await audit("Power Query export");await press("Escape");
    await run(()=>loadBook(matineeWorkbook()));await go('Orders!E3');
    await run(()=>agentWorkbench('versions'));await click('Use original Matinee');
    await audit('Compare records by ID');await click('Compare records');await audit('Compared records');await press('Escape');
    await run(()=>agentWorkbench('questions'));await audit('Ask Khartoum');
    const question=agent.getByLabel('Ask Khartoum',{exact:true});
    await question.fill('Gross by Section');await question.press('Enter');await audit('Question with a chart');
    await question.fill('What if Seats were 5 for Receipt VS-1002?');await question.press('Enter');await audit('Record answer');
    await press('Escape');
    await run(()=>agentWorkbench('record'));await click('Look up');await audit('Find a record');
    await click('What if…');await audit('Record scenario');await press('Escape');
    await run(()=>agentWorkbench('column'));await audit('Calculated column designer');
    await agent.getByLabel('New heading').fill('Net');
    await agent.getByLabel('Operation',{exact:true}).selectOption('decrease_by');
    await agent.getByLabel('Number or rate',{exact:true}).fill('20%');
    await click('Preview column');await agent.getByRole('table',{name:'Calculated column preview'}).waitFor();
    await audit('Calculated column preview');await press('Escape');
    await run(()=>loadBook(pennyWorkbook()));await go('E9:E11');await run(()=>agentWorkbench('rounding'));
    await agent.getByLabel('Recorded total',{exact:true}).fill('H5');await click('Compare totals');
    await audit('Rounding comparison');await click('Preview rounded column');await click('Run checks');
    await audit('Rounded column checks');await press('Escape');
  },null,true);
  await p.goto(pathToFileURL(path.resolve(__dirname,"../design/review/play.html")).href);
  await p.locator("#cell-D10").click();await keyboard();await audit("Sandbox");
  for(const name of ["SQL","Buckets","Redis"]){await click(name);await audit("Sandbox "+name)}
  assert.deepEqual(failures,[]);
  console.log("Keyboard traversal, virtual cell focus and "+checked.length+" automated accessibility checks passed");
});

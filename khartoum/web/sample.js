"use strict";
const demoProfile=vaultOrigin&&new URLSearchParams(location.search).get("demo")==="stable"&&!originalSnapshot;
function salesExample(){
  const rows=[
    ["North","Feed",42,27.5],["South","Tack",8,149],["East","Grooming",18,58],
    ["West","Transport",5,335],["North","Tack",12,149],["East","Feed",46,27.5],
    ["South","Transport",9,335],["West","Feed",57,27.5],["East","Tack",5,149],
    ["North","Grooming",23,58],["West","Tack",12,149],["South","Feed",33,27.5]
  ];
  return {mode:"create",table:"stable_sales",columns:["region","product","units","price"],types:["TEXT","TEXT","INTEGER","REAL"],rows};
}
const compareBudgetSQL="SELECT f.Category, f.Mar AS saved,\n       e.Mar AS current,\n       e.Mar - f.Mar AS difference\nFROM files f JOIN Expenses e\n  ON f.Category = e.Category\nWHERE f.Category = 'Boarding'";
function exampleWorkbook(){
  const source=demo();
  source.macros=[{name:"Flag large expenses",source:macroExample}];
  source.queries=[
    {name:"Budget leaders",source:"sheets",sql:'SELECT Category, Mar, "H1 total"\nFROM Expenses\nWHERE Category NOT IN (\'Total expenses\', \'Budget\', \'Remaining\')\nORDER BY "H1 total" DESC LIMIT 3'},
    {name:"Regional sales",source:"server",sql:"SELECT region, SUM(units) AS units,\n       ROUND(SUM(price * units),2) AS revenue\nFROM stable_sales\nGROUP BY region ORDER BY revenue DESC"},
    {name:"Receipt totals",source:"objects",dataset:{bucket:"horse-sheets",prefix:"receipts/",sheets:false},
      sql:"SELECT Category, SUM(Amount) AS spent\nFROM files\nGROUP BY Category ORDER BY spent DESC"},
    {name:"Live vs saved",source:"objects",dataset:{bucket:"horse-sheets",key:"Expenses.csv",sheets:true},
      sql:compareBudgetSQL},
    {name:"Race results",source:"objects",dataset:{bucket:"training-data",key:"races.jsonl.gz",sheets:false,select:{header:"USE",delimiter:"auto"}},
      sql:"SELECT horse, min(seconds) AS best_time\nFROM S3Object\nWHERE age >= @{Horses!B2}\nGROUP BY horse ORDER BY best_time"},
    {name:"Bucket activity",source:"catalog",sql:"SELECT at_utc, operation, object_key, bytes\nFROM events\nWHERE bucket = 'horse-sheets' AND bytes > 0\nORDER BY id DESC LIMIT 20"}
  ];
  return source;
}
function sampleGuide(mode){
  const sandbox=mode==="sandbox";
  const ui=studioDialog("Try the stable budget");
  ui.content.append(element("p","",sandbox?
    "The board uses sample data. Reload or choose Reset demo to start over.":
    "Edits and uploads stay in this demo store. The regular Vault uses a separate directory."));
  for(const [num,title,text] of [
    ["01","Change a value","In Expenses, enter 2500 in D2. March expenses should total $4,980."],
    ["02","Compare with storage","Open SQL → Live vs saved"+(sandbox?"":" → Run query")+". Boarding has changed by $700. The query joins your sheet to Expenses.csv."],
    ["03","Save a version","On Sheet choose Save to bucket and save Expenses.csv. Redis shows a new upload event. Run Live vs saved again to see a zero difference."],
    ["04","Follow the upload","In Redis, open Consumer groups and create a group. Choose Read next, inspect Expenses.csv, then select it and choose Acknowledge."],
    sandbox?["05","Try a different look","Open Appearance from the red logo. Use Preview and Original to compare settings, then paste your favorite combination into a board note."]:
      ["05","Explore the data","Open SQL. Try Regional sales, Receipt totals, or Race results. Change Horses!B2 to change the age filter in Race results."]
  ]){
    const item=element("div","guide-item");
    item.append(element("b","",num),element("strong","",title),element("p","",text));
    ui.content.append(item);
  }
  // A board iframe can run scripts but cannot submit forms.
  ui.ok.type="button";ui.ok.onclick=()=>ui.dialog.close();
  ui.cancel.hidden=true;ui.open("Done",()=>{});
}

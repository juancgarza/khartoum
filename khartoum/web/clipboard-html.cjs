'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Formatted clipboard, reviewed formulas and safe table import',
async({p,run,press,go,click,menu,assert,openFile,exportFile})=>{
  const requests=[];
  p.on('request',r=>{if(r.url().includes('invalid.example'))requests.push(r.url())});
  const paste=(html,text='fallback',only=false)=>run(({html,text,only})=>{
    const data=new DataTransfer();data.setData('text/html',html);data.setData('text/plain',text);
    pasteValuesOnly=only;
    grid.dispatchEvent(new ClipboardEvent('paste',{bubbles:true,cancelable:true,clipboardData:data}));
  },{html,text,only});
  const blank=async(date1904=false)=>run(epoch=>{
    const s=sheet('Club');s.styles.B3={italic:true};s.notes={B3:'Keep this note'};
    loadBook({name:'Ticketing',date1904:epoch,index:0,sheets:[s]});
    select(0,0);
  },date1904);
  const cells=addresses=>run(addresses=>addresses.split(' ').map(id=>raw(...position(id))),addresses);
  const toast=()=>run(()=>$('toast').textContent);
  const excel=String.raw`<html xmlns:x="urn:schemas-microsoft-com:office:excel">
    <head><style><!--
    .xl78 {font-weight:700;font-family:Arial;font-size:16pt;color:white;background:#4e0a16;text-align:center}
    td.xl72 {border-bottom:2px solid #c29c49;mso-number-format:"\0022$\0022\#\,\#\#0\.00;[Red]\(\0022$\0022\#\,\#\#0\.00\)"}
    .xl74 {mso-number-format:0\.00\%;}
    --></style></head><body><!--StartFragment-->
    <table><colgroup><col width=166><col span=4 style="width:90pt"></colgroup>
      <tr><td class=xl78 colspan=5>Gala seating</td></tr>
      <tr><th>ID</th><th>Reserved</th><th>Rate</th><th>Day</th><th>Open</th></tr>
      <tr><td x:str>00123</td><td class=xl72 x:num="1500.239451">$1,500.24</td>
        <td class=xl74 x:num="0.1734">17.34%</td><td style="mso-number-format:'Short Date'" x:num="46384">12/28/26</td><td x:bool="1">TRUE</td></tr>
      <tr><td style='mso-number-format:"\@"'>00042</td><td class=xl72 x:num="-41.58912">($41.59)</td>
        <td class=xl74 x:num="0.059">5.90%</td><td style="mso-number-format:yyyy-mm-dd" x:num="46386">2026-12-30</td><td x:bool="0">FALSE</td></tr>
      <tr><td>Total</td><td class=xl72 x:fmla="=SUM(R[-2]C:R[-1]C)" x:num="1458.650331">$1,458.65</td>
        <td data-sheets-formula="=R[-2]C+R[-1]C" data-sheets-value='{"1":3,"3":0.2324}'>23.24%</td>
        <td><b>New </b><i>seats</i></td><td>Extra<br>seats</td></tr></table><!--EndFragment--></body></html>`;
  await blank();await paste(excel);
  assert.deepEqual(await cells('A1 A3 B3 C3 D3 E3 A4 B4 E4 B5 C5 D5 E5'),
    ['Gala seating',"'00123",'1500.239451','0.1734','46384','TRUE',"'00042",'-41.58912','FALSE','1458.650331','0.2324','New seats','Extra\nseats']);
  assert.deepEqual(await run(()=>[rect(),current().merges,clipboard.widths,current().notes.B3,styleAt(0,0).bold,
    styleAt(0,0).color,styleAt(0,0).bg,styleAt(1,2).edges.bottom,styleAt(1,2).numFmt,styleAt(2,2).numFmt,
    styleAt(3,2).format,styleAt(4,4).wrap,current().runs.D5]),[
    [0,0,4,4],[[0,0,4,0]],[166,120,120,120,120],'Keep this note',true,'#ffffff','#4e0a16',
    {style:'medium',color:'#c29c49'},'"$"#,##0.00;[Red]("$"#,##0.00)','0.00%','date',true,
    [{end:4,style:{bold:true}},{end:9,style:{italic:true}}]]);
  assert.match(await toast(),/Review 2 formulas/);
  await press('Control+Alt+v');
  const dialog=p.locator('.paste-dialog');
  assert.equal(await dialog.getByText('Link to source cells').count(),0);
  await click('Review 2 formulas…');
  const review=p.locator('.clipboard-formulas');
  assert.deepEqual(await review.locator('code').allTextContents(),['=SUM(B3:B4)','=C3+C4']);
  assert.equal(await review.locator('input:checked').count(),0);
  await review.locator('.primary').click();
  assert.match(await review.locator('[role=alert]').textContent(),/Select a formula/);
  await review.locator('.clipboard-list input').first().check();
  if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/clipboard-review.png'});
  await review.locator('.primary').click();await review.waitFor({state:'hidden'});
  assert.deepEqual(await cells('B5 C5'),['=SUM(B3:B4)','0.2324']);
  await press('Control+z');assert.deepEqual(await cells('B5 C5'),['1458.650331','0.2324']);
  await press('Control+z');assert.deepEqual(await cells('A1 B5'),['','']);
  assert.deepEqual(await run(()=>[current().merges||[],styleAt(1,2).italic]),[[],true]);
  await go('C2');await press('Control+Alt+v');
  await dialog.getByLabel('All with column widths').check();await dialog.locator('.primary').click();
  assert.deepEqual(await run(()=>[current().merges,current().widths[2],current().widths[6]]),[[[2,1,6,1]],166,120]);
  await menu('Edit','Paste special…');await click('Review clipboard formulas…');
  assert.deepEqual(await review.locator('code').allTextContents(),['=SUM(D4:D5)','=E4+E5']);
  await review.getByLabel('Select all').check();await review.locator('.primary').click();await review.waitFor({state:'hidden'});
  assert.deepEqual(await cells('D6 E6'),['=SUM(D4:D5)','=E4+E5']);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Clipboard.xlsx',bytes);
  await openFile('Clipboard.xlsx',bytes);
  await p.waitForFunction(()=>!!importChecks.get(book));
  assert.deepEqual(await run(()=>[valueAt(2,3),numberAt(3,3),raw(3,5),valueAt(5,5),current().runs.F6?.length,current().merges]),
    ['00123',1500.239451,'=SUM(D4:D5)','New seats',2,[[2,1,6,1]]]);
  // Calc and Sheets metadata have different precision. Date-only fields
  // move to the workbook epoch. Times, durations and IDs do not.
  await blank(true);
  const sheets=`<google-sheets-html-origin><table>
    <tr><td rowspan="2" style="background-color:rgb(16, 45, 78)"><span data-sheets-value='{"1":2,"2":"0042"}'>0042</span></td>
    <td sdnum="1033;0;0.00%" sdval="0.1734" data-sheets-value='{"1":3,"3":0}'>17.34%</td>
    <td data-sheets-value='{"1":3,"3":46384}' data-sheets-numberformat='{"1":2,"2":"yyyy-mm-dd","3":1}'>12/28/26</td>
    <td data-sheets-value='{"1":3,"3":0.5}' data-sheets-numberformat='{"1":2,"2":"h:mm","3":1}'>12:00</td>
    <td data-sheets-value='{"1":4,"4":false}'>FALSE</td></tr>
    <tr><td>125.5%</td><td>2026-12-30</td><td>1,500.23</td><td>000093</td></tr></table></google-sheets-html-origin>`;
  await paste(sheets);
  assert.deepEqual(await cells('A1 B1 C1 D1 E1 B2 C2 D2 E2'),["'0042",'0.1734','44922','0.5','FALSE','1.255','44924','1500.23',"'000093"]);
  assert.deepEqual(await run(()=>[styleAt(0,0).bg,current().merges]),['#102d4e',[[0,0,0,1]]]);
  await go('A1:E2');await press('Control+c');await go('B8');await press('Control+v');
  assert.deepEqual(await run(()=>[current().merges.at(-1),raw(3,7)]),[[1,7,1,8],'44922']);
  await go('A11');await run(()=>pasteCells('transpose'));
  assert.deepEqual(await run(()=>[current().merges.at(-1),raw(0,12)]),[[0,10,1,10],'44922']);
  await go('A17');await paste(excel,'plain',true);
  assert.deepEqual(await run(()=>[styleAt(1,18).numFmt||'',raw(1,18),mergeAt(0,16)||null]),['','1500.239451',null]);
  const round=await run(()=>{
    selectRect([0,0,4,1]);const html=clipboardTable(captureRange());
    return [html.includes('x:num="46384"'),html.includes('x:num="0.5"'),readClipboardTable(html).cells[0][2].number];
  });
  assert.deepEqual(round,[true,true,44922]);

  await blank();
  const untrusted='<style>@import "https://invalid.example/no";.aa{color:red;background:url(https://invalid.example/no)}</style>'+
    '<table><tr><td class=aa onclick="window.bad=1"><img src="https://invalid.example/no" onerror="window.bad=1">'+
    '<a href="https://invalid.example/secret">=2+3</a><script>window.bad=1</script><span style="display:none">hidden</span></td>'+
    '<td data-sheets-value="broken" data-sheets-formula="=1+2">42</td><td>+SUM(1,2)</td>'+
    '<td data-sheets-value=\'{"1":2,"2":"@secret"}\'>@secret</td><td><iframe src="https://invalid.example/no"></iframe>show</td></tr></table>';
  await paste(untrusted);
  assert.deepEqual(await cells('A1 B1 C1 D1 E1'),["'=2+3",'42',"'+SUM(1,2)","'@secret",'show']);
  assert.deepEqual(await run(()=>[valueAt(0,0),window.bad||0,current().links?.A1||'',styleAt(0,0).bg||'',styleAt(0,0).color]),
    ['=2+3',0,'','','#ff0000']);
  for(const [bad,reason] of [
    ['<table><tr><td colspan=99999>wide</td></tr></table>',/span/],
    ['<table><tr><td rowspan=1000 colspan=1000>big</td></tr></table>',/250,000/],
    ['<table><tr><td>a</td><td rowspan=2>b</td></tr><tr><td colspan=2>x</td></tr></table>',/Overlapping/],
    ['<table></table><table></table>',/one table/]
  ]){
    await paste(bad,'text',true);assert.match(await toast(),reason);
    assert.deepEqual(await run(()=>[valueAt(0,0),pasteValuesOnly,clipboard.count]),['=2+3',false,1]);
  }
  await go('A3');await paste('<b>a text selection</b>','"Two\tfields"\t=2+2');
  assert.deepEqual(await cells('A3 B3'),['Two\tfields','=2+2']);
  await go('A6');await paste('<table><tr><td x:num="12.4">12.4</td><td x:num="1">1</td></tr></table>');
  await go('A7:B8');await run(()=>pasteCells('values'));
  assert.deepEqual(await cells('A7 B7 A8 B8'),['12.4','1','12.4','1']);
  await run(()=>{current().validations=[{range:[1,9,1,9],kind:'whole',op:'lessThan',first:20}]});
  await go('A10');await paste('<table><tr><td>must rollback</td><td>70</td></tr></table>');
  assert.deepEqual(await cells('A10 B10'),['','']);
  // Copy through the real Chromium clipboard in the isolated test profile.
  // Write our fixture before every system read.
  await p.context().grantPermissions(['clipboard-read','clipboard-write']);
  await run(()=>{
    const s=sheet('Private sheet',[["'00102",'500','=B1/4','<strong>literal & safe</strong>']]);
    s.links={D1:{type:'External',target:'https://invalid.example/secret'}};s.notes={A1:'private note'};
    s.styles.C1={format:'currency',bold:true,bg:'#53212b'};
    loadBook({name:'Private title',index:0,sheets:[s]});selectRect([0,0,3,0]);focusGrid();
  });
  const copied=()=>run(async()=>{
    const [clip]=await navigator.clipboard.read();
    return Object.fromEntries(await Promise.all(clip.types.filter(t=>t.startsWith('text/')).map(async t=>[t,await(await clip.getType(t)).text()])));
  });
  await press('Control+c');
  const data=await copied(),html=data['text/html'];
  assert.equal(data['text/plain'],'00102\t500\t125\t<strong>literal & safe</strong>');
  assert.match(html,/x:num="125"/);assert.match(html,/mso-number-format/);
  assert.match(html,/&lt;strong&gt;literal &amp; safe&lt;\/strong&gt;/);
  assert.doesNotMatch(html,/private|invalid\.example|B1\/4|data-sheets-formula|x:fmla/i);
  await go('A3');await press('Control+v');assert.equal((await cells('C3'))[0],'=B3/4');
  await go('A1:D1');await menu('Edit','Copy');
  await p.waitForFunction(async()=>{
    const [clip]=await navigator.clipboard.read();
    return clip.types.includes('text/html')&&(await(await clip.getType('text/html')).text()).includes(clipboard.token);
  });
  await go('A5');await press('Control+v');assert.equal((await cells('C5'))[0],'=B5/4');
  await blank();await press('Control+v');
  assert.deepEqual(await cells('A1 B1 C1 D1'),["'00102",'500','125','<strong>literal & safe</strong>']);
  assert.deepEqual(await run(()=>[current().links?.D1||'',current().notes?.A1||'',styleAt(2,0).bg,styleAt(2,0).bold]),['','','#53212b',true]);
  assert.deepEqual(requests,[]);
},{offline:true});

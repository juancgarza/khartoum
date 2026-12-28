'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('International Excel formula entry, call arguments, arrays and file exchange',
async({run,p,menu,go,press,assert,exportFile,openFile})=>{
  const stats=await run(()=>{
    const catalog=functionCatalog().filter(f=>implemented(f));
    const tests=[
      '=SUM({1.5,2;3,4.25})', '=IF(TRUE,SUM({1.25,-2;0.005,5E+2}),".5""SUM(A1,2.5)""")',
      "=SUM('SUM(1,2)''s, Q.2'!C1,0.3,Orders[[#Data],[Amount, USD]],2.75)",
      '=LET(suma,LAMBDA(x,x+1),suma(3)+SUM(.5,1.25))',
      '=GROUPBY(A2:A4,B2:B4,HSTACK(SUM,AVERAGE))',
      '=BYROW({1,2;3,4},SUM)', '=MAP({1;2},LAMBDA(n,IF(n>=1.1,n,0)))',
      '=A1.[SUM(1,2.5)]+B2.Cost+1.5', '=IF(FALSE,"💵;"";",0.875E-8)',
      '=SUM(Orders[[#Headers],[A.2]:[B,3]],1.25)', '=LET(x,1.5,y,2.5,x+y)'
    ];
    const errors=[];
    let calls=0,examples=0,extra=0;
    for(const [formulaLanguage] of formulaLanguages)for(const [formulaSyntax] of formulaSyntaxes){
      const profile={formulaLanguage,formulaSyntax};
      const roundTrip=(value,type)=>{
        const text=localFormula(value,profile),back=workbookFormula(text,profile);
        if(back!==value&&errors.length<6)errors.push({formulaLanguage,formulaSyntax,type,value,text,back});
      };
      const used=new Set();
      for(const item of catalog){
        const local=localFunctionName(item.name,profile);
        if(used.has(local)&&errors.length<6)errors.push({local,formulaLanguage,duplicate:true});
        used.add(local);
        roundTrip('='+item.name+'(1.5,A2,"0.5")','call');calls++;
        if(item.example){
          for(const call of exampleCalls(item.example)){
            roundTrip('='+item.example.slice(call.start,call.end),'example');examples++;
          }
        }
      }
      for(const text of tests){roundTrip(text,'expression');extra++}
    }
    return {calls,examples,extra,errors};
  });
  console.log('Language round trips',JSON.stringify(stats));
  assert.deepEqual(stats.errors,[]);assert.equal(stats.calls,538*7*3);
  // Independent user inputs also exercise names with another meaning
  // in English. A reversible pair of bad mappings can pass a round trip.
  for(const [language,text,standard,result] of [
    ['es','=SI(VERDADERO;REDONDEAR(SUMA(1,25;2,5);1);0)','=IF(TRUE,ROUND(SUM(1.25,2.5),1),0)','3.8'],
    ['fr','=SI(VRAI;ARRONDI(SOMME(1,25;2,5);1);0)','=IF(TRUE,ROUND(SUM(1.25,2.5),1),0)','3.8'],
    ['de','=WENN(WAHR;RUNDEN(SUMME(1,25;2,5);1);0)','=IF(TRUE,ROUND(SUM(1.25,2.5),1),0)','3.8'],
    ['it','=SE(VERO;ARROTONDA(SOMMA(1,25;2,5);1);0)','=IF(TRUE,ROUND(SUM(1.25,2.5),1),0)','3.8'],
    ['pt','=SE(VERDADEIRO;ARRED(SOMA(1,25;2,5);1);0)','=IF(TRUE,ROUND(SUM(1.25,2.5),1),0)','3.8'],
    ['nl','=ALS(WAAR;AFRONDEN(SOM(1,25;2,5);1);0)','=IF(TRUE,ROUND(SUM(1.25,2.5),1),0)','3.8'],
    ['pt','=MÉDIA(1,25;1,5)','=AVERAGE(1.25,1.5)','1.375'],
    ['es','=CONV.DECIMAL("ff";16)','=DECIMAL("ff",16)','255'],
    ['es','=DECIMAL(12,5;1)','=FIXED(12.5,1)','12.5'],
    ['fr','=SUPPRESPACE("  Prix   net ")','=TRIM("  Prix   net ")','Prix net'],
    ['fr','=TRIM({-100;125};0,1;0,1)','=MIRR({-100;125},0.1,0.1)','0.25'],
    ['es','=LET(suma;LAMBDA(n;n+1);suma(3)+SUM(,5;1,25))','=LET(suma,LAMBDA(n,n+1),suma(3)+SUM(.5,1.25))','5.75']
  ]){
    const actual=await run(([formulaLanguage,text])=>{
      loadBook({name:'Input',index:0,formulaLanguage,formulaSyntax:'decimalComma',sheets:[sheet('Local')]});
      writeCells(()=>set(0,0,typedEntry(text,0,0)));
      return [raw(0,0),valueAt(0,0),displayedSource(0,0)];
    },[language,text]);
    assert.deepEqual(actual,[standard,result,text],language+' '+text+' → '+JSON.stringify(actual));
  }
  const exact=(root,name)=>root.getByRole('button',{name,exact:true});
  const dialog=p.getByRole('dialog',{name:'Formula language'});
  const language=dialog.getByLabel('Function names');
  const syntax=dialog.getByLabel('Formula separators');
  const sample=dialog.getByLabel('English formula',{exact:true}),translated=dialog.getByLabel('Local formula',{exact:true});
  const bar=()=>p.inputValue('#formula');
  const values=ids=>run(ids=>ids.split(' ').map(id=>valueAt(...position(id))),ids);
  const formula=address=>run(v=>raw(...position(v)),address);
  const shot=name=>process.env.SHOTS&&process.env.AUDIT_OUT?p.screenshot({path:process.env.AUDIT_OUT+'/language-'+name+'.png'}):null;
  const apply=async()=>{await exact(dialog,'Apply settings').click();await dialog.waitFor({state:'hidden'})};
  async function type(address,text){
    await go(address);await p.keyboard.type(text);await press('Enter');
  }
  await run(()=>{
    const tab=sheet('Sales',[
      ['Item','Amount','Rounded','Formula'],
      ['Ticket','10.25','=ROUND(SUM(B2:B4),1)','=FORMULATEXT(C2)'],
      ['Pass','2.5'],['Card','4.5']
    ]);
    loadBook({name:'Languages',index:0,sheets:[tab,sheet("Venue, 1.5's",[['100.5']])]});
  });
  await go('C2');await menu('View','Formula language…');
  assert.equal(await sample.inputValue(),'=ROUND(SUM(B2:B4),1)');
  await language.selectOption('es');
  assert.equal(await translated.inputValue(),'=REDONDEAR(SUMA(B2:B4),1)');
  await syntax.selectOption('decimalComma');
  assert.equal(await translated.inputValue(),'=REDONDEAR(SUMA(B2:B4);1)');
  await translated.fill('=SI.ERROR(BUSCARX("Pass";A2:A4;B2:B4)+0,25;"Búsqueda, 2.0")');
  assert.equal(await sample.inputValue(),'=IFERROR(XLOOKUP("Pass",A2:A4,B2:B4)+0.25,"Búsqueda, 2.0")');
  await shot('translator');
  for(const [locale,name] of Object.entries({fr:'RECHERCHEX',de:'XVERWEIS',pt:'PROCX',it:'CERCA.X',nl:'X.ZOEKEN',es:'BUSCARX'})){
    await language.selectOption(locale);assert((await translated.inputValue()).includes(name+'('));
  }
  await p.setViewportSize({width:390,height:844});await shot('phone');
  assert(await dialog.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await p.setViewportSize({width:1320,height:884});await apply();
  assert.equal(await bar(),'=REDONDEAR(SUMA(B2:B4);1)');
  assert.deepEqual(await values('C2 D2'),['17.3','=REDONDEAR(SUMA(B2:B4);1)']);
  await press('Control+z');assert.equal(await bar(),'=ROUND(SUM(B2:B4),1)');
  await press('Control+y');assert.equal(await bar(),'=REDONDEAR(SUMA(B2:B4);1)');
  await type('C3','=SI.ERROR(BUSCARX("Pass";A2:A4;B2:B4)+0,25;"n/a")');
  await type('C4','=SUMA({1,5\\2;3\\4,25})');
  await type('C5','=SI(Y(VERDADERO;NO(FALSO));PROMEDIO(B2:B4);0)');
  assert.deepEqual(await values('C3 C4 C5'),['2.75','10.75','5.75']);
  assert.equal(await formula('C3'),'=IFERROR(XLOOKUP("Pass",A2:A4,B2:B4)+0.25,"n/a")');
  assert.equal(await formula('C4'),'=SUM({1.5,2;3,4.25})');
  await go('C6');await p.keyboard.type('=PROMED');
  await exact(p.locator('#suggestions'),'PROMEDIO').waitFor();await press('Tab');
  assert.equal(await bar(),'=PROMEDIO(');
  await p.locator('#cell-B2').dragTo(p.locator('#cell-B4'));
  await p.keyboard.type(';2,75');await shot('hint');
  assert.match(await p.locator('#argument').textContent(),/PROMEDIO\(.*;/);
  await p.keyboard.type(')');await press('Enter');
  assert.equal(await formula('C6'),'=AVERAGE(B2:B4,2.75)');
  await go('C7');await press('Shift+F3');await p.fill('#functionQuery','BUSCARX');
  await shot('library');await press('Enter');
  const args=p.locator('.argument-panel');
  assert.equal(await args.locator('.arg-intro strong').textContent(),'BUSCARX');
  for(const [i,v] of ['"Pass"','A2:A4','B2:B4'].entries())await args.locator('.arg-row textarea').nth(i).fill(v);
  await args.locator('.arg-result:not([aria-busy])').waitFor();
  assert.match(await args.locator('.arg-result').textContent(),/2[.,]5/);
  await shot('arguments');await exact(args,'Apply formula').click();
  assert.equal(await formula('C7'),'=XLOOKUP("Pass",A2:A4,B2:B4)');
  await go('C7');await press('Shift+F3');
  assert.equal(await args.locator('.arg-row textarea').nth(1).inputValue(),'A2:A4');
  await press('Escape');await menu('View','Use R1C1 references');
  assert.equal(await bar(),'=BUSCARX("Pass";R[-5]C[-2]:R[-3]C[-2];R[-5]C[-1]:R[-3]C[-1])');
  await type('R8C3','=SUMA(R[-6]C[-1];1,5)');
  assert.equal(await formula('C8'),'=SUM(B2,1.5)');
  await menu('View','Use A1 references');
  await type('C9',"=SUMA('Venue, 1.5''s'!A1;0,5)");
  assert.deepEqual(await values('C6 C7 C8 C9'),['5','2.5','11.75','101']);
  await go('C2');await menu('View','Show formulas');
  assert.equal(await p.locator('#cell-C2 span').first().textContent(),'=REDONDEAR(SUMA(B2:B4);1)');
  await menu('View','Show results');
  await type('B11','1.234,75');await type('B12','3,5%');await type('B13',"'2,50");
  await run(()=>change(()=>{current().styles.B11={numFmt:'#,##0.00'};current().styles.B14={numFmt:'@'};
    current().styles.B15={numFmt:'dd.mm.yyyy'};set(1,14,'45305')}));
  await type('B14','1,25');
  await go('B11');assert.equal(await bar(),'1234,75');
  const shown=address=>p.locator('#cell-'+address+' span').first().textContent();
  assert.equal(await shown('B11'),'1.234,75');
  assert.equal(await shown('B12'),'3,5%');
  assert.equal(await shown('B13'),'2,50');
  assert.equal(await shown('B14'),'1,25');
  assert.equal(await shown('B15'),'14.01.2024');
  assert.deepEqual(await run(()=>[numberAt(1,10),numberAt(1,11),numberAt(1,12),numberAt(1,13)]),[1234.75,.035,null,null]);
  await go('D11');await menu('Formulas');await exact(p.locator('#library'),'New function…').click();
  const panel=p.locator('.panel[open]').last();
  const field=name=>panel.getByLabel(name,{exact:true});
  await field('Name').fill('TOTAL_IVA');await field('Parameters').fill('valor; tasa');
  await field('Formula').fill('=REDONDEAR(valor*(1+tasa);2)');await exact(panel,'Save').click();
  await type('D11','=TOTAL_IVA(50;0,16)');assert.equal(await formula('D11'),'=TOTAL_IVA(50,0.16)');
  assert.deepEqual(await values('D11'),['58']);
  await go('D12:D14');await menu('Data','Data validation…');
  await field('Validation type').selectOption('custom');await field('Validation formula').fill('=Y(D12>=1,25;D12<8)');
  await exact(panel,'Add rule').click();
  await type('D12','2,75');await type('D13','9,5');
  assert.deepEqual(await values('D12 D13'),['2.75','']);
  await go('D12:D14');await run(()=>conditionalPanel());await field('Condition').selectOption('Formula');
  await field('Value').fill('=Y(D12>2,25;ESNUMERO(D12))');await exact(panel,'Add rule').click();
  const shaded=()=>p.locator('#cell-D12').evaluate(el=>el.style.backgroundColor);
  assert.equal(await shaded(),'rgb(206, 239, 226)');
  await run(()=>{
    change(()=>{set(5,0,'Qty');set(6,0,'Cost');set(5,1,'5');set(5,2,'10')});
    createTable([5,0,6,2],'Lines');calculatedColumnPanel(tableAt(6,1),6);
  });
  await field('Column formula').fill('=REDONDEAR([@Qty]*1,5;1)');await exact(panel,'Fill column').click();
  assert.deepEqual(await values('G2 G3'),['7.5','15']);
  await go('G3');assert.equal(await bar(),'=REDONDEAR([@Qty]*1,5;1)');
  await shot('sheet');
  await run(()=>loadBook(JSON.parse(serializeBook())));
  await go('C4');assert.equal(await bar(),'=SUMA({1,5\\2;3\\4,25})');
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Languages.xlsx',file);
  const xml=strFromU8(unzipSync(file)['xl/worksheets/sheet1.xml']);
  assert(xml.includes('ROUND(SUM(B2:B4),1)')&&xml.includes('SUM({1.5,2;3,4.25})'));
  assert(xml.includes('_xlfn.XLOOKUP(')&&!xml.includes('BUSCARX('));
  await openFile('Languages.xlsx',file);await p.waitForFunction(()=>book.name==='Languages');
  await go('C4');assert.equal(await bar(),'=SUM({1.5,2;3,4.25})');
  assert.deepEqual(await values('C2 C3 C4 C6 C7 C9'),['17.3','2.75','10.75','5','2.5','101']);
  assert.deepEqual(await values('D11 D12 G2 G3'),['58','2.75','7.5','15']);
  assert.equal(await shaded(),'rgb(206, 239, 226)');
  await type('D13','0.75');assert.equal(await formula('D13'),'');
  await type('D13','7.75');assert.equal(await formula('D13'),'7.75');
});

'use strict';
// A minimal OOXML input. The cell records deliberately supply no number
// format or protection of their own. Two parent styles differ only in
// their protection child. One pair of definitions is identical.
module.exports=function inherited({zipSync,strToU8},n=5){
  const x='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const types='application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const relationships=records=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    records.map(([kind,file],i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+rel+'/'+kind+'" Target="'+file+'"/>').join('')+
    '</Relationships>';
  const xml={
    '[Content_Types].xml':'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
      '<Default Extension="xml" ContentType="application/xml"/>'+
      '<Override PartName="/xl/workbook.xml" ContentType="'+types+'sheet.main+xml"/>'+
      '<Override PartName="/xl/styles.xml" ContentType="'+types+'styles+xml"/>'+
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="'+types+'worksheet+xml"/></Types>',
    '_rels/.rels':relationships([['officeDocument','xl/workbook.xml']]),
    'xl/_rels/workbook.xml.rels':relationships([['worksheet','worksheets/sheet1.xml'],['styles','styles.xml']]),
    'xl/workbook.xml':'<workbook xmlns="'+x+'" xmlns:r="'+rel+'"><sheets><sheet name="Proof" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/styles.xml':'<styleSheet xmlns="'+x+'"><numFmts count="1"><numFmt numFmtId="164" formatCode=";;;"/></numFmts>'+
      '<fonts count="1"><font><name val="Arial"/></font></fonts>'+
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'+
      '<borders count="1"><border/></borders><cellStyleXfs count="6">'+
      '<xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="2"/>'+
      '<xf applyProtection="1"><protection hidden="1"/></xf>'+
      '<xf applyProtection="1"><protection hidden="0" locked="0"/></xf>'+
      '<xf numFmtId="2"/></cellStyleXfs>'+
      '<cellXfs count="6">'+[0,1,2,3,4,5].map(id=>'<xf xfId="'+id+'"/>').join('')+'</cellXfs>'+
      '<cellStyles count="6"><cellStyle name="Normal" xfId="0" builtinId="0"/>'+
      ['Masked','Amount','Private','Input','Same amount'].map((name,i)=>'<cellStyle name="'+name+'" xfId="'+(i+1)+'"/>').join('')+
      '</cellStyles></styleSheet>',
    'xl/worksheets/sheet1.xml':'<worksheet xmlns="'+x+'"><sheetData><row r="1">'+
      '<c r="A1" s="1"><v>'+n+'</v></c><c r="B1" s="2"><f>A1*3</f><v>'+(n*3)+'</v></c>'+
      '<c r="C1" s="3"><f>91237+A1</f><v>'+(91237+n)+'</v></c>'+
      '<c r="D1" s="4"><v>7</v></c><c r="E1" s="5"><v>2</v></c>'+
      '</row></sheetData><sheetProtection sheet="1"/></worksheet>'
  };
  return Buffer.from(zipSync(Object.fromEntries(Object.entries(xml).map(([path,text])=>[path,strToU8(text)]))));
};

'use strict';
// Compare DrawingML and ChartEx ranges, underlying cell results, marks and
// settings before and after a real XLSX export. No visual golden files.
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.CHART_FILES||path.join(root,'benchmarks/.out/charts'));
const examples=[
  ['test3DAreaChartZAxis','3f40dc9e8f0a91c65e6b07c662fe06a6d68d639d5dc3051bda8fef46b15ceb2a',['area3D'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/test3DAreaChartZAxis.xlsx'],
  ['SimpleHistogram','dfe40e742cf92aad408273d17bb0733e1571c309678ec3a3148e10e45a946e56',['histogram'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/SimpleHistogram.xlsx'],
  ['box-whisker-gapwidth','e128108b5957cd17f1d6f3a5bfdf4e4e83e3cb70095b19604487b9197248273f',['boxWhisker','boxWhisker'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/box-whisker-gapwidth.xlsx'],
  ['boxWhisker','7c725dda9da6f571ea58824f603bf6eff7bc6c49d122ac4322cc0d6129fa7f92',['boxWhisker'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/boxWhisker.xlsx'],
  ['color_funnel','146266cbba8dd47199b8d0119b8d5b6dcc0a6b761c20cc4f47932c43cb971c1a',['funnel'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/color_funnel.xlsx'],
  ['funnel-label-options','479745fef9364b3755c37fdb13b7f75a0dd3f22390f4a29b9af9a4afcf2e71d3',['funnel'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/funnel-label-options.xlsx'],
  ['funnel1','d3dbb6c78a650d51d2d42e1c1daed23e84be58d0193134e51898a5485e38adf5',['funnel'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/funnel1.xlsx'],
  ['pareto-gapwidth','9835a85a0003b0e74a1c1c2a6044a1297c9695c33ecc09f2edac4daf1be767d4',['pareto'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/pareto-gapwidth.xlsx'],
  ['paretoLine','46f96c30f6de3a0bcd8a990d950854bc696aec5a7d2c1c4d051836b4f9c733ac',['pareto'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/paretoLine.xlsx'],
  ['paretoline-test','844e01282580ebf1ad68056c0e9ac4218261fccf00db0aa877c4ec52fb07b741',['pareto'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/paretoline-test.xlsx'],
  ['sunburst','8baf66751b6afa7b28f7e9fbc35ea5d9f7ce39d33c8840d9a67cf21a92dadfa4',['sunburst'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/sunburst.xlsx'],
  ['tdf163727_histogram_roundtrip_multi_chart','204111ed368f1f3922705c0a8c1176069ccaa888e9324b52e1608d5be6a4c309',['histogram','histogram','histogram'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/tdf163727_histogram_roundtrip_multi_chart.xlsx'],
  ['tdf163727_histogram_underflow_overflow','eae06f9cf985eb1c3e6bc70fbc1aef1fc4d012ec6a3de0f9a272c310d0a393c3',['histogram'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/tdf163727_histogram_underflow_overflow.xlsx'],
  ['treemap','2f08a53fb19ddd8468ec5b52d8428503f0ede06dfb9afc3c4cd02d7cfe2be3eb',['treemap'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/treemap.xlsx'],
  ['waterfall','f23626e52b75c7e57a6b3a6c69361bdacdbf2648a77c198963daacc4cba2e660',['waterfall'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/waterfall.xlsx'],
  ['waterfall2','33a8b7b438870cdfe4296c34d2c6af7780ff7fa70f3502f86ce51cb0b54fa851',['waterfall'],
    'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/chart2/qa/extras/data/xlsx/waterfall2.xlsx'],
  ['Excel_Charts','8d19b02aa06e84e42cee976aa81cd7051e09aedde810bf820f97a833aa0960bf',['pareto','waterfall',
    'column','column','line','line3D','area3D','pie','doughnut','scatter','bubble','bubble'],
    'sivasenthilvignesh/Excel-Charts-Collection/bccae3dddd0b5c4485730589cb1a0bbcba845582/Excel_Charts.xlsx'],
  ['flint-excel-gallery','31e457842b685df257f90825fc42d086d2756244875791e9c842144817099aef',['boxWhisker','treemap','sunburst','funnel',
    'scatter','bubble','bar','column','stack','column','column','line','line','line','scatter','pie','doughnut',
    'bar','area','stackedArea','line','column','stock','bar','radar','stackedBar','column','line','column'],
    'microsoft/flint-chart/9d795c4aa9eb05796b392ae4af8fbdc12b072788/site/public/excel/flint-excel-gallery.xlsx'],
];
const get=name=>download('https://raw.githubusercontent.com/'+examples.find(row=>row[0]===name)[3]);
async function check({encoded,name,verbose}){
  function inspect(bytes){
    const w=fromExcel(bytes,'Excel charts');
    loadBook(w);
    const result=[];
    for(const s of book.sheets)for(const p of s.plots||[]){
      const data=plotData(s,p,true),svg=plotSVG(p,data);
      const marks=modernPlot(p)?svg.querySelectorAll('.waterfall-column,.histogram-bin,.quartile-box,.funnel-step,.treemap-cell,.sunburst-segment').length:svg.querySelectorAll('title').length;
      if(!marks||/NaN|undefined|Infinity/.test(svg.outerHTML))throw Error('Failed to draw '+p.kind);
      const m=p.modern||{},numeric=arr=>arr?.map(v=>v==null?v:+v.toPrecision(11));
      const series=data.series.map(g=>[g.name,g.range,g.header,numeric(g.data),g.xRange,numeric(g.xData),g.sizeRange,numeric(g.sizes)]);
      const settings=[m.mode,m.width,m.count,m.closed,m.underflow,m.overflow,m.totals,m.connectors,
        m.quartile,m.meanMarker,m.meanLine,m.inner,m.outliers,m.labelCategory,m.labelValue,
        m.parent,m.gap,m.colors,p.connect,p.markers,p.view,p.angle,p.hole];
      result.push({type:p.kind,marks,series,settings,extended:modernPlot(p),labelsRange:data.category,coordinates:numeric(data.xData),source:[s.name,p.sheet,p.category,p.header,p.byRow,plotRange(p),p.fields],
        text:[p.title,p.legend,p.labels,p.xTitle,p.yTitle],categories:data.categories,labels:data.paths});
    }
    return result;
  }
  const original=inspect(fromBase64(encoded)),written=excelBytes(),files=unpackWorkbook(written);
  const fallback=Object.keys(files).filter(path=>/^xl\/media\/chartPreview\d+\.png$/.test(path)&&files[path].length>2048).length;
  const chartParts=Object.keys(files).filter(path=>/^xl\/charts\/chartEx\d+\.xml$/.test(path)).length;
  const standard=Object.keys(files).filter(path=>/^xl\/charts\/chart\d+\.xml$/.test(path)).length;
  const restored=inspect(written),issues=[];
  for(const [i,source] of original.entries()){
    const changed=Object.keys(source).filter(k=>JSON.stringify(source[k])!==JSON.stringify(restored[i]?.[k]));
    if(changed.length)issues.push([i,source.type,changed]);
  }
  return {cases:original.length,matched:original.length-issues.length,restored:restored.length,chartParts,standard,fallback,
    types:original.map(c=>c.type).sort(),points:original.reduce((n,row)=>n+row.series.reduce((s,g)=>s+g[3].length,0),0),
    stable:restored.length===original.length&&original.length===standard+chartParts&&original.filter(c=>c.extended).length===fallback&&fallback===chartParts,
    issues:verbose?issues:[]};
}
function verify(name,{issues,...r},expected){
  console.log(name,r.matched+'/'+expected.length,r.points+' points',r.fallback+' fallbacks',issues.length?issues:'');
  assert.deepEqual(r.types,[...expected].sort());
  return r;
}
if(require.main===module)runExamples({suite:'charts',folder,examples,get,check,verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};

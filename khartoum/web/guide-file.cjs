'use strict';
const {execFileSync}=require('node:child_process');
const {fileURLToPath}=require('node:url');
const path=require('node:path');

module.exports=function guideFile(file,folder,tour='ask'){
  const [packaged,name,source]={
    ask:[process.env.KH_GUIDE,'Ask','Matinee'],
    changes:[process.env.KH_CHANGES,'Changes','Matinee-Revised'],
    encore:[process.env.KH_ENCORE,'Encore','Encore'],
    target:[process.env.KH_TARGET,'Target','Encore'],
    nightfall:[process.env.KH_NIGHTFALL,'Nightfall','Nightfall'],
    spills:[process.env.KH_SPILLS,'Spills','Standby'],
    investigate:[process.env.KH_INVESTIGATE,'Investigate','Intermission'],
    issues:[process.env.KH_ISSUES,'Issues','Intermission'],
    history:[process.env.KH_HISTORY,'History','Encore-Earlier'],
    range:[process.env.KH_RANGE,'Range','Encore'],
    precision:[process.env.KH_PRECISION,'Precision','Penny'],
    rounding:[process.env.KH_PENNY,'Penny','Penny'],
    sources:[process.env.KH_MARQUEE,'Marquee','Marquee']
  }[tour];
  if(packaged)return packaged;
  const dest=path.join(folder,'Khartoum-'+name+'.html');
  const sample=source+(tour==='sources'?'.xlsx':'.khartoum');
  execFileSync('python3',['-c',
    'import sys\nfrom pathlib import Path\n'+
    'sys.path.insert(0, str(Path("../../scripts").resolve()))\nfrom package_agent import portable_example as embed\n'+
    'Path(sys.argv[2]).write_bytes(embed(Path(sys.argv[1]).read_bytes(),Path(sys.argv[3]).read_bytes(),sys.argv[4]))',
    fileURLToPath(file),dest,path.join(__dirname,'../examples',sample),tour],{cwd:__dirname});
  return dest;
};

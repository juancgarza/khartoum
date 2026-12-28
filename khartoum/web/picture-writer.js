"use strict";
// Excel shares a package-wide media store. Multiple cells, formula results,
// and drawing anchors can all reference the same bytes.
const nsRichData='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
// MS-XLSX rich value errors use zero-based codes for the modern tags.
// Store a traditional #VALUE! fallback for readers without rich values.
const richErrorNames=[,,,,,,,,'#SPILL!','#CONNECT!','#BLOCKED!','#UNKNOWN!','#FIELD!','#CALC!','#BUSY!'];
const richErrorTypes=new Map(richErrorNames.flatMap((name,id)=>[[name,id]]));
function picturePackage(files,types){
  const rows=[],targets=new Map(),indexes=new Map();
  function media(key){
    if(!targets.has(key)){
      const asset=assetByKey(key);
      if(!asset)throw Error('Missing picture in workbook.');
      const ext=pictureExtensions[asset.type],path='xl/media/image'+(targets.size+1)+'.'+ext;
      files[path]=fromBase64(asset.data);
      xmlChild(types.documentElement,'Override',{PartName:'/'+path,ContentType:'image/'+asset.type});
      targets.set(key,'../'+path.slice(3));
    }
    return targets.get(key);
  }
  function record(c,computed,formula,valuesOnly){
    const {key,source,sizing,height,width}=computed.rich.picture;
    const online=!valuesOnly&&!!source;
    const row={key,alt:computed.text,source:online?source:'',sizing,height,width,origin:formula?online?1:4:5};
    store(c,row);
  }
  function error(c,text,blocked,x,y){
    // Excel clips the displayed spill outline to the grid. An oversized
    // result at the edge is distinct from a cell occupying its destination.
    const edge=blocked&&(x+blocked[0]>maxCols||y+blocked[1]>maxRows);
    const extent=edge?[Math.min(maxCols-x,blocked[0]),Math.min(maxRows-y,blocked[1])]:blocked;
    store(c,{error:richErrorTypes.get(text),blocked:extent,edge});
  }
  function store(c,row){
    const signature=JSON.stringify(row);
    if(!indexes.has(signature)){
      rows.push(row);indexes.set(signature,rows.length);
    }
    c.setAttribute('vm',indexes.get(signature));
    c.setAttribute('t','e');
    xmlChild(c,'v',{},'#VALUE!');
  }
  return {media,record,error,rows};
}
function writeWorksheetMetadata(files,types,rels,spills,count){
  const doc=newDocument('metadata'),root=doc.documentElement;
  const n=Number(spills)+Number(!!count);
  const collection=xmlChild(root,'metadataTypes',{count:n});
  const options={minSupportedVersion:120000,copy:1,pasteAll:1,pasteValues:1,merge:1,
    splitFirst:1,rowColShift:1,clearFormats:1,clearComments:1,assign:1,coerce:1};
  const extension=(future,uri)=>xmlChild(xmlChild(xmlChild(future,'bk'),'extLst'),'ext',{uri});
  if(spills){
    xmlChild(collection,'metadataType',{name:'XLDAPR',...options,cellMeta:1});
    const future=xmlChild(root,'futureMetadata',{name:'XLDAPR',count:1});
    const ext=extension(future,'{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}');
    const props=doc.createElementNS('http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray','xda:dynamicArrayProperties');
    props.setAttribute('fDynamic','1');props.setAttribute('fCollapsed','0');ext.append(props);
  }
  if(count){
    xmlChild(collection,'metadataType',{name:'XLRICHVALUE',...options});
    const future=xmlChild(root,'futureMetadata',{name:'XLRICHVALUE',count});
    for(let i=0;i<count;i++){
      const ext=extension(future,'{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}');
      const rv=doc.createElementNS(nsRichData,'xlrd:rvb');
      rv.setAttribute('i',i);ext.append(rv);
    }
  }
  if(spills)xmlChild(xmlChild(xmlChild(root,'cellMetadata',{count:1}),'bk'),'rc',{t:1,v:0});
  if(count){
    const meta=xmlChild(root,'valueMetadata',{count});
    for(let i=0;i<count;i++)xmlChild(xmlChild(meta,'bk'),'rc',{t:n,v:i});
  }
  savePart(files,'xl/metadata.xml',doc);
  contentType(types,'xl/metadata.xml','spreadsheetml.sheetMetadata');
  addRelationship({rels},'sheetMetadata','metadata.xml');
}
function writePictureParts(files,types,rels,pictures){
  const {rows,media}=pictures;
  function part(type,name,doc,year='2017/06',relationships){
    const path='xl/richData/'+name+'.xml';
    const rel=rels.documentElement;
    xmlChild(rel,'Relationship',{Id:'kh'+(rel.childElementCount+1),
      Type:'http://schemas.microsoft.com/office/'+year+'/relationships/'+type,Target:path.slice(3)});
    xmlChild(types.documentElement,'Override',{PartName:'/'+path,ContentType:'application/vnd.ms-excel.'+type.toLowerCase()+'+xml'});
    savePart(files,path,doc);
    if(relationships)savePart(files,relFile(path),relationships);
  }
  const local=newDocument('richValueRels','http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel');
  const web=newDocument('webImagesSrd','http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage');
  const localRels=newDocument('Relationships',nsPackage),webRels=newDocument('Relationships',nsPackage);
  const urls=new Map(),assets=new Map(),structures=new Map();
  function link(source,key){
    if(!source){
      if(!assets.has(key)){
        const id=addRelationship({rels:localRels},'image',media(key));
        xmlChild(local.documentElement,'rel',{'r:id':id});
        assets.set(key,assets.size);
      }
      return assets.get(key);
    }
    if(!urls.has(source)){
      const target=xmlChild(web.documentElement,'webImageSrd');
      xmlChild(target,'address',{'r:id':addRelationship({rels:webRels},'hyperlink',source,true)});
      xmlChild(target,'blip',{'r:id':addRelationship({rels:webRels},'image',media(key))});
      urls.set(source,urls.size);
    }
    return urls.get(source);
  }
  const defs=newDocument('rvStructures',nsRichData),data=newDocument('rvData',nsRichData);
  data.documentElement.setAttribute('count',rows.length);
  function pictureFields({key,source,sizing,height,width,alt,origin}){
    const id=link(source,key);
    const fields=[[source?'WebImageIdentifier':'_rvRel:LocalImageIdentifier','i',id],['CalcOrigin','i',origin]];
    if(source){
      fields.push(['ComputedImage','b',0],['ImageSizing','i',sizing]);
      if(sizing===3)fields.push(['ImageHeight','d',height],['ImageWidth','d',width]);
    }
    fields.push(['Text','s',escapeExcelText(alt)]);
    return fields;
  }
  function errorFields({error,blocked,edge}){
    const fields=[['errorType','i',error]];
    if(error===8){
      if(blocked)fields.push(['subType','i',edge?3:1],['colOffset','i',blocked[0]-1],['rwOffset','i',blocked[1]-1]);
      else fields.push(['propagated','b',1]);
    }
    return fields;
  }
  for(const row of rows){
    const fields=row.error!=null?errorFields(row):pictureFields(row);
    const t=row.error!=null?'_error':row.source?'_webimage':'_localImage';
    const signature=fields.map(([name])=>name).join(',');
    if(!structures.has(signature)){
      const s=xmlChild(defs.documentElement,'s',{t});
      for(const [n,t] of fields)xmlChild(s,'k',{n,t});
      structures.set(signature,structures.size);
    }
    const record=xmlChild(data.documentElement,'rv',{s:structures.get(signature)});
    for(const [,,v] of fields)xmlChild(record,'v',{},v);
  }
  defs.documentElement.setAttribute('count',structures.size);
  const info=newDocument('rvTypesInfo','http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2');
  const flags=xmlChild(xmlChild(info.documentElement,'global'),'keyFlags');
  for(const name of ['_Self','_DisplayString','_Flags','_Format','_SubLabel','_Attribution','_Icon','_Display','_CanonicalPropertyNames','_ClassificationId']){
    const entry=xmlChild(flags,'key',{name});
    if(name==='_Self')xmlChild(entry,'flag',{name:'ExcludeFromFile',value:1});
    xmlChild(entry,'flag',{name:'ExcludeFromCalcComparison',value:1});
  }
  part('rdRichValue','rdrichvalue',data);
  part('rdRichValueStructure','rdrichvaluestructure',defs);
  part('rdRichValueTypes','rdRichValueTypes',info);
  if(assets.size)part('richValueRel','richValueRel',local,'2022/10',localRels);
  if(urls.size)part('rdRichValueWebImage','rdRichValueWebImage',web,'2020/07',webRels);
}

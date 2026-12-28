'use strict';
// MS-QDEFF §§2.1–2.6. Author a new local package for the selected
// workbook. Never read, copy or update a source file's trust settings,
// credentials, query caches or connection string.
function queryPackageStream(parts){
  const size=parts.reduce((sum,part)=>sum+4+part.length,4);
  const data=new Uint8Array(size),view=new DataView(data.buffer);
  let offset=4;
  for(const part of parts){
    view.setUint32(offset,part.length,true);data.set(part,offset+4);
    offset+=part.length+4;
  }
  return data;
}
function queryUtf8(text){return Codec.strToU8('\uFEFF'+text)}
function queryMetadata(records){
  const doc=newDocument('LocalPackageMetadataFile',null);
  const add=(node,name,value)=>{
    const child=doc.createElement(name);
    if(value!=null)child.textContent=value;
    node.append(child);return child;
  };
  const items=add(doc.documentElement,'Items');
  function item(type,path){
    const parent=add(items,'Item'),id=add(parent,'ItemLocation');
    add(id,'ItemType',type);add(id,'ItemPath',path);
    return add(parent,'StableEntries');
  }
  item('AllFormulas','');
  for(const {name,target} of records){
    const entries=item('Formula','Section1/'+encodeURIComponent(name));
    const details={QueryID:'s'+reviewId().slice(1,-1).toLowerCase(),ResultType:'sTable',
      IsPrivate:'l0',IsFunctionQuery:'l0',
      FillObjectType:target?'sTable':'sConnectionOnly',FillEnabled:target?'l1':'l0',FillToDataModelEnabled:'l0',AddedToDataModel:'l0'};
    if(target){
      const {s,t}=target,[l,top,,last]=t.range;
      Object.assign(details,{FillTarget:'s'+t.name,FillTargetNameCustomized:t.name===name?'l0':'l1',
        RecoveryTargetSheet:'s'+s.name,RecoveryTargetColumn:'l'+(l+1),RecoveryTargetRow:'l'+(top+1),
        FillCount:'l'+(last-top),FilledCompleteResultToWorksheet:'l1',FillStatus:'sComplete',FillErrorCount:'l0'});
    }
    for(const [key,value] of Object.entries(details)){
      const entry=add(entries,'Entry');entry.setAttribute('Type',key);entry.setAttribute('Value',value);
    }
  }
  return queryUtf8('<?xml version="1.0" encoding="utf-8"?>'+new XMLSerializer().serializeToString(doc));
}
function powerQueryMashup(config){
  const xml='<?xml version="1.0" encoding="utf-8"?>';
  const section=Codec.strToU8(config.section);
  if(section.length>1048576)throw Error('Keep the generated Power Query section below 1 MiB.');
  const parts=Codec.zipSync({
    'Config/Package.xml':queryUtf8(xml+'<Package><Version>2.100.0.0</Version><MinVersion>1.5.3296.0</MinVersion><Culture>en-US</Culture></Package>'),
    '[Content_Types].xml':queryUtf8(xml+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
      '<Default Extension="xml" ContentType="text/xml"/><Default Extension="m" ContentType="application/x-ms-m"/></Types>'),
    'Formulas/Section1.m':section
  },{level:5});
  const permissions=queryUtf8(xml+'<PermissionList xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'+
    '<CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled>'+
    '<WorkbookGroupType xsi:nil="true"/></PermissionList>');
  const meta=queryPackageStream([queryMetadata(config.records),Codec.zipSync({})]);
  // A new file has no user-granted permissions. Use the standard
  // untrusted-document representation and Excel's privacy defaults.
  const stream=queryPackageStream([parts,permissions,meta,Uint8Array.of(0)]);
  const text='\uFEFF<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="'+queryMashupNS+'">'+toBase64(stream)+'</DataMashup>';
  if(text.length>1048576)throw Error('The query package is larger than 2 MiB. Export fewer queries.');
  const data=new Uint8Array(text.length*2);
  for(let i=0;i<text.length;i++){
    const unit=text.charCodeAt(i);
    data[i*2]=unit;data[i*2+1]=unit>>>8;
  }
  return data;
}
function writePowerQueryParts(files,types,rels,config){
  let n=1;
  while(files['customXml/item'+n+'.xml'])n++;
  const part='customXml/item'+n+'.xml',properties='customXml/itemProps'+n+'.xml';
  files[part]=powerQueryMashup(config);
  const ns='http://schemas.openxmlformats.org/officeDocument/2006/customXml';
  const props=newDocument('ds:datastoreItem',ns),root=props.documentElement;
  root.setAttributeNS(ns,'ds:itemID',reviewId());
  xmlChild(xmlChild(root,'ds:schemaRefs'),'ds:schemaRef').setAttributeNS(ns,'ds:uri',queryMashupNS);
  const links=newDocument('Relationships',nsPackage);
  addRelationship({rels:links},'customXmlProps',properties.slice('customXml/'.length));
  contentType(types,properties,'customXmlProperties');
  savePart(files,properties,props);savePart(files,relFile(part),links);
  addRelationship({rels},'customXml','../'+part);
  const connections=newDocument('connections');
  for(const {name,id,target} of config.records){
    const node=xmlChild(connections.documentElement,'connection',{
      id,name:'Query - '+name,type:5,refreshedVersion:target?5:0,background:0,
      refreshOnLoad:0,saveData:target?1:0,savePassword:0
    });
    // The only provider is Excel's workbook-local Mashup provider. Names
    // are validated before entry into the connection and identifier fields.
    xmlChild(node,'dbPr',{connection:'Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location='+name+';Extended Properties=""',
      command:'SELECT * FROM ['+name+']',commandType:2});
  }
  savePart(files,'xl/connections.xml',connections);
  contentType(types,'xl/connections.xml','spreadsheetml.connections');
  addRelationship({rels},'connections','connections.xml');
}
function writePowerQueryTable({files,types},root,path,record){
  const {id,target:{rangeName}}=record;
  root.setAttribute('tableType','queryTable');
  const columns=childrenNamed(child(root,'tableColumns'),'tableColumn');
  const doc=newDocument('queryTable'),query=doc.documentElement;
  for(const [name,value] of Object.entries({name:rangeName,connectionId:id,refreshOnLoad:0,backgroundRefresh:0,
    autoFormatId:0,adjustColumnWidth:0,preserveFormatting:1,applyNumberFormats:0,applyBorderFormats:0,
    applyFontFormats:0,applyPatternFormats:0,applyAlignmentFormats:0,applyWidthHeightFormats:0}))
    query.setAttribute(name,String(value));
  const refresh=xmlChild(query,'queryTableRefresh',{nextId:columns.length+1,preserveSortFilterLayout:1});
  const fields=xmlChild(refresh,'queryTableFields',{count:columns.length});
  columns.forEach((column,i)=>{
    const columnId=attr(column,'id');
    column.setAttribute('queryTableFieldId',String(i+1));
    column.setAttribute('uniqueName',columnId);
    xmlChild(fields,'queryTableField',{id:i+1,tableColumnId:columnId,name:attr(column,'name')});
  });
  const rels=newDocument('Relationships',nsPackage);
  const file='xl/queryTables/queryTable'+id+'.xml';
  addRelationship({rels},'queryTable','../'+file.slice(3));
  savePart(files,relFile(path),rels);
  contentType(types,file,'spreadsheetml.queryTable');
  savePart(files,file,doc);
}

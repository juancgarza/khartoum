"use strict";
const awsEncode=s=>encodeURIComponent(s).replace(/[!'()*]/g,c=>"%"+c.charCodeAt(0).toString(16).toUpperCase());
function objectPath(bucket,key=""){
  if(!/^[a-z0-9][a-z0-9.-]{1,61}[a-z0-9]$/.test(bucket))throw Error("Enter a valid bucket name.");
  if(key==="."||key==="..")throw Error("Use the SDK for a key consisting only of a dot segment.");
  // Encode the whole key as one segment, including slashes, so browsers do not
  // normalize user-controlled path components during fetch.
  return "/"+bucket+(key?"/"+awsEncode(key):"");
}
const s3Text=(node,name)=>node?.getElementsByTagName(name)[0]?.textContent??"";
const s3Rows=(node,name)=>Array.from(node.getElementsByTagName(name));
const asXml=text=>new DOMParser().parseFromString(text,"application/xml");
function hexDigest(bytes){return Array.from(new Uint8Array(bytes),n=>n.toString(16).padStart(2,"0")).join("")}
function s3Query(params){
  return Object.entries(params).filter(([,value])=>value!=null)
    .map(([key,val])=>[awsEncode(key),awsEncode(String(val))])
    .sort(([a],[b])=>a<b?-1:a>b?1:0).map(pair=>pair.join("=")).join("&");
}
async function requestSignature(method,path,params,body,headers,credentials,lifetime=0){
  const encoder=new TextEncoder(),subtle=crypto.subtle;
  const hash=async data=>hexDigest(await subtle.digest("SHA-256",data));
  async function sign(key,input){
    const k=await subtle.importKey("raw",key,{name:"HMAC",hash:"SHA-256"},false,["sign"]);
    return subtle.sign("HMAC",k,encoder.encode(input));
  }
  const data=body instanceof Blob?await body.arrayBuffer():typeof body==="string"?encoder.encode(body):body||new Uint8Array();
  const stamp=new Date().toISOString().replaceAll(/[:-]|\.\d{3}/g,""),date=stamp.slice(0,8);
  const digest=lifetime?"UNSIGNED-PAYLOAD":await hash(data);
  const scope=date+"/us-east-1/s3/aws4_request";
  if(!lifetime){
    headers.set("x-amz-content-sha256",digest);headers.set("x-amz-date",stamp);
  }
  const keys=["host",...headers.keys()].sort(),names=keys.join(";");
  const credential=credentials.id+"/"+scope;
  const query=s3Query(lifetime?{...params,"X-Amz-Algorithm":"AWS4-HMAC-SHA256",
    "X-Amz-Credential":credential,"X-Amz-Date":stamp,"X-Amz-Expires":lifetime,"X-Amz-SignedHeaders":names}:params);
  const fields=keys.map(k=>k+":"+(k==="host"?location.host:headers.get(k)).trim().replace(/\s+/g," ")+"\n");
  const canonical=[method,path,query,fields.join(""),names,digest].join("\n");
  const message=["AWS4-HMAC-SHA256",stamp,scope,await hash(encoder.encode(canonical))].join("\n");
  let k=encoder.encode("AWS4"+credentials.secret);
  for(const token of [date,"us-east-1","s3","aws4_request"])k=await sign(k,token);
  const signature=hexDigest(await sign(k,message));
  if(lifetime)return query+"&X-Amz-Signature="+signature;
  headers.set("authorization","AWS4-HMAC-SHA256 Credential="+credential+", SignedHeaders="+names+", Signature="+signature);
  return query;
}
async function s3Call(host,method,path="",params={},payload,extra={},binary=false){
  if(!vaultOrigin)throw Error("Open this workbook through Vault.");
  const uri="/s3"+path,headers=new Headers(extra);
  const query=host.credentials?await requestSignature(method,uri,params,payload,headers,host.credentials):s3Query(params);
  const response=await fetch(uri+(query?"?"+query:""),{method,body:payload,headers,cache:"no-store",redirect:"error",signal:host.signal});
  if(!response.ok){
    const parsed=asXml(await response.text());
    let message=s3Text(parsed,"Message")||"Vault returned HTTP "+response.status;
    if(response.status===403)message+=" Use the local credentials button to sign requests.";
    if(response.status===412)message="This object changed. Refresh the list before trying again.";
    const error=Error(message);
    error.status=response.status;
    error.s3Code=s3Text(parsed,"Code");
    error.code=response.status===403?"S3Auth":error.s3Code;
    throw error;
  }
  if(binary)return response;
  const text=await response.text();
  if(!text)return null;
  const doc=asXml(text);
  if(doc.querySelector("parsererror"))throw Error("Invalid object storage response.");
  return doc;
}
function s3Login(host,reload){
  const ui=studioDialog("Sign S3 requests");
  const id=textInput("Local access key"),secret=textInput("Local secret key","","password");
  id.autocomplete="off";secret.autocomplete="new-password";
  ui.content.append(element("p","","Use the local Vault keys set at launch. Keys stay in memory for this session and are never saved with the workbook."),
    labelled("Access key",[id]),labelled("Secret key",[secret]));
  ui.open("Connect",async()=>{
    if(!id.value||!secret.value)throw Error("Enter both local keys.");
    host.credentials={id:id.value,secret:secret.value};
    try{await reload()}catch(e){host.credentials=null;throw e}
    id.value="";secret.value="";
  },id);
}
async function temporaryObjectLink(host,bucket,key,version){
  const status=await vaultAPI("health",null,host.signal);
  if(!host.active())return;
  if(!status.signedS3||!host.credentials)throw Error("Temporary links require a Vault launched with S3 signing enabled.");
  const path="/s3"+objectPath(bucket,key);
  const ui=studioDialog("Temporary read link");
  const ttl=selectInput("Link lifetime",[[60,"1 minute"],[300,"5 minutes"],[900,"15 minutes"],[3600,"1 hour"],[86400,"1 day"]],300);
  const fixed=version&&version!=="null";
  const pin=checkBox("Pin this version",!!fixed);
  const info=element("p");
  const update=()=>{info.textContent=pin.el.checked?
    "The link keeps reading this version after the key changes. Removing the version disables the link.":
    "The link follows the latest contents of this key until it expires."};
  pin.el.onchange=update;update();
  ui.content.append(element("p","",bucket+"/"+key),labelled("Link lifetime",[ttl]));
  if(fixed)ui.content.append(pin.row);
  ui.content.append(info,element("p","","Anyone with the URL on this computer can read the object until expiry. Keep the link private."));
  let created=false;
  ui.open("Create link",async()=>{
    if(created)return;
    const seconds=Number(ttl.value),expires=new Date(Date.now()+seconds*1000);
    const query=await requestSignature("GET",path,{versionId:pin.el.checked?version:null},null,new Headers(),host.credentials,seconds);
    const field=copyValue("Local read link",location.origin+path+"?"+query,true);
    ui.content.replaceChildren(element("p","",key+(pin.el.checked?" · pinned version":" · latest version")),field,
      element("p","","Read access on this computer expires "+expires.toLocaleString()+". Closing this dialog does not revoke the link."));
    created=true;ui.ok.textContent="Done";
    ui.cancel.hidden=true;
    return false;
  },ttl);
}

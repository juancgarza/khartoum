"use strict";
// Resume is stateless on the browser side. The upload id, byte length,
// precondition and hash live with the pending upload in Vault.
const transferPartSize=8*1024*1024;
async function sha256Bytes(data){
  return new Uint8Array(await crypto.subtle.digest("SHA-256",data));
}
function transferInfo(metadata){
  const match=/^x-amz-meta-khartoum-upload: v1:(\d+):([01]):([a-f0-9]{64})$/m.exec(metadata);
  if(!match||+match[1]>67108864||+match[1]<=transferPartSize)return;
  return {size:+match[1],unique:match[2]==="1",hash:match[3]};
}
function transferManifest(parts){
  const xml=asXml('<CompleteMultipartUpload xmlns="http://s3.amazonaws.com/doc/2006-03-01/" />');
  for(const part of parts){
    const node=xmlChild(xml.documentElement,"Part");
    for(const [k,value] of Object.entries(part))xmlChild(node,k,{},value);
  }
  return new XMLSerializer().serializeToString(xml);
}
async function sendFile(host,bucket,job,progress){
  const {file,key,unique}=job,path=objectPath(bucket,key);
  const precondition=unique?{"If-None-Match":"*"}:{};
  const mime={"Content-Type":file.type||"application/octet-stream"};
  const s3=(method,params,body,headers,binary)=>s3Call(host,method,path,params,body,headers,binary);
  if(file.size>67108864)throw Error("Choose files up to 64 MiB each.");
  if(job.id&&file.size!==job.size)throw Error("Select the original file. Its size must match.");
  progress.update("Checking "+file.name,0);
  const digest=await sha256Bytes(await file.arrayBuffer());
  if(file.size<=transferPartSize){
    progress.update("Uploading "+file.name,0);
    await s3("PUT",{},file,{...mime,...precondition,"x-amz-checksum-sha256":toBase64(digest)});
    return true;
  }
  const hash=hexDigest(digest);
  if(job.id&&job.hash!==hash)throw Error("The selected file has different contents. Choose the original file to resume.");
  if(unique){
    let exists=true;
    try{await s3("HEAD",{})}catch(e){if(e.status!==404)throw e;exists=false}
    if(exists)throw Object.assign(Error("The destination already exists."),{status:412});
  }
  const known=new Map();
  if(job.id){
    const list=await s3("GET",{uploadId:job.id});
    for(const part of s3Rows(list,"Part"))known.set(+s3Text(part,"PartNumber"),part);
  }else{
    const init=await s3("POST",{uploads:""},undefined,{...mime,"x-amz-checksum-algorithm":"SHA256",
      "x-amz-meta-khartoum-upload":["v1",file.size,+unique,hash].join(":")});
    const id=s3Text(init,"UploadId");
    if(!id)throw Error("Missing multipart upload ID.");
    Object.assign(job,{id,size:file.size,hash});
  }
  const parts=[],total=Math.ceil(file.size/transferPartSize);
  for(let number=1;number<=total;number++){
    if(progress.paused)return false;
    const start=(number-1)*transferPartSize,chunk=file.slice(start,start+transferPartSize);
    const checksum=toBase64(await sha256Bytes(await chunk.arrayBuffer()));
    const previous=known.get(number);
    let etag=s3Text(previous,"ETag");
    if(!etag||s3Text(previous,"ChecksumSHA256")!==checksum||+s3Text(previous,"Size")!==chunk.size){
      progress.update(file.name+" · Part "+number+" of "+total,start,true);
      const response=await s3("PUT",{uploadId:job.id,partNumber:number},chunk,{"x-amz-checksum-sha256":checksum},true);
      etag=response.headers.get("etag");
      if(!etag||response.headers.get("x-amz-checksum-sha256")!==checksum)throw Error("Vault did not confirm the part checksum. Retry this upload.");
    }
    parts.push({PartNumber:number,ETag:etag,ChecksumSHA256:checksum});
    progress.update("Verified "+number+" of "+total+" parts",start+chunk.size,true);
  }
  if(progress.paused)return false;
  progress.update("Finishing "+file.name,file.size);
  const result=await s3("POST",{uploadId:job.id},transferManifest(parts),{"Content-Type":"application/xml",...precondition});
  if(!s3Text(result,"ETag"))throw Error(s3Text(result,"Message")||"Could not finalize the file.");
  return true;
}

function transferDialog(host,bucket,prefix,files,after,pending,resume){
  const ui=studioDialog(resume?"Resume upload":"Upload to "+bucket);
  const folder=textInput("Key prefix",prefix),unique=checkBox("Skip keys that already exist",true);
  const total=files.reduce((n,f)=>n+f.size,0);
  const info=element("p","",resume?resume.key+"\n"+readableSize(resume.sent)+" of "+readableSize(resume.size)+" stored":
    (files.length===1?files[0].name:files.length+" files")+" · "+readableSize(total));
  ui.content.append(info);
  if(!resume)ui.content.append(labelled("Key prefix",[folder]),unique.row);
  const large=files.some(f=>f.size>transferPartSize);
  if(large)ui.content.append(element("p","",resume?"Vault checks the original file and skips parts it already has.":
    "Files over 8 MiB can be paused. To resume, open Pending uploads and choose the original file."));
  const label=element("p","transfer-label"),bar=element("progress","transfer-progress");
  label.setAttribute("aria-live","polite");bar.setAttribute("aria-label","Upload progress");
  bar.max=total||1;bar.value=0;label.hidden=bar.hidden=true;
  ui.content.append(label,bar);
  const pause=action("Pause",()=>{progress.paused=true;pause.disabled=true;label.textContent="Pausing after this part…"},"outline","Pause");
  pause.hidden=true;ui.footer.prepend(pause);
  let done=0,index=0,written=0,job;
  const progress={paused:false,update(text,n,allowPause=false){
    bar.value=done+n;pause.hidden=!allowPause;
    if(!progress.paused)label.textContent=text;
  }};
  ui.open(resume?"Resume":"Upload",async()=>{
    if(files.some(f=>f.size>67108864))throw Error("Choose files up to 64 MiB each.");
    pause.disabled=progress.paused=bar.hidden=label.hidden=false;
    try{
      for(;index<files.length;index++){
        const file=files[index];
        job??=resume?{...resume,file}:{file,key:folder.value+file.name,unique:unique.el.checked};
        try{
          if(!await sendFile(host,bucket,job,progress)){
            await pending();
            host.report("Paused "+job.key+". Choose the original file to resume."+(files.length-index>1?" Add remaining files separately.":""));
            return;
          }
          written++;
        }catch(e){
          if(!job.unique||e.status!==412)throw e;
          if(resume)throw Error("This key now exists. Abort the pending upload or remove the existing object before resuming.");
          if(job.id)await s3Call(host,"DELETE",objectPath(bucket,job.key),{uploadId:job.id});
        }
        done+=file.size;job=null;
      }
      await after(resume?resume.key.slice(0,resume.key.lastIndexOf("/")+1):folder.value);
      host.report(resume?"Resumed and saved "+resume.key:"Uploaded "+written+" of "+files.length+" files.");
    }catch(e){
      if(index||job?.id)folder.disabled=unique.el.disabled=true;
      else job=null;
      if(!resume&&job?.id)e.message+=" Retry here or open Pending uploads.";
      throw e;
    }finally{pause.hidden=true}
  });
}
function pickUpload(host,bucket,prefix,after,pending,resume){
  const input=element("input");input.type="file";input.multiple=!resume;
  input.onchange=()=>{
    const files=Array.from(input.files||[]);
    if(files.length&&host.active())transferDialog(host,bucket,prefix,files,after,pending,resume);
  };
  input.click();
}

async function pendingTransfers(host,bucket,area,active,back,after,next={},history=[]){
  const doc=await s3Call(host,"GET",objectPath(bucket),{uploads:"","max-uploads":50,...next});
  const uploads=s3Rows(doc,"Upload").map(row=>({key:s3Text(row,"Key"),id:s3Text(row,"UploadId"),date:s3Text(row,"Initiated")}));
  const info=new Map();
  // List permissions and keys come from S3. Enrich only this page's upload
  // ids with local progress, without one ListParts round trip per object.
  if(uploads.length){
    const ids=uploads.map(item=>item.id);
    const {rows}=await vaultAPI("catalog",{
      sql:"SELECT u.id, u.metadata, COALESCE(SUM(p.bytes),0) FROM uploads u LEFT JOIN parts p ON p.upload_id=u.id WHERE u.bucket=? AND u.id IN ("+ids.map(()=>"?").join(",")+") GROUP BY u.id, u.metadata",
      params:[bucket,...ids]
    },host.signal);
    for(const [id,meta,sent] of rows)info.set(id,{sent,...transferInfo(meta)});
  }
  if(!active())return;
  const show=(markers={},pages=[])=>pendingTransfers(host,bucket,area,active,back,after,markers,pages);
  const reload=()=>show(next,history);
  const title=group(button("Back to bucket","ArrowLeft",()=>host.run(back)),element("h2","studio-heading","Pending uploads"),flexSpace(),
    button("Refresh uploads","RefreshCw",()=>host.run(reload)));
  const prev=button("Previous page","ChevronLeft",()=>host.run(()=>show(history.at(-1),history.slice(0,-1))));
  const more=button("Next page","ChevronRight",()=>host.run(()=>show({"key-marker":s3Text(doc,"NextKeyMarker"),"upload-id-marker":s3Text(doc,"NextUploadIdMarker")},[...history,next])));
  prev.disabled=!history.length;more.disabled=s3Text(doc,"IsTruncated")!=="true";
  if(history.length||!more.disabled)title.append(prev,more);
  area.replaceChildren(title);
  if(!uploads.length){
    area.append(studioEmpty("All caught up","Paused and interrupted multipart uploads in "+bucket+" appear here."));
    host.report("No pending uploads · "+bucket);
    return;
  }
  const table=studioGrid(["Object key","Uploaded","Started",""]);
  for(const item of uploads){
    const job={...item,...info.get(item.id)},controls=group();
    const name=element("span","transfer-key",item.key);
    name.title=item.id;
    if(job.hash)controls.append(action("Resume",()=>pickUpload(host,bucket,"",after,reload,job),"outline","Play"));
    else name.append(element("small","","Resume with the original client"));
    const cancel=button("Abort "+item.key,"Trash2",()=>studioConfirm("Abort multipart upload?",item.key+
      "\nRemove the uploaded parts permanently. Existing versions of this object are unaffected.","Abort upload",async()=>{
        await s3Call(host,"DELETE",objectPath(bucket,item.key),{uploadId:item.id});
        await (uploads.length===1&&history.length?show(history.at(-1),history.slice(0,-1)):reload());
      },true));
    controls.append(cancel);
    const size=element("span","transfer-size",job.sent==null?"—":readableSize(job.sent));
    if(job.size){
      const bar=element("progress","transfer-progress");
      bar.setAttribute("aria-label",item.key);bar.max=job.size;bar.value=job.sent;size.append(" / "+readableSize(job.size),bar);
    }
    table.add(name,size,dateTime(item.date),controls);
  }
  area.append(table.wrap);
  host.report(bucket+" · Select the original file to resume a Khartoum upload.");
}

async function verifyObjectBytes(host,path,headers,bytes){
  const expected=headers.get("x-amz-checksum-sha256");
  if(!expected)return;
  const mismatch=Error("The downloaded bytes failed SHA-256 verification. Download the object again.");
  if(headers.get("x-amz-checksum-type")!=="COMPOSITE"){
    if(toBase64(await sha256Bytes(bytes))!==expected)throw mismatch;
    return;
  }
  // S3's composite SHA-256 is the hash of the concatenated binary part hashes.
  const doc=await s3Call(host,"GET",path,{attributes:"",versionId:headers.get("x-amz-version-id")},undefined,{"x-amz-object-attributes":"ObjectParts,Checksum"});
  const parts=s3Rows(doc,"Part");
  if(!parts.length||parts.length>16)throw mismatch;
  const digests=new Uint8Array(parts.length*32);
  let start=0;
  for(const [i,part] of parts.entries()){
    const size=+s3Text(part,"Size");
    if(!Number.isSafeInteger(size)||size<0||start+size>bytes.length)throw mismatch;
    digests.set(await sha256Bytes(bytes.subarray(start,start+size)),i*32);
    start+=size;
  }
  if(start!==bytes.length||toBase64(await sha256Bytes(digests))+"-"+parts.length!==expected)throw mismatch;
}

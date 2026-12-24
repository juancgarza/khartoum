const test=require('./harness.cjs');
const {withVault,studioTools}=require('./studio-harness.cjs');
const {createHash}=require('node:crypto');
test('Resumable transfers',async context=>{
  const {p,assert,run}=context;
  const {studio,button,modal,byName,submit,fill,shown,download,shot,choose}=studioTools(context);
  const keys={id:'khartoum-transfer-test',secret:'disposable-vault-credentials'};
  const login=async()=>{
    await studio.locator('.studio-message.failed').waitFor();
    await button('Local credentials');
    await fill('Local access key',keys.id);await fill('Local secret key',keys.secret);
    await submit('Connect');
  };
  const mb=1024*1024;
  const body=Buffer.alloc(9*mb+234,0xd2);
  body.write('Start of test');body.write('End of test',body.length-12);
  const parts=[];
  const hash=bytes=>createHash('sha256').update(bytes).digest();
  const checksum=hash(Buffer.concat([hash(body.subarray(0,8*mb)),hash(body.subarray(8*mb))])).toString('base64')+'-2';
  await withVault(async url=>{
    await p.goto(url+'#objects');
    await login();await button('New bucket');await submit('Create bucket');
    const name='archive + é.bin',prefix='reports/July & June/',key=prefix+name;
    let hold;
    await p.route('**/s3/**',async route=>{
      const req=route.request(),n=new URL(req.url()).searchParams.get('partNumber');
      if(req.method()==='PUT'&&n){
        parts.push(+n);
        if(hold)await hold;
      }
      await route.continue();
    });
    async function pause(){
      let release;
      hold=new Promise(resolve=>{release=resolve});
      const first=p.waitForRequest(req=>req.method()==='PUT'&&req.url().includes('partNumber=1'));
      await byName(modal,'Upload').click();
      await first;
      await byName(modal,'Pause').click();
      release();hold=null;
      await p.waitForFunction(()=>!document.querySelector('.studio-modal[open]')||document.querySelector('.studio-problem')?.textContent);
      if(await modal.count())assert.fail(await modal.innerText());
      await shown('.transfer-size progress');
    }
    await choose('Upload files',name,body);
    await fill('Key prefix',prefix);
    await pause();
    assert.deepEqual(parts,[1]);
    assert.equal(await studio.locator('.transfer-size progress').evaluate(node=>node.value),8*mb);
    await shot('pending');
    await p.reload();await login();
    await button('Pending uploads');await shown('.transfer-size progress');
    const different=Buffer.from(body);different[body.length-1]++;
    await choose('Resume',name,different);
    await byName(modal,'Resume').click();
    await modal.getByText(/different contents/).waitFor();
    await byName(modal,'Cancel').click();
    assert.deepEqual(parts,[1]);
    await choose('Resume',name,body);
    await submit('Resume');
    assert.deepEqual(parts,[1,2]);
    assert.deepEqual(await download('Download '+key),body);
    await button(name);await shown('.object-info');
    assert((await studio.locator('.object-info').textContent()).includes(checksum));
    await shot('multipart-info');
    await button('Back to bucket');await button('Pending uploads');await shown('.studio-empty');
    await button('Back to bucket');
    await choose('Upload files',name,body);
    await submit('Upload');
    assert.match(await studio.locator('.studio-message').innerText(),/Uploaded 0 of 1/);
    assert.deepEqual(parts,[1,2]);
    console.log('Browser reload, failed fingerprint, missing part only, SHA-256 and existing-key precondition OK');
    await choose('Upload files','other.bin',body);
    await pause();await button('Abort '+prefix+'other.bin');await submit('Abort upload');
    await shown('.studio-empty');
    assert.deepEqual(await run(async()=> (await vaultAPI('catalog',{sql:'SELECT COUNT(*) FROM parts'})).rows),[[0]]);
    console.log('Abort removed the staging records');
  },keys);
});

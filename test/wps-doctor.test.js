import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {wpsDoctor} from '../src/wps-doctor.js';
import {setLocalTrust} from '../src/local-trust.js';
import {writeWpsPublish} from '../src/wps-install.js';

test('doctor guides clean Windows onboarding, stale registration, and missing bridge without leaking secrets',async()=>{
  const root=await fs.mkdtemp(path.join(os.tmpdir(),'livedoc-doctor-'));
  const env={LIVEDOC_HOME:root,LIVEDOC_WPS_ADDONS_DIR:path.join(root,'wps')};
  let runtime, targets=[];
  const connect=async route=>{
    if(!runtime)throw Error('unreachable');
    return route==='/v1/status'?runtime:{targets};
  };
  const doctor=(platform='win32')=>wpsDoctor({connect,version:'test-version',env,platform});
  try{
    assert.equal((await doctor('linux')).state,'UNSUPPORTED_PLATFORM');
    assert.equal((await doctor()).state,'RUNTIME_UNREACHABLE');
    runtime={version:'old',port:18765};
    assert.equal((await doctor()).state,'RUNTIME_VERSION_MISMATCH');
    runtime.version='test-version';
    assert.equal((await doctor()).state,'TRUST_NOT_ENABLED');
    await fs.writeFile(path.join(root,'wps-local-trust.json'),JSON.stringify({
      policy:1,windowsWpsAllOpenWorkbooks:true,key:'a'.repeat(64)
    }));
    assert.equal((await doctor()).state,'TRUST_NOT_ENABLED');
    const key=await setLocalTrust(true,env,'win32');
    assert.notEqual(key,'a'.repeat(64));
    assert.equal((await doctor()).state,'REGISTRATION_MISMATCH');
    const {file}=await writeWpsPublish({directory:env.LIVEDOC_WPS_ADDONS_DIR,
      baseUrl:'http://127.0.0.1:18765/wps-addon/local/'+key+'/'});
    const xml=await fs.readFile(file,'utf8');
    assert.equal(xml.split(key).length-1,1);
    runtime.port=12345;
    assert.equal((await doctor()).state,'REGISTRATION_MISMATCH');
    runtime.port=18765;
    targets=[{id:'manual'}];
    assert.equal((await doctor()).state,'WPS_NOT_CONNECTED');
    targets.push({id:'auto',mode:'local-wps'});
    const connected=await doctor();
    assert.equal(connected.state,'CONNECTED');
    assert.deepEqual(connected.targets,['auto']);
    assert.ok(!JSON.stringify(connected).includes(key));
    await setLocalTrust(false,env);
    assert.equal((await doctor()).state,'TRUST_NOT_ENABLED');
  }finally{await fs.rm(root,{recursive:true,force:true});}
});

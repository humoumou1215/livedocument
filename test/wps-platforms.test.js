import assert from 'node:assert/strict';
import {execFile} from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {test} from 'node:test';
import {setTimeout as delay} from 'node:timers/promises';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {promisify} from 'node:util';
import {localTrustKey} from '../src/local-trust.js';
import {wpsAddonDirectory} from '../src/wps-install.js';

const cli=fileURLToPath(new URL('../src/cli.js',import.meta.url));
const exec=promisify(execFile);

test('default registration directories and old Windows consent do not silently migrate to macOS',async t=>{
  const home=await fs.mkdtemp(path.join(os.tmpdir(),'livedoc-platform-'));
  t.after(()=>fs.rm(home,{force:true,recursive:true}));
  assert.equal(wpsAddonDirectory('win32',{APPDATA:home},home),path.join(home,'kingsoft','wps','jsaddons'));
  assert.equal(wpsAddonDirectory('darwin',{},home),path.join(home,'Library','Containers','com.kingsoft.wpsoffice.mac','Data','.kingsoft','wps','jsaddons'));
  const env={LIVEDOC_HOME:home};
  const key='a'.repeat(64);
  const grant=path.join(home,'wps-local-trust.json');
  await fs.writeFile(grant,JSON.stringify({policy:2,windowsWpsAllOpenWorkbooks:true,key}));
  assert.equal(await localTrustKey(env,'win32'),key);
  assert.equal(await localTrustKey(env,'darwin'),null);
  await fs.writeFile(grant,JSON.stringify({policy:1,windowsWpsAllOpenWorkbooks:true,key}));
  assert.equal(await localTrustKey(env,'win32'),null);
});

for(const platform of ['win32','darwin']){
  test(`same actual CLI commands on simulated ${platform}: opt-in, scoped migration, restart and revocation`,{timeout:24000},async t=>{
    const home=await fs.mkdtemp(path.join(os.tmpdir(),'livedoc-onboard-'));
    const shim=path.join(home,'host-platform.mjs');
    await fs.writeFile(shim,`Object.defineProperty(process,'platform',{value:${JSON.stringify(platform)}});`);
    const env={...process.env,LIVEDOC_HOME:home,LIVEDOC_PORT:'0',LIVEDOC_WPS_ADDONS_DIR:path.join(home,'wps'),
      NODE_OPTIONS:`--import=${pathToFileURL(shim).href}`};
    delete env.LIVEDOC_TLS_CERT; delete env.LIVEDOC_TLS_KEY;
    const run=async(...args)=>JSON.parse((await exec(process.execPath,[cli,...args],{env,timeout:7000})).stdout);
    async function stop(){
      await run('stop');
      for(let i=0;i<80;i++){
        try{await fs.stat(path.join(home,'runtime.json'));}catch(e){if(e.code==='ENOENT')return;throw e;}
        await delay(50);
      }
      throw Error('Runtime state did not shut down');
    }
    t.after(async()=>{try{await stop();}catch{}await fs.rm(home,{force:true,recursive:true});});
    const legacy='<jsplugins>\n'
      + '<jspluginonline name="LiveDocumentSheet" type="et" url="http://127.0.0.1:18765/wps-addon/" enable="true"/>\n'
      + '<jspluginonline name="LiveDocumentWriter" type="wps" url="http://127.0.0.1:18765/wps-addon/" enable="true"/>\n'
      + '<jspluginonline name="LiveDocumentSlide" type="wpp" url="http://127.0.0.1:18765/wps-addon/" enable="true"/>\n'
      + '<jspluginonline name="Other" type="et" url="https://example.invalid/private-value" enable="true"/>\n</jsplugins>\n';
    await fs.mkdir(env.LIVEDOC_WPS_ADDONS_DIR);
    const xml=path.join(env.LIVEDOC_WPS_ADDONS_DIR,'publish.xml');
    await fs.writeFile(xml,legacy);
    const grantPath=path.join(home,'wps-local-trust.json');
    assert.equal((await run('wps','doctor')).state,'RUNTIME_UNREACHABLE');
    const first=await run('start');
    assert.equal((await run('wps','doctor')).state,'TRUST_NOT_ENABLED');
    const preview=await run('wps','install','--dry-run');
    assert.match(preview.preview,/LiveDocumentSheet/);
    assert.doesNotMatch(JSON.stringify(preview),/private-value|INSTALL_KEY_REDACTED|LiveDocumentWriter|LiveDocumentSlide/);
    await assert.rejects(run('wps','install'),/one-time approval/);
    await assert.rejects(fs.stat(grantPath),{code:'ENOENT'});
    assert.equal(await fs.readFile(xml,'utf8'),legacy);

    const installed=await run('wps','install','--trust-local-agent');
    const key=await localTrustKey(env,platform);
    assert.match(key,/^[a-f0-9]{64}$/);
    assert.doesNotMatch(JSON.stringify(installed),new RegExp(key));
    assert.equal(await fs.readFile(installed.backup,'utf8'),legacy);
    const registered=await fs.readFile(xml,'utf8');
    assert.match(registered,/LiveDocumentSheet/);
    assert.match(registered,/private-value/);
    assert.doesNotMatch(registered,/LiveDocumentWriter|LiveDocumentSlide/);
    assert.equal((await run('wps','doctor')).state,'WPS_NOT_CONNECTED');
    assert.doesNotMatch(JSON.stringify(await run('wps','install','--dry-run')),new RegExp(key));
    assert.doesNotMatch(JSON.stringify(await run('status')),new RegExp(key));

    env.LIVEDOC_PORT=String(first.port);
    const base='http://127.0.0.1:'+first.port;
    const local=base+'/wps-addon/local/'+key+'/';
    assert.equal((await fetch(local)).status,200);
    async function attach(){
      return fetch(base+'/v1/wps/local-attach',{method:'POST',headers:{Origin:base,'Content-Type':'application/json'},body:JSON.stringify({installKey:key})});
    }
    const initial=await attach();
    assert.equal(initial.status,200);
    const oldTarget=(await initial.json()).targetId;
    assert.equal((await run('wps','doctor')).state,'CONNECTED');
    await stop();
    assert.equal((await run('start')).port,first.port);
    const reattached=await attach();
    assert.equal(reattached.status,200);
    const currentTarget=(await reattached.json()).targetId;
    assert.notEqual(currentTarget,oldTarget);
    await assert.rejects(run('wps','op','--target',oldTarget,'--kind','workbooks'),/Target not found/);
    assert.equal(await localTrustKey(env,platform),key);

    await run('wps','revoke');
    assert.equal((await attach()).status,403);
    await assert.rejects(run('wps','op','--target',currentTarget,'--kind','workbooks'),/trust revoked/);
    assert.equal((await run('wps','doctor')).state,'TRUST_NOT_ENABLED');
    assert.equal((await run('wps','uninstall')).changed,true);
    const after=await fs.readFile(xml,'utf8');
    assert.match(after,/private-value/);
    assert.doesNotMatch(after,/LiveDocument/);
    await stop();
  });
}

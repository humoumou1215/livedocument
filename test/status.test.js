import assert from 'node:assert/strict';
import {execFile, spawn} from 'node:child_process';
import {once} from 'node:events';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import {fileURLToPath} from 'node:url';

const cli=fileURLToPath(new URL('../src/cli.js',import.meta.url));
async function fixture(t) {
  const root=await fs.mkdtemp(path.join(os.tmpdir(),'livedoc-status-'));
  t.after(()=>fs.rm(root,{recursive:true,force:true}));
  const home=path.join(root,'state');
  const env={...process.env,LIVEDOC_HOME:home,LIVEDOC_PORT:'0'};
  delete env.LIVEDOC_TLS_CERT;
  delete env.LIVEDOC_TLS_KEY;
  const run=(command)=>new Promise((resolve,reject)=>{
    execFile(process.execPath,[cli,command],{env,timeout:5000},(error,stdout,stderr)=>{
      if(error && typeof error.code!=='number') return reject(error);
      resolve({code:error?.code??0,stdout,stderr});
    });
  });
  return {home,file:path.join(home,'runtime.json'),env,run};
}

function assertStopped(result,home) {
  assert.equal(result.code,1);
  assert.equal(result.stdout,'');
  const response=JSON.parse(result.stderr);
  assert.equal(response.ok,false);
  assert.equal(response.error.code,'RUNTIME_NOT_RUNNING');
  assert.match(response.error.message,/Runtime is not running/);
  assert.doesNotMatch(response.error.message,/ENOENT|runtime\.json/);
  assert(!response.error.message.includes(home));
}

test('status reports not running when there is no state yet',async t=>{
  const {home,run}=await fixture(t);
  assertStopped(await run('status'),home);
});

test('status succeeds while runtime is live and reports stopped after cleanup',async t=>{
  const {home,file,env,run}=await fixture(t);
  const server=spawn(process.execPath,[cli,'serve'],{env,stdio:['ignore','pipe','pipe']});
  const closed=once(server,'close');
  let startupError='';
  server.stderr.setEncoding('utf8').on('data',data=>{startupError+=data;});
  t.after(async()=>{
    if(server.exitCode===null&&server.signalCode===null) server.kill();
    await closed;
  });
  const ready=await Promise.race([
    once(server.stdout,'data',{signal:AbortSignal.timeout(5000)}).then(([chunk])=>JSON.parse(chunk.toString())),
    closed.then(()=>{throw Error('Runtime exited before starting: '+startupError);})
  ]);
  assert.equal(ready.ok,true);
  const running=await run('status');
  assert.equal(running.code,0,running.stderr);
  const status=JSON.parse(running.stdout);
  assert.equal(status.ok,true);
  assert.equal(status.port,Number(new URL(ready.url).port));
  const stopped=await run('stop');
  assert.equal(stopped.code,0,stopped.stderr);
  assert.equal(JSON.parse(stopped.stdout).ok,true);
  const [code]=await closed;
  assert.equal(code,0);
  await assert.rejects(fs.stat(file),{code:'ENOENT'});
  assertStopped(await run('status'),home);
});

test('status preserves a malformed state error',async t=>{
  const {home,file,run}=await fixture(t);
  await fs.mkdir(home);
  await fs.writeFile(file,'{}');
  const result=await run('status');
  assert.equal(result.code,1);
  assert.match(JSON.parse(result.stderr).error.message,/Invalid runtime state/);
});

test('status preserves a state-read permission error',async t=>{
  if(process.platform==='win32'||process.getuid?.()===0)
    return t.skip('POSIX mode requires non-root execution');
  const {home,file,run}=await fixture(t);
  await fs.mkdir(home);
  await fs.writeFile(file,'{}',{mode:0});
  const result=await run('status');
  assert.equal(result.code,1);
  assert.equal(JSON.parse(result.stderr).error.code,'EACCES');
});

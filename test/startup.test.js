import test from 'node:test';
import assert from 'node:assert/strict';
import {execFile,spawn} from 'node:child_process';
import {once} from 'node:events';
import {mkdtemp,readFile,rm,writeFile,stat} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {createInterface} from 'node:readline';
import {setTimeout as delay} from 'node:timers/promises';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {promisify} from 'node:util';

const cli=fileURLToPath(new URL('../src/cli.js',import.meta.url));
const exec=promisify(execFile);

test('background start hides its Windows console without changing runtime lifecycle or foreground serve',{timeout:20000},async t=>{
  const dir=await mkdtemp(path.join(os.tmpdir(),'livedoc-start-'));
  const log=path.join(dir,'spawn.jsonl');
  const state=path.join(dir,'runtime.json');
  const hook=path.join(dir,'spawn-hook.mjs');
  const env={...process.env,LIVEDOC_HOME:dir,LIVEDOC_PORT:'0',LIVEDOC_SPAWN_LOG:log,
    NODE_OPTIONS:`--import=${pathToFileURL(hook).href}`};
  delete env.LIVEDOC_TLS_CERT;
  delete env.LIVEDOC_TLS_KEY;
  const run=async cmd=>JSON.parse((await exec(process.execPath,[cli,cmd],{env,timeout:6000})).stdout);
  async function waitForStop(){
    for(let i=0;i<80;i++){
      try{await stat(state);}catch(e){if(e.code==='ENOENT')return;throw e;}
      await delay(50);
    }
    throw Error('Runtime left its state file behind');
  }
  t.after(async()=>{
    try{await run('stop');await waitForStop();}catch{}
    await rm(dir,{recursive:true,force:true});
  });
  await writeFile(hook,`
    import cp from 'node:child_process';
    import {appendFileSync} from 'node:fs';
    import {syncBuiltinESMExports} from 'node:module';
    const original=cp.spawn;
    cp.spawn=(file,args,options)=>{
      appendFileSync(process.env.LIVEDOC_SPAWN_LOG,JSON.stringify({file,args,windowsHide:options.windowsHide,
        detached:options.detached,stdio:options.stdio})+'\\n');
      return original(file,args,options);
    };
    syncBuiltinESMExports();
  `);
  const first=await run('start');
  assert.equal(first.ok,true);
  assert.equal((await run('status')).pid,first.pid);
  const startedAgain=await run('start');
  assert.equal(startedAgain.alreadyRunning,true);
  assert.equal(startedAgain.pid,first.pid);
  assert.equal((await run('stop')).ok,true);
  await waitForStop();
  const restarted=await run('start');
  assert.equal((await run('status')).pid,restarted.pid);
  assert.equal((await run('stop')).ok,true);
  await waitForStop();
  const launches=(await readFile(log,'utf8')).trim().split('\n').map(JSON.parse);
  assert.deepEqual(launches,Array.from({length:2},()=>({file:process.execPath,args:[cli,'serve'],
    windowsHide:true,detached:true,stdio:'ignore'})));

  const foreground=spawn(process.execPath,[cli,'serve'],{env,stdio:['ignore','pipe','pipe']});
  t.after(()=>{if(foreground.exitCode===null&&foreground.signalCode===null)foreground.kill();});
  const exited=once(foreground,'exit');
  const lines=createInterface({input:foreground.stdout});
  assert.equal(JSON.parse((await once(lines,'line',{signal:AbortSignal.timeout(6000)}))[0]).pid,foreground.pid);
  lines.close();
  assert.equal((await run('status')).pid,foreground.pid);
  assert.equal((await run('stop')).ok,true);
  assert.deepEqual(await exited,[0,null]);
  assert.equal((await readFile(log,'utf8')).trim().split('\n').length,2);
});

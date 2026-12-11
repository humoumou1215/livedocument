import assert from 'node:assert/strict';
import test from 'node:test';
import {execFile} from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {promisify} from 'node:util';
import {createRuntime} from '../src/runtime.js';
import {setLocalTrust,auditPath} from '../src/local-trust.js';
import {makeWorkbookOperations,validateOperation} from '../src/bridge/workbook-ops.js';
import {mockWps} from '../scripts/mock-wps.mjs';
const run=promisify(execFile);

test('installed grant attaches WPS without pairing; CLI reads and writes two open books; audit, raw-script and revoke guards',async()=>{
  const directory=await fs.mkdtemp(path.join(os.tmpdir(),'livedoc-local-'));
  const env={...process.env,LIVEDOC_HOME:directory};
  const runtime=createRuntime({port:0,env});
  const {url,token}=await runtime.start();
  let killed=false;
  const worker=new AbortController();
  async function post(endpoint,body,bearer,origin=url,signal){
    const response=await fetch(url+endpoint,{method:'POST',headers:{'Content-Type':'application/json',...(origin&&{Origin:origin}),...(bearer&&{Authorization:'Bearer '+bearer})},body:JSON.stringify(body),signal});
    return {status:response.status,value:response.status===204?null:await response.json()};
  }
  async function cli(args){return JSON.parse((await run(process.execPath,['src/cli.js',...args],{env})).stdout);}
  try {
    assert.equal((await post('/v1/wps/local-attach',{})).status,403);
    const installKey=await setLocalTrust(true,env);
    assert.equal((await post('/v1/wps/local-attach',{})).status,403);
    assert.equal((await fetch(url+'/wps-addon/local/'+installKey+'/')).status,200);
    assert.equal((await post('/v1/wps/local-attach',{},null,'https://attacker.invalid')).status,403);
    assert.equal((await post('/v1/wps/local-attach',{},null,'')).status,403);
    const attached=await post('/v1/wps/local-attach',{installKey});
    assert.equal(attached.status,200);
    const {targetId,bridgeToken}=attached.value;
    const createBook=(name,value)=>{const range={Value2:value,NumberFormat:'General'};const sheet={Name:'Sheet1',Range:()=>range};
      return {Name:name,FullName:'C:/test/'+name,Worksheets:{Count:1,Item:()=>sheet},range};};
    const a=createBook('a.xlsx',11),b=createBook('b.xlsx',22);
    const mock=mockWps([a,b]);
    const execute=makeWorkbookOperations(mock.host);
    let requestedAtExecution=0;
    const loop=(async()=>{
      try{
        while(!killed){
          let next=await post('/v1/bridge/next',{targetId},bridgeToken,url,worker.signal);
          if(next.status===401||next.status===403)return;
          if(!next.value?.job)continue;
          const job=next.value.job;
          const journal=(await fs.readFile(auditPath(env),'utf8')).trim().split('\n').map(JSON.parse);
          if(journal.some(e=>e.id===job.id&&e.event==='requested'))requestedAtExecution++;
          let result;
          try{result={ok:true,result:await execute(job.operation)};}
          catch(error){result={ok:false,error:error.message};}
          await post('/v1/bridge/result',{targetId,id:job.id,...result},bridgeToken);
        }
      }catch(error){if(!worker.signal.aborted)throw error;}
    })();
    try{
      assert.equal((await cli(['targets'])).targets[0].mode,'local-wps');
      const op=(...args)=>cli(['wps','op','--target',targetId,...args]);
      const listed=(await op('--kind','workbooks')).result;
      assert.deepEqual(listed.map(x=>x.name),['a.xlsx','b.xlsx']);
      const book=listed[1].id;
      assert.equal((await post('/v1/execute',{targetId,code:'return 123'},token)).status,403);
      const expired=await post('/v1/wps/operation',{targetId,operation:{kind:'sheets',book},
        scriptId:'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa',deadlineAt:Date.now()-1},token);
      assert.equal(expired.status,504);
      assert.equal(expired.value.error.code,'TIMEOUT');
      assert.equal((await op('--kind','read','--book',book,'--sheet','Sheet1','--range','A1')).result,22);
      const values=path.join(directory,'values.json');
      await fs.writeFile(values,'[[42]]');
      const result=await op('--kind','write','--book',book,'--sheet','Sheet1','--range','A1','--values-file',values);
      assert.equal(result.result.cells,1);
      assert.equal(a.range.Value2,11);
      assert.equal(b.range.Value2,42);
      assert.equal((await op('--kind','read','--book',book,'--sheet','Sheet1','--range','A1')).result,42);
      const script = path.join(directory,'script.js');
      await fs.writeFile(script,`const cell = Workbook.Worksheets.Item('Sheet1').Range('A1');
        cell.Value2 = cell.Value2 + 8; cell.NumberFormat = '0.00'; return cell.Value2;`);
      const callScript=()=>cli(['wps','run','--target',targetId,'--book',book,'--file',script]);
      const scriptResult=await callScript();
      assert.equal(scriptResult.result,50);
      assert.equal(a.range.NumberFormat,'General');
      assert.equal(a.range.Value2,11);
      assert.equal(b.range.NumberFormat,'0.00');
      mock.emit('WorkbookBeforeSave',b,true);
      const pending=(await op('--kind','workbooks')).result;
      assert.deepEqual(pending,{status:'non-actionable',reason:'SAVE_PENDING',workbooks:[{name:'a.xlsx'},{name:'b.xlsx'}]});
      await assert.rejects(()=>op('--kind','write','--book',book,'--sheet','Sheet1','--range','A1','--values-file',values),/save is still pending/);
      assert.equal(a.range.Value2,11);
      assert.equal(b.range.Value2,50);
      const auditPending=(await fs.readFile(auditPath(env),'utf8')).trim().split('\n').map(JSON.parse).at(-3);
      assert.equal(auditPending.operation,'workbooks');
      assert.equal(auditPending.event,'finished');
      assert.equal(auditPending.ok,true);
      assert(!('workbooks' in auditPending));
      mock.emit('WorkbookAfterSave',b,true);
      const beforeClose=requestedAtExecution;
      mock.emit('WorkbookBeforeClose',b); mock.setBooks([a]); const after=(await op('--kind','workbooks')).result;
      assert.equal(after.length,1);
      await assert.rejects(()=>op('--kind','read','--book',book,'--sheet','Sheet1','--range','A1'),/Workbook is no longer open/);
      assert.equal(requestedAtExecution,beforeClose+2);
      const log=(await fs.readFile(auditPath(env),'utf8')).trim().split('\n').map(JSON.parse);
      assert.equal(log.filter(e=>e.operation==='write'&&e.ok).length,2);
      assert.ok(log.some(e=>e.scriptId===scriptResult.scriptId && e.operation==='script' && e.ok && e.sha256.length===64));
      assert.ok(log.some(e=>e.scriptId===scriptResult.scriptId && e.operation==='format' && e.ok));
      await assert.rejects(callScript,/Workbook is no longer open/);
      assert.ok(log.every(e=>!('values' in e)&&!('result' in e)&&!('installKey' in e)));
      await fs.rm(auditPath(env));
      await fs.mkdir(auditPath(env));
      await assert.rejects(()=>op('--kind','workbooks'),/Audit log unavailable/);
      assert.equal(requestedAtExecution,beforeClose+3);
      await cli(['wps','revoke']);
      assert.equal((await post('/v1/wps/operation',{targetId,operation:{kind:'workbooks'}},token)).status,403);
      assert.equal((await post('/v1/wps/local-attach',{})).status,403);
    }finally{worker.abort();await loop;}
  }finally{killed=true;worker.abort();await runtime.stop();await fs.rm(directory,{recursive:true,force:true});}
});

test('structured operations reject formulas, malformed ranges, oversized batches and raw code',()=>{
  const op={kind:'write',book:'1',sheet:'Sheet1',range:'A1',values:[[1]]};
  assert.equal(validateOperation(op),op);
  for(const patch of [{values:[[' =1+1']]},{values:[[1,2]]},{range:'A1:XFD100'},{range:'Other!A1'},{range:'XFE1'},{range:'B2:A1'},{code:'return 1'}]){
    assert.throws(()=>validateOperation({...op,...patch}));
  }
});

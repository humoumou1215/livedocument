import assert from 'node:assert/strict';
import test from 'node:test';
import {runWorkbookScript} from '../src/wps-script.js';

test('workbook scripts run JavaScript with bounded context and JSON results', async()=>{
  const requests=[];
  const run=(code,timeoutMs=1000)=>runWorkbookScript({code,book:'7',timeoutMs,
    send:async op=>{requests.push(op);return op.kind==='read'?[[1,2],[3,4]]:['Sales'];}});
  const result=await run(`const c=Workbook.Worksheets.Item('Sales').Range('A1:B2');
    return { sum:c.Value2.flat().reduce((a,b)=>a+b,0), globals:[typeof process,typeof require,typeof fetch,typeof Application] };`);
  assert.deepEqual(result,{sum:10,globals:['undefined','undefined','undefined','undefined']});
  assert.ok(requests.every(x=>x.book==='7'));
  await assert.rejects(()=>run("Workbook.Worksheets.Item('Sales').Range('Elsewhere!A1').Value2=5"),/bounded A1/);
  await assert.rejects(()=>run("Workbook.Worksheets.Item('Sales').Range('A1').Value2='=1+1'"),/formulas are not allowed/);
  await assert.rejects(()=>run('while(true){}'),/deadline exceeded/);
  await assert.rejects(()=>run('return Promise.resolve(1)'),/JavaScript failed/);
  await assert.rejects(()=>run('for(let i=0;i<65;i++) Workbook.Worksheets.Names()'),/Maximum 64/);
});

test('a failed workbook call stops later writes even if user code catches the error',async()=>{
  const requests=[];
  await assert.rejects(()=>runWorkbookScript({book:'1',timeoutMs:2000,code:`
    const r=Workbook.Worksheets.Item('Sheet1').Range('A1');
    try { r.Value2=7; } catch {}
    try { r.Value2=8; } catch {}
    return 'not success';`,send:async op=>{
    requests.push(op.kind);
    if(op.kind==='write')throw Error('Outcome unknown');
    return ['Sheet1'];
  }}),/Outcome unknown/);
  assert.deepEqual(requests,['sheets','write']);
});

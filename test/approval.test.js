import test from 'node:test';
import assert from 'node:assert/strict';
import {runApprovedJob,verifyPairedDocument} from '../src/bridge/client.js';
import {wpsIdentity} from '../src/bridge/wps.js';
import {officeExecute,officeIdentity} from '../src/bridge/office.js';

const job={code:'return 42',deadline:20};
function fixture(){
  const app={ActiveWorkbook:{Name:'test.xlsx',FullName:'C:/a/test.xlsx'}};
  const get=()=>wpsIdentity(app);
  const paired=get();
  const verify=()=>verifyPairedDocument(get,paired);
  return {app,verify};
}
test('WPS target validates the full path, does not accept an unsaved workbook',()=>{
  const {app,verify}=fixture();
  assert.doesNotThrow(verify);
  app.ActiveWorkbook={Name:'test.xlsx',FullName:'C:/b/test.xlsx'};
  assert.throws(verify,/Active document changed/);
  app.ActiveWorkbook={Name:'test.xlsx',FullName:'test.xlsx'};
  assert.throws(verify,/Save the WPS document/);
  app.ActiveWorkbook=null;
  assert.throws(verify,/No active WPS document/);
});
test('reject, switch, expiration and disconnect prevent execution',async()=>{
  for(const mode of ['reject','switch','expired','disconnect']){
    const {app,verify}=fixture();
    const abort=new AbortController();
    let ran=false,now=10;
    await assert.rejects(runApprovedJob(job,{verify,now:()=>now,signal:abort.signal,execute:()=>{ran=true;},approve:async()=>{
      if(mode==='switch')app.ActiveWorkbook.FullName='C:/b/test.xlsx';
      if(mode==='expired')now=20;
      if(mode==='disconnect')abort.abort();
      return mode!=='reject';
    }}),{reject:/not approved/,switch:/document changed/,expired:/expired/,disconnect:/Disconnected/}[mode]);
    assert.equal(ran,false);
  }
});
test('valid approval executes once, and late Office callback rechecks',async()=>{
  const {verify}=fixture();
  const value=await runApprovedJob(job,{verify,now:()=>10,approve:async()=>true,execute:(code,check)=>{check();assert.equal(code,job.code);return 42;}});
  assert.equal(value,42);
  const Office={context:{host:'Excel',document:{url:'https://host/a.xlsx'}}};
  const original=officeIdentity(Office);
  let calls=0;
  const Excel={run:async fn=>{
    Office.context.document.url='https://host/b.xlsx';
    return fn({workbook:{set value(_){calls++;}},async sync(){}});
  }};
  await assert.rejects(officeExecute({Excel},'context.workbook.value=1;','spreadsheet',()=>verifyPairedDocument(()=>officeIdentity(Office),original)),/document changed/);
  assert.equal(calls,0);
  delete Office.context.document.url;
  assert.throws(()=>officeIdentity(Office),/Save the Office document/);
});

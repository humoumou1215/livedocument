import assert from 'node:assert/strict';
import {mkdtemp,readFile,readdir,rm,writeFile} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {test} from 'node:test';
import {updateWpsPublishXml,writeWpsPublish} from '../src/wps-install.js';

const url='http://127.0.0.1:18765/wps-addon/';
const expected=updateWpsPublishXml(null,url);

async function dryRun(current, options={}){
  const directory=await mkdtemp(path.join(os.tmpdir(),'livedoc-diagnostic-'));
  const file=path.join(directory,'publish.xml');
  try{
    if(current!==null)await writeFile(file,current);
    const result=await writeWpsPublish({directory,baseUrl:url,dryRun:true,...options});
    assert.deepEqual(await readdir(directory),current===null?[]:['publish.xml']);
    if(current!==null)assert.equal(await readFile(file,'utf8'),current);
    return result;
  }finally{await rm(directory,{recursive:true,force:true});}
}

test('dry-run distinguishes missing, attribute-only mismatch, and already registered contexts',async()=>{
  const missing=await dryRun(null);
  assert.equal(missing.changed,true);
  assert.equal(missing.registration.status,'missing');
  assert.ok(missing.registration.entries.every(entry=>entry.status==='missing'));

  const mismatch=await dryRun(expected.replace('type="et" url="'+url+'" enable="true"','type="et" url="'+url+'" enable="enable_dev"'));
  assert.equal(mismatch.changed,true);
  assert.equal(mismatch.registration.status,'needs-update');
  assert.deepEqual(mismatch.registration.entries.filter(entry=>entry.status!=='up-to-date'),
    [{name:'LiveDocumentSheet',status:'needs-update',attributes:['enable']}]);

  const same=await dryRun(expected);
  assert.equal(same.changed,false);
  assert.equal(same.registration.status,'up-to-date');

  const reordered=await dryRun(expected.replace(/name="(LiveDocumentSheet)" type="et" url="([^"]+)" enable="true"/,
    "enable='true' url='$2' type='et' name='$1'"));
  assert.equal(reordered.changed,true,'legacy changed remains a byte comparison');
  assert.equal(reordered.registration.status,'up-to-date');
});

test('no XML comments, unknown add-ins, or URL values appear in either dry-run preview',async()=>{
  const sensitive=expected.replace('</jsplugins>',
    '<!-- private-comment --><jspluginonline name="Other" url="https://example.invalid/?token=private-url"/>' +
    '</jsplugins>');
  const configured='http://127.0.0.1:18765/local/private-credential/';
  for(const options of [{baseUrl:configured},{action:'uninstall'}]){
    const result=await dryRun(sensitive,options);
    assert.equal(result.changed,true);
    assert.doesNotMatch(JSON.stringify(result),/private-(?:comment|url|credential)/);
  }
});

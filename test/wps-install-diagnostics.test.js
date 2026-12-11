import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {setLocalTrust} from '../src/local-trust.js';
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

test('authorized registration dry-run through the CLI is up-to-date and contains no key',async()=>{
  const directory=await mkdtemp(path.join(os.tmpdir(),'livedoc-authorized-dry-run-'));
  const env={...process.env,LIVEDOC_HOME:path.join(directory,'runtime'),LIVEDOC_WPS_ADDONS_DIR:directory,LIVEDOC_PORT:'18765'};
  try{
    const key=await setLocalTrust(true,env);
    const file=path.join(directory,'publish.xml');
    const xml=updateWpsPublishXml(null,url+'local/'+key+'/');
    await writeFile(file,xml);
    const out=execFileSync(process.execPath,['src/cli.js','wps','install','--dry-run'],{env,encoding:'utf8'});
    const result=JSON.parse(out);
    assert.equal(result.registration.status,'up-to-date');
    assert.equal(result.changed,false);
    assert(!out.includes(key));
    assert(!('preview' in result));
    assert.equal(await readFile(file,'utf8'),xml);
    assert.deepEqual((await readdir(directory)).sort(),['publish.xml','runtime']);
    const differs=xml.replace('enable="true"','enable="enable_dev"');
    await writeFile(file,differs);
    const preview=execFileSync(process.execPath,['src/cli.js','wps','install','--dry-run'],{env,encoding:'utf8'});
    assert.equal(JSON.parse(preview).registration.status,'needs-update');
    assert(!preview.includes(key));
    assert.equal(await readFile(file,'utf8'),differs);
    assert.deepEqual((await readdir(directory)).sort(),['publish.xml','runtime']);
  }finally{await rm(directory,{recursive:true,force:true});}
});

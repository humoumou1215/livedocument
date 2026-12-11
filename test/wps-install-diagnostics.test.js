import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {setLocalTrust} from '../src/local-trust.js';
import {mkdtemp,readFile,readdir,rm,writeFile} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {test} from 'node:test';
import {updateWpsPublishXml,writeWpsPublish} from '../src/wps-install.js';

const url='http://127.0.0.1:18765/wps-addon/';
const target=url+'local/'+'a'.repeat(64)+'/';
const expected=updateWpsPublishXml(null,target);

async function dryRun(current, options={}){
  const directory=await mkdtemp(path.join(os.tmpdir(),'livedoc-diagnostic-'));
  const file=path.join(directory,'publish.xml');
  try{
    if(current!==null)await writeFile(file,current);
    const result=await writeWpsPublish({directory,baseUrl:target,dryRun:true,...options});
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

  const mismatch=await dryRun(expected.replace('type="et" url="'+target+'" enable="true"','type="et" url="'+target+'" enable="enable_dev"'));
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
  const differentKey='c'.repeat(64);
  const configured=url+'local/'+differentKey+'/';
  for(const options of [{baseUrl:configured},{action:'uninstall'}]){
    const result=await dryRun(sensitive,options);
    assert.equal(result.changed,true);
    assert.doesNotMatch(JSON.stringify(result),/private-(?:comment|url)|[ac]{64}/);
  }
});

test('authorized registration dry-run through the CLI is up-to-date and contains no key',async()=>{
  const directory=await mkdtemp(path.join(os.tmpdir(),'livedoc-authorized-dry-run-'));
  const env={...process.env,LIVEDOC_HOME:path.join(directory,'runtime'),LIVEDOC_WPS_ADDONS_DIR:directory,LIVEDOC_PORT:'18765'};
  try{
    const shim=path.join(directory,'mac.cjs');
    await writeFile(shim,"Object.defineProperty(process,'platform',{value:'darwin'});");
    const cli=['--require',shim,'src/cli.js','wps','install','--dry-run'];
    const key=await setLocalTrust(true,env,'darwin');
    const file=path.join(directory,'publish.xml');
    const xml=updateWpsPublishXml(null,url+'local/'+key+'/');
    await writeFile(file,xml);
    const out=execFileSync(process.execPath,cli,{env,encoding:'utf8'});
    const result=JSON.parse(out);
    assert.equal(result.registration.status,'up-to-date');
    assert.equal(result.changed,false);
    assert(!out.includes(key));
    assert(!('preview' in result));
    assert.equal(await readFile(file,'utf8'),xml);
    assert.deepEqual((await readdir(directory)).sort(),['mac.cjs','publish.xml','runtime']);
    const differs=xml.replace('enable="true"','enable="enable_dev"');
    await writeFile(file,differs);
    const preview=execFileSync(process.execPath,cli,{env,encoding:'utf8'});
    assert.equal(JSON.parse(preview).registration.status,'needs-update');
    assert(!preview.includes(key));
    assert.equal(await readFile(file,'utf8'),differs);
    assert.deepEqual((await readdir(directory)).sort(),['mac.cjs','publish.xml','runtime']);
  }finally{await rm(directory,{recursive:true,force:true});}
});

test('managed retired contexts are reported, but never placed in the preview',async()=>{
  const legacy=expected.replace('</jsplugins>', '<jspluginonline name="LiveDocumentWriter" type="wps" url="https://example.invalid/private-url"/>\n</jsplugins>');
  const result=await dryRun(legacy);
  assert.equal(result.registration.status,'needs-update');
  assert.deepEqual(result.registration.entries,[{name:'LiveDocumentSheet',status:'up-to-date'},
    {name:'LiveDocumentWriter',status:'needs-update',reason:'legacy-registration'}]);
  assert.doesNotMatch(result.preview,/LiveDocumentWriter|private-url/);
});

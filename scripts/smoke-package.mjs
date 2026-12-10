import {mockWps} from './mock-wps.mjs';
import assert from 'node:assert/strict';
import {execFile} from 'node:child_process';
import {mkdtemp,mkdir,readFile,writeFile,rm,copyFile} from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {promisify} from 'node:util';

const root=await mkdtemp(path.join(os.tmpdir(),'livedoc-package-'));
const home=path.join(root,'state');
const project=path.join(root,'consumer');
await mkdir(project);
const env={...process.env,LIVEDOC_HOME:home,LIVEDOC_PORT:'0',LIVEDOC_WPS_ADDONS_DIR:path.join(root,'wps'),npm_config_cache:path.join(root,'npm-cache')};
delete env.LIVEDOC_TLS_CERT;
delete env.LIVEDOC_TLS_KEY;
const exec=promisify(execFile);
const npm=(args,cwd=process.cwd())=>exec(process.execPath,[process.env.npm_execpath,...args],{env,cwd,timeout:40_000});
function cli(...args){
  return process.platform==='win32'
    ? exec('cmd.exe',['/d','/c','node_modules\\.bin\\livedoc.cmd',...args],{env,cwd:project,timeout:12_000})
    : exec(path.join(project,'node_modules','.bin','livedoc'),args,{env,cwd:project,timeout:12_000});
}
const json=async(...args)=>JSON.parse((await cli(...args)).stdout);
const supported=['win32','darwin'].includes(process.platform);
let started=false;
try {
  const [pack]=JSON.parse((await npm(['pack','--json','--pack-destination',root])).stdout);
  for(const file of ['adapters/office/manifest.xml','adapters/wps/index.html','src/bridge/icon.png','samples/wps-selection.js','skills/livedocument/SKILL.md']) {
    assert.ok(pack.files.some(f=>f.path===file),`Missing packaged file: ${file}`);
  }
  assert.ok(pack.files.every(f=>!/(^|\/)(\.git|\.github|test|\.npmrc)(\/|$)/.test(f.path)));
  const bundled=pack.files.filter(f=>f.path.startsWith('node_modules/'));
  assert.ok(bundled.some(f=>f.path.endsWith('.wasm')));
  assert.ok(bundled.every(f=>/^node_modules\/(quickjs-emscripten-core|@jitl\/quickjs-(ffi-types|wasmfile-release-asyncify))\//.test(f.path)));
  await npm(['install','--offline','--ignore-scripts','--no-audit','--no-fund','--prefix',project,path.join(root,pack.filename)],project);
  assert.equal((await cli('--version')).stdout.trim(),pack.version);
  assert.match((await cli('help')).stdout,/livedoc skill/);
  assert.match((await cli('wps','help')).stdout,/--trust-local-agent/);
  assert.match((await cli('wps','op','--help')).stdout,/--values-file FILE/);
  assert.match((await cli('wps','run','--help')).stdout,/--file SCRIPT/);
  await writeFile(path.join(project,'script.js'),'return 42');
  if(supported)assert.equal((await json('wps','doctor')).state,'RUNTIME_UNREACHABLE');
  const skillPath=path.join(project,'node_modules',...pack.name.split('/'),'skills','livedocument','SKILL.md');
  const installedSkill=await readFile(skillPath,'utf8');
  assert.match(installedSkill,/^---\r?\nname: livedocument\r?\ndescription:/);
  assert.equal((await cli('skill')).stdout,installedSkill);
  const state=await json('start');started=true;
  assert.equal(state.version,pack.version);
  assert.equal((await json('status')).port,state.port);
  await assert.rejects(()=>json('wps','run','--target','missing','--book','1','--file','script.js'),/Target not found/);
  assert.equal((await json('start')).alreadyRunning,true);
  const base=`http://127.0.0.1:${state.port}`;
  assert.equal((await fetch(base+'/wps-addon/')).status,410);
  assert.equal((await fetch(base+'/bridge/wps.html')).status,410);
  for(const asset of ['/bridge/wps-startup.js','/bridge/office.html','/bridge/panel.js','/bridge/client.js','/bridge/icon.png']){
    assert.equal((await fetch(base+asset)).status,200,asset);
  }
  const {code}=await json('pair');
  async function post(route,body,token){
    const response=await fetch(base+route,{method:'POST',headers:{'Content-Type':'application/json',...(token?{Authorization:`Bearer ${token}`}:{})},body:JSON.stringify(body),signal:AbortSignal.timeout(8000)});
    assert.equal(response.status,200,route);
    return response.json();
  }
  const staleWps=await fetch(base+'/v1/pair',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({code,host:'wps',kind:'spreadsheet'})});
  assert.equal((await staleWps.json()).error.code,'WPS_MANUAL_PAIR_DISABLED');
  const {targetId,bridgeToken}=await post('/v1/pair',{code,host:'office',kind:'spreadsheet',name:'mock.xlsx'});
  assert.equal((await json('targets')).targets[0].id,targetId);
  // Invoke the installed shim; the mock host performs the protocol, not Office UI.
  await writeFile(path.join(project,'demo.js'),'return 42');
  const running=json('exec','--target',targetId,'--file','demo.js');
  running.catch(()=>{});
  const {job}=await post('/v1/bridge/next',{targetId},bridgeToken);
  assert.equal(job.code,'return 42');
  await post('/v1/bridge/result',{targetId,id:job.id,ok:true,result:42},bridgeToken);
  assert.equal((await running).result,42);
  const {localTrustKey,setLocalTrust}=await import('../src/local-trust.js');
  const {writeWpsPublish}=await import('../src/wps-install.js');
  let installKey;
  if(supported) {
    assert.equal((await json('wps','doctor')).state,'TRUST_NOT_ENABLED');
    assert.equal((await json('wps','install','--dry-run')).changed,true);
    await assert.rejects(()=>json('wps','install'),/one-time approval/);
    const grant=await json('wps','install','--trust-local-agent');
    assert.equal(grant.ok,true);
    assert.equal((await json('wps','doctor')).state,'WPS_NOT_CONNECTED');
    installKey=await localTrustKey(env);
    assert.match(installKey,/^[a-f0-9]{64}$/);
    assert.ok(!JSON.stringify(grant).includes(installKey));
  } else {
    installKey=await setLocalTrust(true,env);
    await writeWpsPublish({directory:env.LIVEDOC_WPS_ADDONS_DIR,baseUrl:base+'/wps-addon/local/'+installKey+'/'});
  }
  const localPath=base+'/wps-addon/local/'+installKey+'/';
  assert.match((await fetch(localPath)).headers.get('content-type'),/text\/html/);
  const ribbon=await (await fetch(localPath+'ribbon.xml')).text();
  assert.doesNotMatch(ribbon,/Connect CLI|LiveDocumentConnect/);
  assert.match(ribbon,/LiveDocumentStartup/);
  const connected=await fetch(base+'/v1/wps/local-attach',{method:'POST',headers:{'Content-Type':'application/json',Origin:base},body:JSON.stringify({installKey})});
  assert.equal(connected.status,200);
  const {targetId:wpsTarget,bridgeToken:wpsToken}=await connected.json();
  if(supported)assert.equal((await json('wps','doctor')).state,'CONNECTED');
  const {makeWorkbookOperations}=await import('../src/bridge/workbook-ops.js');
  const makeBook=(Name,n)=>{const cell={Value2:n};
    return {Name,FullName:'C:/test/'+Name,cell,Worksheets:{Count:1,Item:()=>({Name:'Sheet1',Range:()=>cell})}};};
  const a=makeBook('example.xlsx',20), b=makeBook('leave-alone.xlsx',99);
  const mock=mockWps([a,b]);
  const host=makeWorkbookOperations(mock.host);
  async function cycle(){
    const {job}=await post('/v1/bridge/next',{targetId:wpsTarget},wpsToken);
    let payload;
    try{payload={ok:true,result:await host(job.operation)};}
    catch(e){payload={ok:false,error:e.message};}
    await post('/v1/bridge/result',{targetId:wpsTarget,id:job.id,...payload},wpsToken);
  }
  const inventory=json('wps','op','--target',wpsTarget,'--kind','workbooks');
  inventory.catch(()=>{});
  await cycle();
  const [first,other]=(await inventory).result;
  assert.equal(first.name,'example.xlsx');
  assert.equal(other.name,'leave-alone.xlsx');
  await writeFile(path.join(project,'script.js'),"const r=Workbook.Worksheets.Item('Sheet1').Range('A1'); r.Value2+=22; return r.Value2");
  const task=()=>json('wps','run','--target',wpsTarget,'--book',first.id,'--file','script.js');
  const write=task();write.catch(()=>{});
  for(let i=0;i<4;i++)await cycle();
  assert.equal((await write).result,42);
  assert.equal(a.cell.Value2,42);
  assert.equal(b.cell.Value2,99);
  mock.emit('WorkbookBeforeClose',a);
  mock.setBooks([b]);
  const stale=task(); const rejected=assert.rejects(stale,/Workbook is no longer open/);
  await cycle(); await rejected;
  assert.equal((await json('wps','revoke')).ok,true);
  await assert.rejects(task,/trust revoked/i);
  if(supported)assert.equal((await json('wps','doctor')).state,'TRUST_NOT_ENABLED');
  assert.equal((await json('stop')).ok,true);
  started=false;
  if(process.env.LIVEDOC_TESTED_PACK_DIR){
    const dir=path.resolve(process.env.LIVEDOC_TESTED_PACK_DIR);
    await mkdir(dir,{recursive:true});
    await copyFile(path.join(root,pack.filename),path.join(dir,pack.filename));
    await writeFile(path.join(dir,'pack.json'),JSON.stringify(pack));
  }
  console.log(`Verified ${pack.name}@${pack.version}: offline tarball install, installed shim, runtime lifecycle/assets, WPS dry-run/install/uninstall, mock-host Office pairing and WPS local onboarding/edit/revoke.`);
}finally{
  if(started)await json('stop').catch(()=>{});
  await rm(root,{recursive:true,force:true});
}

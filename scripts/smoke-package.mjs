import assert from 'node:assert/strict';
import {execFile} from 'node:child_process';
import {mkdtemp,mkdir,readFile,writeFile,rm} from 'node:fs/promises';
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
let started=false;
try {
  const [pack]=JSON.parse((await npm(['pack','--json','--pack-destination',root])).stdout);
  for(const file of ['adapters/office/manifest.xml','adapters/wps/index.html','src/bridge/icon.png','samples/wps-selection.js','skills/livedocument/SKILL.md']) {
    assert.ok(pack.files.some(f=>f.path===file),`Missing packaged file: ${file}`);
  }
  assert.ok(pack.files.every(f=>!/(^|\/)(\.git|\.github|node_modules|test|\.npmrc)(\/|$)/.test(f.path)));
  await npm(['install','--offline','--ignore-scripts','--no-audit','--no-fund','--prefix',project,path.join(root,pack.filename)],project);
  assert.equal((await cli('--version')).stdout.trim(),pack.version);
  assert.match((await cli('help')).stdout,/livedoc skill/);
  assert.match((await cli('wps','help')).stdout,/--trust-local-agent/);
  assert.match((await cli('wps','op','--help')).stdout,/--values-file FILE/);
  const skillPath=path.join(project,'node_modules',...pack.name.split('/'),'skills','livedocument','SKILL.md');
  const installedSkill=await readFile(skillPath,'utf8');
  assert.match(installedSkill,/^---\r?\nname: livedocument\r?\ndescription:/);
  assert.equal((await cli('skill')).stdout,installedSkill);
  const state=await json('start');started=true;
  assert.equal(state.version,pack.version);
  assert.equal((await json('status')).port,state.port);
  assert.equal((await json('start')).alreadyRunning,true);
  const base=`http://127.0.0.1:${state.port}`;
  assert.equal((await fetch(base+'/wps-addon/')).headers.get('content-type'),'text/html; charset=utf-8');
  for(const asset of ['/wps-addon/','/wps-addon/main.js','/wps-addon/ribbon.xml','/bridge/wps.html','/bridge/office.html','/bridge/panel.js','/bridge/client.js','/bridge/icon.png']){
    assert.equal((await fetch(base+asset)).status,200,asset);
  }
  assert.equal((await json('wps','install','--dry-run')).changed,true);
  assert.match(await readFile((await json('wps','install')).file,'utf8'),new RegExp(`127\\.0\\.0\\.1:${state.port}/wps-addon/`));
  assert.equal((await json('wps','uninstall')).changed,true);
  const {code}=await json('pair');
  async function post(route,body,token){
    const response=await fetch(base+route,{method:'POST',headers:{'Content-Type':'application/json',...(token?{Authorization:`Bearer ${token}`}:{})},body:JSON.stringify(body),signal:AbortSignal.timeout(8000)});
    assert.equal(response.status,200,route);
    return response.json();
  }
  const {targetId,bridgeToken}=await post('/v1/pair',{code,host:'wps',kind:'spreadsheet',name:'mock.xlsx'});
  assert.equal((await json('targets')).targets[0].id,targetId);
  // Invoke the installed shim; the mock host performs the protocol, not Office UI.
  await writeFile(path.join(project,'demo.js'),'return 42');
  const running=json('exec','--target',targetId,'--file','demo.js');
  running.catch(()=>{});
  const {job}=await post('/v1/bridge/next',{targetId},bridgeToken);
  assert.equal(job.code,'return 42');
  await post('/v1/bridge/result',{targetId,id:job.id,ok:true,result:42},bridgeToken);
  assert.equal((await running).result,42);
  assert.equal((await json('stop')).ok,true);
  started=false;
  console.log(`Verified ${pack.name}@${pack.version}: offline tarball install, installed shim, runtime lifecycle/assets, WPS dry-run/install/uninstall, mock-host pair and exec.`);
}finally{
  if(started)await json('stop').catch(()=>{});
  await rm(root,{recursive:true,force:true});
}

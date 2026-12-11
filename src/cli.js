#!/usr/bin/env node
import fs from 'node:fs/promises';
import {createHash,randomUUID} from 'node:crypto';
import {spawn} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {createRuntime} from './runtime.js';
import {wpsDoctor} from './wps-doctor.js';
import {loadState, DEFAULT_PORT} from './settings.js';
import {writeWpsPublish} from './wps-install.js';

import {setLocalTrust,localTrustKey,auditPath,audit} from './local-trust.js';
import {validateOperation} from './bridge/workbook-ops.js';

const {version} = JSON.parse(await fs.readFile(new URL('../package.json', import.meta.url), 'utf8'));

const usage=`Live Document CLI (Node.js 20+)
Usage:
  livedoc help                  Show CLI commands
  livedoc skill                 Print the bundled instructions for an Agent
  livedoc wps help              Show WPS setup and operation commands
  livedoc --version             Print package version
  livedoc start                 Start local runtime in background
  livedoc serve                 Run runtime in foreground
  livedoc stop                  Stop local runtime
  livedoc status                Runtime status
  livedoc pair                  Generate one-time pairing code for Office bridge
  livedoc wps install           Register WPS Writer, Spreadsheets and Presentation add-ins
  livedoc wps uninstall         Remove Live Document WPS registrations only
  livedoc wps install --dry-run  Show resulting publish.xml without writing
  livedoc wps install --trust-local-agent  One-time consent for trusted local CLI agents to read/write all open WPS spreadsheets
  livedoc wps revoke            Disable the one-time WPS agent grant without uninstalling
  livedoc wps op --target ID --kind workbooks|sheets|selection|read|write
                --book ID --sheet NAME --range A1:B2 [--values-file values.json]
  livedoc wps run --target ID --book BOOK --file SCRIPT.js
  livedoc wps doctor            Diagnose runtime, registration and WPS connectivity
  livedoc wps logs              Show the local JSONL audit path
  livedoc targets               List active Office contexts
  livedoc exec --target ID --code 'return Application.Selection.Address()'
  livedoc exec --target ID --file script.js [--timeout 30000]
  livedoc exec --target ID --stdin [--timeout 30000]

Config: LIVEDOC_PORT (default 18765), LIVEDOC_HOME, LIVEDOC_TLS_CERT and LIVEDOC_TLS_KEY.
Output: JSON on stdout; errors on stderr. Use 'wps run' for local workbook scripts.
`;
const wpsUsage=`WPS commands:
  livedoc wps install --dry-run
  livedoc wps install [--trust-local-agent]
  livedoc wps uninstall
  livedoc wps revoke
  livedoc wps doctor
  livedoc wps logs
  livedoc wps op --help
  livedoc wps run --help

`+ 'The trust flag is for a one-time decision by the Windows user. It enables\n'+
  'bounded operations on all open WPS workbooks without manual pairing.\n';
const operationUsage=`WPS workbook operations (use local-wps target from livedoc targets):
  livedoc wps op --target ID --kind workbooks
  livedoc wps op --target ID --kind sheets --book BOOK
  livedoc wps op --target ID --kind selection --book BOOK
  livedoc wps op --target ID --kind read --book BOOK --sheet NAME --range A1:B2
  livedoc wps op --target ID --kind write --book BOOK --sheet NAME --range A1:B2 --values-file FILE

BOOK comes from workbooks. Selection requires that workbook to be active.
FILE contains a rectangular 2D JSON array matching the range. Only literal
values are accepted. Use livedoc skill for the Agent workflow.
`;
const scriptUsage=`Run JavaScript against one open WPS workbook (no extra pairing):
  livedoc wps run --target ID --book BOOK --file SCRIPT.js [--timeout 30000]
  livedoc wps run --target ID --book BOOK --stdin [--timeout 30000]

Use a synchronous JavaScript function body returning JSON. Workbook is the
only WPS object provided. See livedoc skill for supported members and examples.
Use disposable workbooks first; a script error does not roll back prior calls.
`;
const option=(args,key)=>{const i=args.indexOf(key);return i>=0?args[i+1]:undefined;};
async function readStdin(){let s='';for await(const c of process.stdin){s+=c;if(s.length>128*1024)throw Error('Input too large');}return s;}
async function connect(path,method='GET',data,signal,state) {
  const s=state??await loadState();const url=`${s.https?'https':'http'}://127.0.0.1:${s.port}${path}`;
  const response=await fetch(url,{method,headers:{Authorization:`Bearer ${s.token}`,'Content-Type':'application/json'},body:data?JSON.stringify(data):undefined,signal:signal??AbortSignal.timeout(135_000)});
  const result=await response.json();if(!response.ok||!result.ok){const e=new Error(result.error?.message||`HTTP ${response.status}`);e.code=result.error?.code;throw e;}return result;
}
async function main(){
  const [cmd,...args]=process.argv.slice(2);
  if(!cmd||['help','-h','--help'].includes(cmd)){process.stdout.write(usage);return;}
  if(cmd==='skill'){process.stdout.write(await fs.readFile(new URL('../skills/livedocument/SKILL.md',import.meta.url),'utf8'));return;}
  if(cmd==='--version'||cmd==='-v'){console.log(version);return;}
  if(cmd==='serve') {
    const cert=process.env.LIVEDOC_TLS_CERT,key=process.env.LIVEDOC_TLS_KEY;
    if(Boolean(cert)!==Boolean(key))throw Error('LIVEDOC_TLS_CERT and LIVEDOC_TLS_KEY must both be provided');
    const r=createRuntime({port:Number(process.env.LIVEDOC_PORT||DEFAULT_PORT),tls:cert?{cert,key}:undefined});
    const s=await r.start();console.log(JSON.stringify({ok:true,pid:process.pid,url:s.url}));
    const shutdown=()=>r.stop().then(()=>process.exit(0)).catch(e=>{console.error(e);process.exit(1);});
    process.once('SIGINT',shutdown);process.once('SIGTERM',shutdown);return;
  }
  if(cmd==='start') {
    try{const s=await connect('/v1/status');console.log(JSON.stringify({...s,alreadyRunning:true}));return;}catch{}
    const child=spawn(process.execPath,[fileURLToPath(new URL('./cli.js',import.meta.url)),'serve'],{detached:true,stdio:'ignore',env:process.env});child.unref();
    for(let i=0;i<40;i++) {await new Promise(r=>setTimeout(r,100));try{const s=await connect('/v1/status');console.log(JSON.stringify({...s,url:`${process.env.LIVEDOC_TLS_CERT?'https':'http'}://127.0.0.1:${s.port}`}));return;}catch{}}
    throw Error('Runtime did not start; run `livedoc serve` to inspect the error');
  }
  if(cmd==='wps') {
    const action=args[0];
    if(!action||['help','-h','--help'].includes(action)){process.stdout.write(wpsUsage);return;}
    if(action==='op'&&['help','-h','--help'].includes(args[1])){process.stdout.write(operationUsage);return;}
    if(action==='run'){
      if(args.slice(1).some(x=>['help','-h','--help'].includes(x))){process.stdout.write(scriptUsage);return;}
      const targetId=option(args,'--target'), book=option(args,'--book');
      const file=option(args,'--file'), stdin=args.includes('--stdin');
      if(!book||!targetId||Number(Boolean(file))+Number(stdin)!==1)
        throw Error('Provide --target, --book and exactly one of --file or --stdin');
      const timeoutMs=Number(option(args,'--timeout')??30_000);
      const {runWorkbookScript,validateScript}=await import('./wps-script.js');
      const code=stdin?await readStdin():await fs.readFile(file,'utf8');
      validateScript(code,book,timeoutMs);
      const scriptId=randomUUID();
      const record={operation:'script',scriptId,targetId,book,sha256:createHash('sha256').update(code).digest('hex')};
      try{await audit(process.env,{...record,event:'requested'});}
      catch{throw Error('Audit log unavailable; script not started');}
      let result, failure;
      try{
        result=await runWorkbookScript({code,book,timeoutMs,send:async(operation,remaining)=>{
          const reply=await connect('/v1/wps/operation','POST',{targetId,operation,scriptId,deadlineAt:Date.now()+remaining},
            AbortSignal.timeout(remaining));
          return reply.result;
        }});
      }catch(err){failure=err;}
      try{await audit(process.env,{...record,event:'finished',ok:!failure});}
      catch{throw Error('Script outcome could not be logged. Check the workbook before retrying');}
      if(failure)throw failure;
      console.log(JSON.stringify({ok:true,result,scriptId}));return;
    }
    const dryRun=args.includes('--dry-run'),grant=args.includes('--trust-local-agent');
    if(action==='doctor'){console.log(JSON.stringify(await wpsDoctor({connect,version})));return;}
    if(action==='logs'){console.log(JSON.stringify({ok:true,path:auditPath(process.env)}));return;}
    if(action==='revoke'){await setLocalTrust(false);console.log(JSON.stringify({ok:true,revoked:true}));return;}
    if(action==='op'){
      const operation={kind:option(args,'--kind')};
      for(const key of ['book','sheet','range']){const value=option(args,'--'+key);if(value!==undefined)operation[key]=value;}
      const file=option(args,'--values-file');
      if(file)operation.values=JSON.parse(await fs.readFile(file,'utf8'));
      validateOperation(operation);
      const targetId=option(args,'--target');
      if(!targetId)throw Error('Use --target with the local-wps ID from livedoc targets');
      console.log(JSON.stringify(await connect('/v1/wps/operation','POST',{targetId,operation})));return;
    }
    if(!['install','uninstall'].includes(action))throw Error('Expected livedoc wps install|uninstall|op|run|logs|revoke');
    if(grant&&process.platform!=='win32')throw Error('Local-agent WPS installation is currently Windows-only');
    let url=`http://127.0.0.1:${Number(process.env.LIVEDOC_PORT||DEFAULT_PORT)}/wps-addon/`;
    try{
      const st=grant&&!dryRun?await connect('/v1/status'):await loadState();
      if(grant&&!dryRun&&st.version!==version)throw Error('runtime version mismatch');
      url=`${st.https?'https':'http'}://127.0.0.1:${st.port}/wps-addon/`;
    }catch{
      if(grant&&!dryRun)throw Error('Start the matching runtime first. Run livedoc wps doctor to diagnose.');
    }
    if(!dryRun&&action==='uninstall')await setLocalTrust(false);
    if(action==='install'){
      const key=grant&&!dryRun?await setLocalTrust(true):await localTrustKey(process.env);
      // Compare the real desired registration; the installer emits a redacted preview.
      if(key||grant)url+='local/'+(key??'INSTALL_KEY_REDACTED')+'/';
    }
    const result=await writeWpsPublish({action,baseUrl:url,dryRun});
    console.log(JSON.stringify({ok:true,...result,...grant&&{localAgentTrust:!dryRun,scope:'all open WPS spreadsheets; scripts can read and make supported edits to their selected workbook'}}));return;
  }
  if(cmd==='stop'){console.log(JSON.stringify(await connect('/v1/stop','POST',{})));return;}
  if(cmd==='status'){
    let state;
    try{state=await loadState();}
    catch(e){
      if(e.code!=='ENOENT')throw e;
      throw Object.assign(Error('Runtime is not running. Run `livedoc start` to start it.'),{code:'RUNTIME_NOT_RUNNING'});
    }
    console.log(JSON.stringify(await connect('/v1/status','GET',undefined,undefined,state)));return;
  }
  if(cmd==='pair'){console.log(JSON.stringify(await connect('/v1/pair-code','POST',{})));return;}
  if(cmd==='targets'){console.log(JSON.stringify(await connect('/v1/targets')));return;}
  if(cmd==='exec') {
    const targetId=option(args,'--target'), codeFlag=option(args,'--code'), file=option(args,'--file'), stdin=args.includes('--stdin');
    const count=Number(codeFlag!==undefined)+Number(file!==undefined)+Number(stdin);
    if(!targetId||count!==1)throw Error('Provide --target and exactly one of --code, --file or --stdin');
    const code=codeFlag??(file?await fs.readFile(file,'utf8'):await readStdin());
    const timeoutMs=Number(option(args,'--timeout')||30_000);
    if(!Number.isFinite(timeoutMs)||timeoutMs<1000||timeoutMs>120000)throw Error('Timeout must be 1000..120000 ms');
    const result=await connect('/v1/execute','POST',{targetId,code,timeoutMs});console.log(JSON.stringify(result));return;
  }
  throw Error(`Unknown command ${cmd}. Run livedoc help.`);
}
main().catch(e=>{console.error(JSON.stringify({ok:false,error:{code:e.code||'CLI_ERROR',message:e.message}}));process.exitCode=1;});

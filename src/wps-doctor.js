import path from 'node:path';
import fs from 'node:fs/promises';
import {localTrustKey} from './local-trust.js';
import {wpsAddonDirectory,hasLocalSheetRegistration,supportedWpsPlatform} from './wps-install.js';

export async function wpsDoctor({connect,version,platform=process.platform,env=process.env}) {
  const result=(state,next,details={})=>({ok:true,state,next,...details});
  if (!supportedWpsPlatform(platform)) return result('UNSUPPORTED_PLATFORM','Run on the Windows or macOS machine and account that runs WPS Spreadsheets.');
  let runtime;
  try{ runtime=await connect('/v1/status'); }
  catch { return result('RUNTIME_UNREACHABLE','Run livedoc start. If it fails, run livedoc serve to see the port or permission error.'); }
  if(runtime.version!==version) return result('RUNTIME_VERSION_MISMATCH','Stop the older runtime with livedoc stop, then run livedoc start.',{cliVersion:version,runtimeVersion:runtime.version});
  const key=await localTrustKey(env,platform);
  if(!key) return result('TRUST_NOT_ENABLED','The local user can run livedoc wps install --trust-local-agent once, then fully exit and reopen WPS.');
  const file=path.join(wpsAddonDirectory(platform,env),'publish.xml');
  let xml;
  try{ xml=await fs.readFile(file,'utf8'); }
  catch(e){
    if(e.code!=='ENOENT') return result('REGISTRATION_UNREADABLE','Check the local user account’s access to the WPS add-in registration.');
  }
  if (!hasLocalSheetRegistration(xml,runtime.port,key,runtime.https))
    return result('REGISTRATION_MISMATCH','Have the local user rerun livedoc wps install --trust-local-agent on this runtime, then fully restart WPS.');
  let targets;
  try{targets=(await connect('/v1/targets')).targets.filter(t=>t.mode==='local-wps').map(t=>t.id);}
  catch{return result('RUNTIME_UNREACHABLE','The runtime stopped or restarted during the check. Run livedoc start and retry doctor.');}
  if(!targets.length) return result('WPS_NOT_CONNECTED','Open the intended workbook in WPS Spreadsheets. Fully quit and relaunch WPS with livedoc running. If still disconnected, check WPS edition/version and whether JS add-ins are enabled.');
  return result('CONNECTED','List workbooks for the target and use its current workbook ID. If the requested file is missing, ask the user to open it.',{targets});
}

import {randomBytes,timingSafeEqual} from 'node:crypto';
import path from 'node:path';
import fs from 'node:fs/promises';
import {stateDirectory} from './settings.js';

const grant=env=>path.join(stateDirectory(env),'wps-local-trust.json');
export function auditPath(env){return path.join(stateDirectory(env),'wps-audit.jsonl');}
export async function setLocalTrust(value, env=process.env, platform=process.platform){
  if(!value){await fs.rm(grant(env),{force:true});return;}
  const existing=await localTrustKey(env,platform);
  if(existing)return existing;
  const key=randomBytes(32).toString('hex');
  await fs.mkdir(stateDirectory(env),{recursive:true,mode:0o700});
  const temporary=grant(env)+'.'+process.pid+'.tmp';
  try{
    await fs.writeFile(temporary,JSON.stringify({policy:2,wpsAllOpenWorkbooks:true,platform,key}),{flag:'wx',mode:0o600});
    await fs.rename(temporary,grant(env));
  }finally{await fs.rm(temporary,{force:true});}
  return key;
}
export async function localTrustKey(env,platform=process.platform){
  try{
    const data=JSON.parse(await fs.readFile(grant(env),'utf8'));
    if(data.policy!==2||typeof data.key!=='string'||!/^[a-f0-9]{64}$/.test(data.key))return null;
    const platformGrant=data.wpsAllOpenWorkbooks===true&&data.platform===platform;
    const priorWindowsGrant=platform==='win32'&&data.windowsWpsAllOpenWorkbooks===true&&data.platform===undefined;
    return platformGrant||priorWindowsGrant?data.key:null;
  }catch{return null;}
}
export async function hasLocalTrust(env,key){
  const actual=await localTrustKey(env);
  return Boolean(actual&&typeof key==='string'&&/^[a-f0-9]{64}$/.test(key)&&timingSafeEqual(Buffer.from(actual),Buffer.from(key)));
}
export async function audit(env,entry){
  const handle=await fs.open(auditPath(env),'a',0o600);
  try{await handle.appendFile(JSON.stringify({at:new Date().toISOString(),...entry})+'\n');await handle.sync();}
  finally{await handle.close();}
}

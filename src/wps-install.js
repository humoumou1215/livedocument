import os from 'node:os';
import path from 'node:path';
import fs from 'node:fs/promises';

const MANAGED=new Map([['LiveDocumentWriter','wps'],['LiveDocumentSheet','et'],['LiveDocumentSlide','wpp']]);
const SHEET='LiveDocumentSheet';
const WPS_ADDON_PATH=/^\/wps-addon\/local\/(?:[a-f0-9]{64}|INSTALL_KEY_REDACTED)\/$/;
export const supportedWpsPlatform=platform=>platform==='win32'||platform==='darwin';
export function wpsAddonDirectory(platform=process.platform,env=process.env,home=os.homedir()){
  if(env.LIVEDOC_WPS_ADDONS_DIR)return path.resolve(env.LIVEDOC_WPS_ADDONS_DIR);
  if(platform==='win32')return path.join(env.APPDATA||path.join(home,'AppData','Roaming'),'kingsoft','wps','jsaddons');
  if(platform==='darwin')return path.join(home,'Library','Containers','com.kingsoft.wpsoffice.mac','Data','.kingsoft','wps','jsaddons');
  return path.join(home,'.local','share','Kingsoft','wps','jsaddons');
}
function xmlEscape(s){return s.replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;').replaceAll('>','&gt;');}
function attribute(element,key){
  for(const [,name,,value] of element.matchAll(/\s+([\w:-]+)\s*=\s*(["'])(.*?)\2/gs)){
    if(name.toLowerCase()===key)return value;
  }
}
function sheetEntry(url){return `  <jspluginonline name="${SHEET}" type="et" url="${url}" enable="true"/>`;}
const registrationAttributes=['type','url','enable'];
const xmlEntities={amp:'&',quot:'"',apos:"'",lt:'<',gt:'>'};
function registrations(xml){
  const found=new Map();
  const text=(xml??'').replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>/g,'');
  for(const match of text.matchAll(/<jspluginonline\s+((?:"[^"]*"|'[^']*'|[^"'<>])*)\/\s*>/gi)){
    const fields=Object.create(null);
    for(const [,key,,value] of match[1].matchAll(/(?:^|\s+)([\w:-]+)\s*=\s*(["'])(.*?)\2/gs)){
      fields[key.toLowerCase()]=value.replace(/&(amp|quot|apos|lt|gt);/g,(_,key)=>xmlEntities[key]);
    }
    if(fields.name!==SHEET&&(!MANAGED.has(fields.name)||MANAGED.get(fields.name)!==fields.type))continue;
    const entries=found.get(fields.name)??[];
    entries.push(fields);
    found.set(fields.name,entries);
  }
  return found;
}
function registrationDiagnostics(current,next){
  const existing=registrations(current), desired=registrations(next);
  const sheet=(()=>{
    const name=SHEET;
    const matches=existing.get(name);
    if(!matches)return {name,status:'missing'};
    if(matches.length!==1)return {name,status:'needs-update',reason:'duplicate-registration'};
    const attributes=registrationAttributes.filter(key=>matches[0][key]!==desired.get(name)?.at(-1)?.[key]);
    return attributes.length?{name,status:'needs-update',attributes}:{name,status:'up-to-date'};
  })();
  const entries=[sheet];
  for(const name of MANAGED.keys()){
    if(name!==SHEET&&existing.has(name))entries.push({name,status:'needs-update',reason:'legacy-registration'});
  }
  const status=entries.some(entry=>entry.status==='missing')?'missing':
    entries.some(entry=>entry.status==='needs-update')?'needs-update':'up-to-date';
  return {status,entries};
}
export function updateWpsPublishXml(existing,baseUrl,action='install'){
  if(!['install','uninstall'].includes(action))throw Error('Invalid action');
  const original=existing?.trim()||'<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n</jsplugins>';
  if((original.match(/<jsplugins(?:\s[^>]*)?>/gi)||[]).length!==1 || (original.match(/<\/jsplugins>/gi)||[]).length!==1)throw Error('Unrecognized publish.xml: must have exactly one jsplugins root; no file changed');
  // Do not treat examples in comments or unrelated registrations as ours.
  const pattern=/<!--[\s\S]*?-->|<jspluginonline\s+(?:"[^"]*"|'[^']*'|[^"'<>])*\/\s*>/gi;
  let filtered=original.replace(pattern,element=>{
    if(element.startsWith('<!--'))return element;
    const name=attribute(element,'name'),type=attribute(element,'type');
    return MANAGED.get(name)===type&&MANAGED.has(name)?'':element;
  });
  let addition='';
  if(action==='install'){
    const u=new URL(baseUrl);
    if(!['http:','https:'].includes(u.protocol)||u.hostname!=='127.0.0.1'||u.username||u.password||u.search||u.hash)
      throw Error('Only local HTTP(S) WPS add-in URLs are supported');
    if(!WPS_ADDON_PATH.test(u.pathname))throw Error('Use a trusted WPS spreadsheet add-in URL');
    addition='\n'+sheetEntry(xmlEscape(u.href))+'\n';
  }
  filtered=filtered.replace(/\s*<\/jsplugins>/i,`${addition}</jsplugins>`);
  return filtered.endsWith('\n')?filtered:filtered+'\n';
}
export async function writeWpsPublish({action='install',baseUrl,directory=wpsAddonDirectory(),dryRun=false}={}){
  const file=path.join(directory,'publish.xml');let current=null;
  let originalBytes;
  try{originalBytes=await fs.readFile(file);current=originalBytes.toString('utf8');}catch(e){if(e.code!=='ENOENT')throw e;}
  if(action==='uninstall' && current===null)return {file,changed:false,reason:'No publish.xml exists'};
  const next=updateWpsPublishXml(current,baseUrl,action);
  if(dryRun){
    const changed=next!==current;
    return {file,changed,
      ...(action==='install'?{registration:registrationDiagnostics(current,next)}:{}),
      ...(changed?{preview:action==='install'?
        '<jsplugins>\n'+sheetEntry('[redacted]')+'\n</jsplugins>\n':'<jsplugins>\n</jsplugins>\n'}:{})};
  }
  if(next===current)return {file,changed:false};
  if(action==='install'&&new URL(baseUrl).pathname.includes('INSTALL_KEY_REDACTED'))throw Error('Explicit WPS authorization is required');
  await fs.mkdir(directory,{recursive:true});
  let backup=null;
  if(current!==null){
    backup=path.join(directory,`publish.xml.livedoc-backup-${Date.now()}`);
    await fs.writeFile(backup,originalBytes,{flag:'wx',mode:0o600});
  }
  const tmp=path.join(directory,`publish.xml.livedoc-${process.pid}-${Date.now()}.tmp`);
  try{await fs.writeFile(tmp,next,{encoding:'utf8',flag:'wx',mode:0o600});await fs.rename(tmp,file);}
  catch(e){await fs.rm(tmp,{force:true}).catch(()=>{});throw e;}
  return {file,backup,changed:true,action};
}

export function hasLocalSheetRegistration(xml,port,key,https=false) {
  return Boolean(xml?.replace(/<!--[\s\S]*?-->/g,'').match(/<jspluginonline\s+(?:"[^"]*"|'[^']*'|[^"'<>])*\/\s*>/gi)?.some(element=>{
    const attr=name=>attribute(element,name);
    if(attr('name')!==SHEET||attr('type')!=='et'||attr('enable')!=='true')return false;
    try{
      const url=new URL(attr('url'));
      return url.protocol===(https?'https:':'http:')&&url.hostname==='127.0.0.1'&&
        Number(url.port)===port&&url.pathname==='/wps-addon/local/'+key+'/'&&!url.search&&!url.hash;
    }catch{return false;}
  }));
}

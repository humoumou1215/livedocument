import {startBridge,runApprovedJob,verifyPairedDocument} from './client.js';
import {wpsMetadata,wpsIdentity,wpsExecute} from './wps.js';
import {officeMetadata,officeIdentity,officeExecute} from './office.js';

const $=id=>document.getElementById(id);
const isOffice=document.body.dataset.host==='office';
let controller;
function setStatus(s){$('status').textContent=s;}
function approve(job,signal){
  return new Promise(resolve=>{
    if(signal.aborted||Date.now()>=job.deadline){resolve(false);return;}
    const panel=$('approval');
    $('script').textContent=job.code;
    panel.hidden=false;
    const timer=setTimeout(decline,Math.max(0,job.deadline-Date.now()));
    function done(result){
      clearTimeout(timer);
      $('approve').removeEventListener('click',accept);
      $('reject').removeEventListener('click',decline);
      signal.removeEventListener('abort',decline);
      panel.hidden=true;
      $('script').textContent='';
      resolve(result);
    }
    function accept(){done(true);}
    function decline(){done(false);}
    $('approve').addEventListener('click',accept);
    $('reject').addEventListener('click',decline);
    signal.addEventListener('abort',decline,{once:true});
  });
}
async function attach(){
  if(controller)return;
  const code=$('code').value.trim();
  if(!/^\d{8}$/.test(code)){setStatus('Enter the 8-digit code from livedoc pair');return;}
  controller=new AbortController();
  const {signal}=controller;
  $('connect').disabled=true;$('disconnect').disabled=false;
  try{
    let metadata,getIdentity,execute;
    if(isOffice){
      await Office.onReady();
      metadata=officeMetadata(Office);
      getIdentity=()=>officeIdentity(Office);
      execute=(script,verify)=>officeExecute(globalThis,script,metadata.kind,verify);
    }else{
      const getApplication=()=>globalThis.Application || globalThis.wps;
      metadata=wpsMetadata(getApplication());
      getIdentity=()=>wpsIdentity(getApplication());
      execute=script=>wpsExecute(getApplication(),script);
    }
    const pairedIdentity=getIdentity();
    const verify=()=>verifyPairedDocument(getIdentity,pairedIdentity);
    if(signal.aborted)return;
    await startBridge({code,metadata,onStatus:setStatus,signal,execute:job=>runApprovedJob(job,{
      verify,
      approve:job=>approve(job,signal),
      execute:(script,check)=>execute(script,check),
      signal
    })});
  }catch(e){if(!signal.aborted)setStatus(`Bridge: ${e.message}`);}
  finally{
    if(signal.aborted)setStatus('Disconnected. Pair again to reconnect.');
    controller=null;$('connect').disabled=false;$('disconnect').disabled=true;
  }
}
$('connect').addEventListener('click',()=>{void attach();});
$('disconnect').addEventListener('click',()=>{controller?.abort();});
setStatus(isOffice?'Office bridge ready to pair':'WPS bridge ready to pair');

import {startBridge} from './client.js';
import {makeWorkbookOperations} from './workbook-ops.js';

let running=false;
export async function startLocalWps(Application,installKey){
  if(running||!Application||!installKey)return;
  try { if(!Application.Workbooks)return; } catch {return;}
  running=true;
  const execute=makeWorkbookOperations(Application);
  try {
    while(true){
      try{
        await startBridge({
          endpoint:'/v1/wps/local-attach', metadata:{installKey,host:'wps',kind:'spreadsheet',name:'Windows WPS spreadsheet session'},
          execute:job=>{
            const check=()=>{
              if(Date.now()>=job.deadline)throw Error('Job expired before execution');
            };
            check();
            return execute(job.operation,check);
          }
        });
      }catch(error){
        if(error.status===403)break;
      }
      await new Promise(resolve=>setTimeout(resolve,3000));
    }
  } finally { execute.dispose(); running=false; }
}

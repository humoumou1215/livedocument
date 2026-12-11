const kinds = new Set(['workbooks','sheets','selection','read','write','format','read-format']);
const allowed = {
  workbooks:['kind'], sheets:['kind','book'], selection:['kind','book'],
  format:['kind','book','sheet','range','format'], 'read-format':['kind','book','sheet','range'],
  read:['kind','book','sheet','range'], write:['kind','book','sheet','range','values'],
};
export function validateOperation(op) {
  if (!op || typeof op !== 'object' || !kinds.has(op.kind) ||
      Object.keys(op).some(key=>!allowed[op.kind].includes(key))) throw Error('Unknown workbook operation or argument');
  if(op.kind==='workbooks') return op;
  if (typeof op.book!=='string'||!/^[1-9]\d{0,8}$/.test(op.book)) throw Error('Use a workbook ID from workbooks');
  if (op.kind==='sheets'||op.kind==='selection') return op;
  if (typeof op.sheet!=='string'||op.sheet.length<1||op.sheet.length>31) throw Error('Use an exact worksheet name');
  if (typeof op.range!=='string'||op.range.length>40) throw Error('Expected one bounded A1 range');
  const match=/^([A-Z]{1,3})([1-9]\d{0,6})(?::([A-Z]{1,3})([1-9]\d{0,6}))?$/i.exec(op.range);
  if(!match) throw Error('Expected one bounded A1 range without a sheet name');
  const col=s=>[...s.toUpperCase()].reduce((n,c)=>26*n+c.charCodeAt(0)-64,0);
  const rows=Number(match[4]||match[2])-Number(match[2])+1;
  const cols=col(match[3]||match[1])-col(match[1])+1;
  if(rows<1||cols<1||Number(match[4]||match[2])>1048576||col(match[3]||match[1])>16384||rows*cols>5000)
    throw Error('Range is outside limits (maximum 5000 cells)');
  if(op.kind==='format'&&!['General','0','0.00','#,##0','#,##0.00','0%','0.00%','yyyy-mm-dd','@'].includes(op.format))
    throw Error('Unsupported number format');
  if(op.kind==='write'&&(!Array.isArray(op.values)||op.values.length!==rows||
    op.values.some(r=>!Array.isArray(r)||r.length!==cols||r.some(v=>!validValue(v)))))
    throw Error('Write requires a matching 2D matrix of literal values; formulas are not allowed');
  return op;
}
function validValue(v) {
  return typeof v==='boolean'||(typeof v==='number'&&Number.isFinite(v))||
    (typeof v==='string'&&v.length<=32767&&!/^[\s\u0000-\u001f]*[=+@-]/.test(v));
}
// WPS may return a new proxy each time the same workbook is resolved.
function identity(book) {
  try {
    const name=book?.Name, full=book?.FullName;
    if(typeof name!=='string'||!name||typeof full!=='string')return null;
    if(full===name||(full===''&&book.Path===''))return {name,key:'unsaved:'+name};
    return full?{name,key:'file:'+full}:null;
  } catch {return null;}
}
const STALE='Workbook is no longer open or its handle changed; list workbooks again';
const SAVE_PENDING='A workbook save is still pending; finish saving or restart WPS if it was cancelled';

export function makeWorkbookOperations(app) {
  let sequence=0, known=new Map(), revision=0, lifecycle=false, events;
  let saveDepth=0, pendingSave=null;
  const registered=[];
  function invalidate(book){
    revision++;
    const info=identity(book);
    if(info)known.delete(info.key);
    else known.clear();
  }
  // SaveAsUI indicates a dialog, not a guarantee that false means no path change.
  // Match the before/after identity and never serve targets mid-save.
  function beforeSave(book,saveAsUI){
    revision++;
    const key=identity(book)?.key;
    if(++saveDepth===1&&key){
      pendingSave={key,ordinary:saveAsUI===false};
      if(!pendingSave.ordinary)known.delete(key);
    }else{
      pendingSave=null;
      known.clear();
    }
  }
  function afterSave(book,success){
    revision++;
    const key=identity(book)?.key;
    if(!pendingSave||!key){
      // Without a trustworthy pair, we cannot know which old path was held.
      known.clear();
    }else if(!pendingSave.ordinary||pendingSave.key!==key||success!==true){
      known.delete(pendingSave.key);
      known.delete(key);
    }
    if(saveDepth>0)saveDepth--;
    pendingSave=null;
  }
  function dispose(){
    lifecycle=false;
    for(const name of registered.splice(0)){
      try{events.RemoveApiEventListener(name);}catch{}
    }
    known.clear();
  }
  try{
    events=app.ApiEvent;
    for(const [name,handler] of [
      ['WorkbookBeforeClose',invalidate], ['WorkbookOpen',invalidate], ['NewWorkbook',invalidate],
      ['WorkbookBeforeSave',beforeSave], ['WorkbookAfterSave',afterSave],
    ]){
      if(events.AddApiEventListener(name,handler)===false)throw Error('Event registration failed');
      registered.push(name);
    }
    lifecycle=true;
  }catch{dispose();}

  function pendingWorkbookMetadata(){
    const unavailable={status:'unavailable',reason:'SAVE_PENDING'};
    const snapshotRevision=revision;
    try{
      const books=app.Workbooks, count=books.Count;
      if(!Number.isSafeInteger(count)||count<0||count>200)return unavailable;
      const workbooks=[];
      for(let i=1;i<=count;i++){
        // Host display label only, never Name-derived identity or any other workbook field.
        const name=books.Item(i).Name;
        const plain=typeof name==='string'&&name.trim()&&name.length<=255&&
          !/[\\/:?&#%<>|\u0000-\u001f\u007f-\u009f\u202a-\u202e\u2066-\u2069]/.test(name);
        workbooks.push({name:plain?name:null});
      }
      if(books.Count!==count||revision!==snapshotRevision)return unavailable;
      return {status:count?'non-actionable':'empty',reason:'SAVE_PENDING',workbooks};
    }catch{return unavailable;}
  }

  function openBooks(){
    if(!lifecycle)throw Error('This WPS host does not provide workbook lifecycle events; local workbook operations are unavailable');
    if(saveDepth>0)throw Error(SAVE_PENDING);
    const snapshotRevision=revision;
    try{
      const books=app.Workbooks, count=books.Count;
      if(!Number.isSafeInteger(count)||count<0||count>200)throw Error('Cannot identify the open workbooks');
      const entries=new Map();
      for(let i=1;i<=count;i++){
        const book=books.Item(i), info=identity(book);
        if(!info)throw Error('WPS did not provide a workbook identity; try saving the workbook and listing again');
        if(entries.has(info.key))entries.set(info.key,null);
        else entries.set(info.key,{...info,book});
      }
      if(revision!==snapshotRevision||books.Count!==count)throw Error('Workbook list changed; list workbooks again');
      const live=new Map(), keys=new Map();
      for(const entry of entries.values()){
        if(!entry)continue; // Do not issue an ID for ambiguous identities.
        const id=known.get(entry.key)??String(++sequence);
        if(id.length>9)throw Error('Workbook ID limit reached; restart WPS to start a new session');
        keys.set(entry.key,id);
        live.set(id,entry);
      }
      known=keys;
      return live;
    }catch(error){
      known.clear();
      throw error;
    }
  }
  async function execute(op,beforeWrite=()=>{}){
    validateOperation(op);
    if(op.kind==='workbooks'&&lifecycle&&saveDepth>0)return pendingWorkbookMetadata();
    const live=openBooks();
    if(op.kind==='workbooks')return [...live].map(([id,{name}])=>({id,name}));
    const entry=live.get(op.book);
    if(!entry)throw Error(STALE);
    const {book,key}=entry;
    const recheck=()=>{
      if(saveDepth>0)throw Error(SAVE_PENDING);
      if(identity(book)?.key!==key||known.get(key)!==op.book)throw Error(STALE);
    };
    if(op.kind==='sheets'){
      const collection=book.Worksheets, sheets=[];
      for(let i=1;i<=Math.min(collection.Count,200);i++)sheets.push(collection.Item(i).Name);
      recheck();
      return sheets;
    }
    if(op.kind==='selection'){
      if(identity(app.ActiveWorkbook)?.key!==key)throw Error('The requested workbook is not active');
      const selection=app.Selection;
      const address=typeof selection.Address==='function'?selection.Address():selection.Address;
      if(identity(app.ActiveWorkbook)?.key!==key)throw Error('The requested workbook is not active');
      recheck();
      return address;
    }
    const sheet=book.Worksheets.Item(op.sheet);
    if (sheet.Name!==op.sheet) throw Error('Worksheet does not match the requested name');
    const range=sheet.Range(op.range);
    recheck();
    if(op.kind==='read')return range.Value2;
    if(op.kind==='read-format')return range.NumberFormat;
    if(book.ReadOnly||sheet.ProtectContents)throw Error('Workbook or worksheet is not writable');
    beforeWrite();
    recheck();
    if(op.kind==='format'){range.NumberFormat=op.format;return {range:op.range};}
    range.Value2=op.values.length===1&&op.values[0].length===1?op.values[0][0]:op.values;
    return {range:op.range,cells:op.values.length*op.values[0].length};
  }
  execute.dispose=dispose;
  return execute;
}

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
export function makeWorkbookOperations(app) {
  let sequence=0, known=new Map();
  function openBooks(){
    const books=app.Workbooks;
    const live=new Map();
    for(let i=1;i<=Math.min(books.Count,200);i++){
      const book=books.Item(i);
      const entry=[...known].find(([,previous])=>previous===book);
      live.set(entry?entry[0]:String(++sequence),book);
    }
    known=live;
    return live;
  }
  return async function execute(op,beforeWrite=()=>{}){
    validateOperation(op);
    const live=openBooks();
    if(op.kind==='workbooks')return [...live].map(([id,book])=>({id,name:book.Name}));
    const book=live.get(op.book);
    if(!book)throw Error('Workbook is no longer open or its handle changed; list workbooks again');
    if(op.kind==='sheets'){
      const collection=book.Worksheets, sheets=[];
      for(let i=1;i<=Math.min(collection.Count,200);i++)sheets.push(collection.Item(i).Name);
      return sheets;
    }
    if(op.kind==='selection'){
      if(app.ActiveWorkbook!==book)throw Error('The requested workbook is not active');
      const selection=app.Selection;
      return typeof selection.Address==='function'?selection.Address():selection.Address;
    }
    const sheet=book.Worksheets.Item(op.sheet);
    if (sheet.Name!==op.sheet) throw Error('Worksheet does not match the requested name');
    const range=sheet.Range(op.range);
    if(op.kind==='read')return range.Value2;
    if(op.kind==='read-format')return range.NumberFormat;
    if(book.ReadOnly||sheet.ProtectContents)throw Error('Workbook or worksheet is not writable');
    beforeWrite();
    if(op.kind==='format'){range.NumberFormat=op.format;return {range:op.range};}
    range.Value2=op.values.length===1&&op.values[0].length===1?op.values[0][0]:op.values;
    return {range:op.range,cells:op.values.length*op.values[0].length};
  };
}

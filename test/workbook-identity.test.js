import test from 'node:test';
import assert from 'node:assert/strict';
import {mockWps} from '../scripts/mock-wps.mjs';
import {makeWorkbookOperations} from '../src/bridge/workbook-ops.js';

const book=(Name,FullName,n=1)=>{
  const cell={Value2:n};
  const worksheet={Name:'Sheet1',Range:()=>cell};
  return {Name,FullName,cell,Worksheets:{Count:1,Item:()=>worksheet}};
};
const write=(book,value)=>({kind:'write',book,sheet:'Sheet1',range:'A1',values:[[value]]});

test('workbook IDs survive fresh proxies, reordering and identical basenames',async()=>{
  const a=book('same.xlsx','C:/a/same.xlsx'), b=book('same.xlsx','C:/b/same.xlsx');
  const mock=mockWps([a,b]);
  const run=makeWorkbookOperations(mock.host);
  const before=await run({kind:'workbooks'});
  assert.deepEqual(await run({kind:'workbooks'}),before);
  const [first,second]=before;
  mock.setBooks([b,a]);
  assert.deepEqual(await run({kind:'workbooks'}),[second,first]);
  assert.equal(await run({kind:'selection',book:first.id}),'$B$2');
  await assert.rejects(run({kind:'selection',book:second.id}),/not active/);
  await run(write(second.id,42));
  assert.equal(a.cell.Value2,1);
  assert.equal(b.cell.Value2,42);
});

test('close and reopen at the same path between lists invalidates the old ID',async()=>{
  const a=book('same.xlsx','C:/a/same.xlsx'), other=book('other.xlsx','C:/a/other.xlsx');
  const mock=mockWps([a,other]);
  const run=makeWorkbookOperations(mock.host);
  const [old,unrelated]=await run({kind:'workbooks'});
  const reopened=book(a.Name,a.FullName,17);
  mock.emit('WorkbookBeforeClose',a);
  mock.setBooks([reopened,other]);
  mock.emit('WorkbookOpen',reopened);
  await assert.rejects(run(write(old.id,99)),/Workbook is no longer open/);
  assert.equal(reopened.cell.Value2,17);
  const [fresh,otherCurrent]=await run({kind:'workbooks'});
  assert.notEqual(fresh.id,old.id);
  assert.equal(otherCurrent.id,unrelated.id);
  await run(write(fresh.id,42));
  assert.equal(reopened.cell.Value2,42);
});

test('rejects ambiguous identity and closes the write gate on a lifecycle event',async()=>{
  const a=book('a.xlsx','C:/a/a.xlsx');
  const mock=mockWps([a]);
  const run=makeWorkbookOperations(mock.host);
  const [first]=await run({kind:'workbooks'});
  await assert.rejects(run(write(first.id,88),()=>mock.emit('WorkbookBeforeClose',a)),/no longer open/);
  assert.equal(a.cell.Value2,1);
  const clone=book(a.Name,a.FullName,3);
  mock.setBooks([a,clone]);
  assert.deepEqual(await run({kind:'workbooks'}),[]);
  await assert.rejects(run(write(first.id,99)),/no longer open/);
  assert.equal(clone.cell.Value2,3);
});

test('unsaved lifecycle IDs are independent of wrapper references and not reused',async()=>{
  const a=book('Book1','Book1');
  const mock=mockWps([a]);
  const run=makeWorkbookOperations(mock.host);
  const [first]=await run({kind:'workbooks'});
  assert.deepEqual(await run({kind:'workbooks'}),[first]);
  const replacement=book('Book1','Book1',10);
  mock.setBooks([replacement]);
  mock.emit('NewWorkbook',replacement);
  await assert.rejects(run(write(first.id,99)),/no longer open/);
  assert.equal(replacement.cell.Value2,10);
});

test('hosts without lifecycle events cannot use unsafe path-only handles',async()=>{
  const a=book('Book1','Book1');
  const mock=mockWps([a]);
  delete mock.host.ApiEvent;
  const run=makeWorkbookOperations(mock.host);
  await assert.rejects(run({kind:'workbooks'}),/lifecycle events/);
});


test('Save As retires the old ID and leaves unrelated open workbooks usable',async()=>{
  const a=book('a.xlsx','C:/a/a.xlsx'), other=book('other.xlsx','C:/a/other.xlsx');
  const mock=mockWps([a,other]);
  const run=makeWorkbookOperations(mock.host);
  const [old,unrelated]=await run({kind:'workbooks'});
  mock.emit('WorkbookBeforeSave',a,true);
  assert.deepEqual(await run({kind:'workbooks'}),{status:'non-actionable',reason:'SAVE_PENDING',
    workbooks:[{name:'a.xlsx'},{name:'other.xlsx'}]});
  a.Name='saved-copy.xlsx';
  a.FullName='C:/a/saved-copy.xlsx';
  mock.emit('WorkbookAfterSave',a,true);
  await assert.rejects(run({kind:'sheets',book:old.id}),/no longer open/);
  const [fresh,otherCurrent]=await run({kind:'workbooks'});
  assert.notEqual(fresh.id,old.id);
  assert.deepEqual(await run({kind:'sheets',book:fresh.id}),['Sheet1']);
  assert.deepEqual(otherCurrent,unrelated);
  assert.deepEqual(await run({kind:'sheets',book:unrelated.id}),['Sheet1']);
});

test('matched ordinary saves preserve stable IDs only if the workbook key is unchanged',async()=>{
  const a=book('a.xlsx','C:/a/a.xlsx');
  const mock=mockWps([a]);
  const run=makeWorkbookOperations(mock.host);
  const before=await run({kind:'workbooks'});
  mock.emit('WorkbookBeforeSave',a,false);
  await assert.rejects(run({kind:'sheets',book:before[0].id}),/save is still pending/);
  mock.emit('WorkbookAfterSave',a,true);
  assert.deepEqual(await run({kind:'workbooks'}),before);

  mock.emit('WorkbookBeforeSave',a,false);
  a.Name='renamed.xlsx';
  a.FullName='C:/a/renamed.xlsx';
  mock.emit('WorkbookAfterSave',a,true);
  const [renamed]=await run({kind:'workbooks'});
  assert.notEqual(renamed.id,before[0].id);
  await assert.rejects(run({kind:'sheets',book:before[0].id}),/no longer open/);
});

test('unmatched or ambiguous save-event data does not preserve stale IDs',async()=>{
  const a=book('a.xlsx','C:/a/a.xlsx'), other=book('other.xlsx','C:/a/other.xlsx');
  const mock=mockWps([a,other]);
  const run=makeWorkbookOperations(mock.host);
  const [old,unrelated]=await run({kind:'workbooks'});
  mock.emit('WorkbookAfterSave',a,true);
  await assert.rejects(run({kind:'sheets',book:old.id}),/no longer open/);
  await assert.rejects(run({kind:'sheets',book:unrelated.id}),/no longer open/);
  const current=await run({kind:'workbooks'});
  mock.emit('WorkbookBeforeSave',a,false);
  mock.emit('WorkbookAfterSave',null,true);
  const latest=await run({kind:'workbooks'});
  assert.notDeepEqual(latest,current);
});

test('hosts that cannot subscribe to a required save event fail closed',async()=>{
  for(const unavailable of ['WorkbookBeforeSave','WorkbookAfterSave']){
    const mock=mockWps([book('a.xlsx','C:/a/a.xlsx')]);
    const add=mock.host.ApiEvent.AddApiEventListener;
    mock.host.ApiEvent.AddApiEventListener=(name,callback)=>name===unavailable?false:add(name,callback);
    const run=makeWorkbookOperations(mock.host);
    await assert.rejects(run({kind:'workbooks'}),/lifecycle events/);
  }
});

test('pending discovery is read-only, has no IDs, and cannot reopen the write fence',async()=>{
  const a=book('a.xlsx','C:/test/a.xlsx'), b=book('b.xlsx','C:/test/b.xlsx');
  const mock=mockWps([a,b]);
  const run=makeWorkbookOperations(mock.host);
  const [first,second]=await run({kind:'workbooks'});
  mock.emit('WorkbookBeforeSave',a,true);
  // Host remains responsive; the still-pending state is not cleared by this.
  Object.defineProperty(mock.host,'Ready',{get(){assert.fail('Ready must not be probed');}});
  let inspected=0;
  const placeholder={
    Name:'C:/private/not-for-output.xlsx',
    get FullName(){assert.fail('discovery read a path');},
    get Worksheets(){assert.fail('discovery read workbook contents');}
  };
  let observed=[a,placeholder,b];
  Object.defineProperty(mock.host,'Workbooks',{get(){return {Count:observed.length,Item:i=>observed[i-1]};},configurable:true});
  let nativeWrites=0;
  for(const book of [a,b])
    Object.defineProperty(book.cell,'Value2',{get(){return 1;},set(){nativeWrites++;}});
  const discover=()=>run({kind:'workbooks'});
  assert.deepEqual(await discover(),{status:'non-actionable',reason:'SAVE_PENDING',
    workbooks:[{name:'a.xlsx'},{name:null},{name:'b.xlsx'}]});
  await assert.rejects(run(write(first.id,10),()=>inspected++),/save is still pending/);
  await assert.rejects(run(write(second.id,20),()=>inspected++),/save is still pending/);
  assert.equal(inspected,0);
  assert.equal(a.cell.Value2,1);
  assert.equal(b.cell.Value2,1);
  assert.equal(nativeWrites,0);
  observed=[];
  assert.deepEqual(await discover(),{status:'empty',reason:'SAVE_PENDING',workbooks:[]});
  Object.defineProperty(mock.host,'Workbooks',{get(){throw Error('private path');},configurable:true});
  assert.deepEqual(await discover(),{status:'unavailable',reason:'SAVE_PENDING'});
});

test('pending discovery does not allocate a handle or rewrite the existing registry',async()=>{
  const a=book('a.xlsx','C:/test/a.xlsx'), b=book('b.xlsx','C:/test/b.xlsx');
  const mock=mockWps([a,b]);
  const run=makeWorkbookOperations(mock.host);
  const [first,second]=await run({kind:'workbooks'});
  mock.emit('WorkbookBeforeSave',a,true);
  const c=book('c.xlsx','C:/test/c.xlsx');
  mock.setBooks([c]);
  await run({kind:'workbooks'});
  mock.setBooks([a,b,c]);
  mock.emit('WorkbookAfterSave',a,true);
  const [fresh,unchanged,newBook]=await run({kind:'workbooks'});
  assert.notEqual(fresh.id,first.id);
  assert.equal(unchanged.id,second.id);
  assert.equal(Number(newBook.id),Number(second.id)+2);
});

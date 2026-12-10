import {performance} from 'node:perf_hooks';
import {newQuickJSAsyncWASMModuleFromVariant} from 'quickjs-emscripten-core';
import variant from '@jitl/quickjs-wasmfile-release-asyncify';
import {validateOperation} from './bridge/workbook-ops.js';

const MAX_JSON = 1024 * 1024;
const MAX_SOURCE = 128 * 1024;
const MAX_CALLS = 64;

export function validateScript(code, book, timeoutMs) {
  if (typeof code !== 'string' || !code.trim() || Buffer.byteLength(code) > MAX_SOURCE)
    throw Error('Expected a nonempty JavaScript function body (maximum 128 KiB)');
  validateOperation({kind:'sheets', book});
  if (!Number.isInteger(timeoutMs) || timeoutMs < 1000 || timeoutMs > 120_000)
    throw Error('Timeout must be 1000..120000 ms');
}

export async function runWorkbookScript({code,book,timeoutMs,send}) {
  validateScript(code,book,timeoutMs);
  const deadline = performance.now() + timeoutMs;
  // Confirm a live, authorized workbook even if the script makes no WPS call.
  await send({kind:'sheets',book},timeoutMs);
  const vm = (await newQuickJSAsyncWASMModuleFromVariant(variant)).newContext();
  vm.runtime.setMemoryLimit(16 * 1024 * 1024);
  vm.runtime.setMaxStackSize(256 * 1024);
  vm.runtime.setInterruptHandler(() => performance.now() >= deadline);
  let calls = 0, fatal;
  try {
    const call = vm.newAsyncifiedFunction('__wps', async arg => {
      try {
        if (fatal) throw fatal;
        if (++calls > MAX_CALLS) throw Error('Maximum 64 workbook calls per script');
        const remaining = Math.floor(deadline - performance.now());
        if (remaining < 1) throw Error('Script deadline exceeded');
        const raw = vm.typeof(arg) === 'string' ? vm.getString(arg) : '';
        if (raw.length > 240 * 1024) throw Error('Workbook request too large');
        const input = JSON.parse(raw);
        if (!input || typeof input !== 'object' || Array.isArray(input) ||
            !['sheets','selection','read','write','format','read-format'].includes(input.kind) ||
            Object.hasOwn(input,'book')) throw Error('Unsupported script operation');
        const operation = validateOperation({...input,book});
        const result = await send(operation,remaining);
        const json = JSON.stringify({result:result??null});
        if (json.length > MAX_JSON) throw Error('Workbook response too large');
        return vm.newString(json);
      } catch (err) {
        fatal ??= err;
        return vm.newString('{"failed":true}');
      }
    });
    try { vm.setProp(vm.global,'__wps',call); } finally { call.dispose(); }
    const value = await vm.evalCodeAsync(`
      (() => {
        const call = globalThis.__wps;
        delete globalThis.__wps;
        const stringify = JSON.stringify, parse = JSON.parse, make = Function;
        const invoke = op => {
          const response = parse(call(stringify(op)));
          if (response.failed) throw Error('Workbook call failed');
          return response.result;
        };
        const Workbook = Object.freeze({
          Worksheets: Object.freeze({
            Names: () => invoke({kind:'sheets'}),
            Item: sheet => Object.freeze({
              Range: range => Object.freeze({
                get Value2() { return invoke({kind:'read',sheet,range}); },
                set Value2(value) {
                  invoke({kind:'write',sheet,range,values:Array.isArray(value)?value:[[value]]});
                },
                get NumberFormat() { return invoke({kind:'read-format',sheet,range}); },
                set NumberFormat(format) { invoke({kind:'format',sheet,range,format}); }
              })
            })
          }),
          SelectionAddress: () => invoke({kind:'selection'})
        });
        const result = make('Workbook', '"use strict";\\n' + ${JSON.stringify(code)})(Workbook);
        if (result && typeof result.then === 'function') throw Error('Use a synchronous script');
        return stringify(result === undefined ? null : result);
      })()
    `, 'livedoc-script.js', {type:'global'});
    try {
      if (fatal) throw fatal;
      if (performance.now() >= deadline) throw Error('Script deadline exceeded; check for earlier changes before retrying');
      if (value.error) throw Error('JavaScript failed; check syntax, supported members and return value. Earlier writes are not rolled back.');
      if (vm.typeof(value.value) !== 'string') throw Error('Return a JSON-serializable value');
      const result = vm.getString(value.value);
      if (result.length > MAX_JSON) throw Error('Script result too large');
      return JSON.parse(result);
    } finally { (value.error??value.value).dispose(); }
  } finally { vm.dispose(); }
}

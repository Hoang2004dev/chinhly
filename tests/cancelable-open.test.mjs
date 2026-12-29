import test from 'node:test';
import assert from 'node:assert/strict';
import {cancelableOpen} from '../src/lib/cancelable-open.js';

test('cancel returns immediately and ignores late result',async()=>{
  const controller=new AbortController();let finish;
  const pending=cancelableOpen(controller.signal,()=>new Promise(resolve=>{finish=resolve;}));
  await Promise.resolve();controller.abort();
  await assert.rejects(pending,/Đã hủy/);
  finish('late');await Promise.resolve();
});

test('pre-aborted requests do not start and successful requests complete',async()=>{
  const aborted=new AbortController();aborted.abort();let called=false;
  await assert.rejects(cancelableOpen(aborted.signal,()=>{called=true;}),/Đã hủy/);
  assert.equal(called,false);
  const active=new AbortController();
  assert.equal(await cancelableOpen(active.signal,async()=>42),42);
});

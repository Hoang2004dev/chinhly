import test from 'node:test';
import assert from 'node:assert/strict';
import {createOrderBackup,restoreOrder,readOrderBackup,writeOrderBackup} from '../src/lib/tab-order-recovery.js';

test('restores exact order and refuses to overwrite a later edit',()=>{
  const before=[{id:'a',name:'1-1'},{id:'b',name:'1-2'},{id:'c',name:'2-3'}];
  const backup=createOrderBackup(before,['b','c','a']);
  assert.deepEqual(restoreOrder(backup,[before[1],before[2],before[0]]),['a','b','c']);
  assert.throws(()=>restoreOrder(backup,before),/thay đổi/);
  assert.throws(()=>restoreOrder(backup,[before[1],{...before[2],name:'renamed'},before[0]]),/đổi tên/);
  assert.throws(()=>restoreOrder(backup,[before[1],before[0]]),/thay đổi/);
});

test('isolates workbooks and handles unavailable storage without deleting data',()=>{
  const data=new Map(),storage={setItem:(k,v)=>data.set(k,v),getItem:k=>data.get(k)};
  const backup=createOrderBackup([{id:'a',name:'1'},{id:'b',name:'2'}],['b','a']);
  assert.equal(writeOrderBackup(storage,'google:1',backup),true);
  assert.equal(readOrderBackup(storage,'google:2'),null);
  assert.deepEqual(readOrderBackup(storage,'google:1'),backup);
  assert.equal(writeOrderBackup({setItem(){throw Error('quota');}},'google:1',backup),false);
});

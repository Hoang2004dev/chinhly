import test from 'node:test';
import assert from 'node:assert/strict';
import { notifySheetColorChange } from '../src/lib/sheet-color-report.js';

test('color-only action leaves existing reports untouched for both marking and clearing', async () => {
  const events=[];
  const args={action:'color',report:false,id:'s1',sheetId:'s1',model:{cells:{D5:{raw:'A'}}},
    sheets:[{id:'s1',name:'1-1'}],oldName:'1-1',book:{sheet(){throw Error('must not read');}},onmark:e=>events.push(e)};
  await notifySheetColorChange({...args,value:'#FF0000'});
  await notifySheetColorChange({...args,value:''});
  assert.deepEqual(events,[]);
});

test('existing color action still reports added and cleared marks with the record count', async () => {
  const events=[];
  const args={action:'color',id:'s1',sheetId:'s1',model:{cells:{D4:{raw:'Header'},D5:{raw:'A'},A5:{raw:'1'},D6:{text:'B'}}},
    sheets:[{id:'s1',name:'1-1'}],oldName:'old',book:{},onmark:e=>events.push(e)};
  await notifySheetColorChange({...args,value:'#FF0000'});
  await notifySheetColorChange({...args,value:''});
  assert.deepEqual(events,[
    {sheetId:'s1',name:'1-1',color:'#FF0000',marked:true,vbCount:2},
    {sheetId:'s1',name:'1-1',color:'',marked:false,vbCount:2},
  ]);
});

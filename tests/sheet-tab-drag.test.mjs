import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {sheetDropIndex} from '../src/lib/sheet-tab-drag.js';
import {WorkbookModel} from '../src/lib/workbook-model.js';

test('tab drop gaps map to final positions when dragging in either direction',()=>{
  assert.equal(sheetDropIndex(0,4,4),3);
  assert.equal(sheetDropIndex(3,0,4),0);
  assert.equal(sheetDropIndex(0,2,4),1);
  assert.equal(sheetDropIndex(3,2,4),2);
  assert.equal(sheetDropIndex(1,1,4),1);
  assert.equal(sheetDropIndex(1,2,4),1);
});

test('invalid drops cannot request an out-of-range sheet move',()=>{
  for(const [from,gap,count] of [[-1,1,4],[4,0,4],[0,-1,4],[0,5,4],[0,0,0],[1.5,2,4],[0,1.5,4],[0,1,NaN]])
    assert.equal(sheetDropIndex(from,gap,count),-1);
});

test('dragging a tab preserves the selected sheet, edits and colors through undo and export',async()=>{
  const model=new WorkbookModel();
  await model.open(await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url)));
  const source=model.info().sheets[0].id;
  await model.sheetAction(source,'clone','Bản sao kéo thả');
  const active=model.active,before=model.info().sheets.map(s=>s.id);
  await model.edit(source,[{r:5,c:4,value:'Giữ nội dung khi kéo tab'}]);
  await model.sheetAction(source,'color','#77aa99');
  const index=sheetDropIndex(0,before.length,before.length);
  await model.sheetAction(source,'move',index);
  const expected=[...before.slice(1),source];
  assert.deepEqual(model.info().sheets.map(s=>s.id),expected);
  assert.equal(model.active,active);
  model.undo();assert.deepEqual(model.info().sheets.map(s=>s.id),before);
  assert.equal((await model.sheet(source)).cells.D5.text,'Giữ nội dung khi kéo tab');
  model.redo();assert.deepEqual(model.info().sheets.map(s=>s.id),expected);
  const reopened=new WorkbookModel();await reopened.open(await model.exportBytes(active));
  assert.deepEqual(reopened.info().sheets.map(s=>s.id),expected);
  assert.equal(reopened.active,active);
  assert.equal((await reopened.sheet(source)).cells.D5.text,'Giữ nội dung khi kéo tab');
  assert.equal(reopened.info().sheets.at(-1).color,'#77aa99');
});

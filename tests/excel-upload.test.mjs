import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {googleNumber,styleRects} from '../src/lib/workbook-upload.js';
import {classifyFiles,filesInRange,normalizeTabList,tabNameOf,uploadExcelFiles} from '../src/lib/excel-upload.js';

const sample=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
const exported=await readFile(new URL('../MAU_THU/MUC_LUC_XUAT_TU_GOOGLE_SHEET.xlsx',import.meta.url));
const NS='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
async function open(bytes){const m=new WorkbookModel();await m.open(bytes);return m;}
async function withSheet(body,edit=()=>{}){
  const z=await JSZip.loadAsync(sample);
  z.file('xl/worksheets/sheet1.xml',`<worksheet ${NS}>${body}</worksheet>`);
  await edit(z);
  return open(await z.generateAsync({type:'uint8array'}));
}
const files=names=>names.map((name,i)=>({id:String(i),name,size:1}));

test('files whose tab already exists are blocked, hidden tabs and letter case included',()=>{
  const list=classifyFiles(files(['1-1.xlsx','1-2.XLSX','Hồ sơ.xlsx','1-3.xlsx']),
    [{name:'1-1'},{name:'HỒ  SƠ'.normalize('NFD'),hidden:true}]);
  assert.deepEqual(list.map(f=>f.status),['exists','new','exists','new']);
  assert.match(list[2].reason,/đang ẩn/);
  assert.equal(list[1].tabName,'1-2');
});
test('two selected files with one name, old formats and long names cannot be uploaded',()=>{
  const list=classifyFiles(files(['a.xlsx','A.xlsm','b.xls','x'.repeat(101)+'.xlsx']),[]);
  assert.deepEqual(list.map(f=>f.status),['new','repeat','invalid','invalid']);
  assert.match(list[1].reason,/a\.xlsx/);
  assert.equal(classifyFiles(files(['a.xlsx']),null)[0].status,'unknown');
  assert.equal(tabNameOf('84.1 (Nguyễn A).xlsx'),'84.1 (Nguyễn A)');
});
test('normalizeTabList and classifyFiles accept both arrays and wrapped { name, tabs } responses without throwing',async()=>{
  assert.equal(normalizeTabList(null),null);
  assert.equal(normalizeTabList(undefined),null);
  assert.equal(normalizeTabList({}),null);
  assert.deepEqual(normalizeTabList([{name:'Sheet1'}]),[{name:'Sheet1'}]);
  assert.deepEqual(normalizeTabList({name:'Book',tabs:[{name:'Sheet1',hidden:false}]}),[{name:'Sheet1',hidden:false}]);
  const list=classifyFiles(files(['Sheet1.xlsx','Sheet2.xlsx']),{name:'Book',tabs:[{name:'Sheet1',hidden:false}]});
  assert.deepEqual(list.map(f=>f.status),['exists','new']);
  const dialogSrc=await readFile(new URL('../src/lib/ExcelUploadDialog.svelte',import.meta.url),'utf8');
  assert.match(dialogSrc,/gsheetTabNames/);
  assert.match(dialogSrc,/normalizeTabList/);
  assert.doesNotMatch(dialogSrc,/gsheetPrintTabs/);
});
test('a range includes both ends in either direction and is empty without an end',()=>{
  const list=files(['1','2','3','4']);
  assert.deepEqual(filesInRange(list,'1','3').map(f=>f.id),['1','2','3']);
  assert.deepEqual(filesInRange(list,'3','1').map(f=>f.id),['1','2','3']);
  assert.deepEqual(filesInRange(list,'1',''),[]);
});
test('catalog content, layout and formats are converted from the named sheet',async()=>{
  const m=await open(sample),{tab,warnings,sheetName}=await m.readUpload('33-147');
  assert.equal(sheetName,'33-147');
  assert.equal(tab.values[0][0],'MỤC LỤC VĂN BẢN, TÀI LIỆU');
  assert.equal(tab.values[4][0],1);
  assert.equal(tab.values[4][5],'01');
  assert.deepEqual(tab.merges[0],{r1:1,c1:1,r2:1,c2:7});
  assert.equal(tab.formats[0].format.font,'Times New Roman');
  assert.ok(tab.values.every(r=>r.length<=tab.cols)&&tab.values.length<=tab.rows);
  assert.equal(tab.columns.at(-1).end,tab.cols);
  assert.match(warnings.join(),/chỉ đẩy sheet “33-147”/);
});
test('a file named after no sheet uses the first one with data',async()=>{
  const m=await withSheet('<sheetData/>');
  assert.notEqual((await m.readUpload('không trùng')).sheetName,'33-147');
});
test('every cell of the Google export survives the conversion',async()=>{
  const m=await open(exported),{tab}=await m.readUpload('34-150'),sheet=await m.sheet(m.sheets[0].id);
  let count=0;
  for(const [address,cell] of Object.entries(sheet.cells)){
    if(cell.text==='')continue;
    const [,col,row]=/^([A-Z])(\d+)$/.exec(address);
    assert.equal(String(tab.values[row-1][col.charCodeAt(0)-65]),cell.text,address);count++;
  }
  assert.ok(count>500);
  assert.ok(tab.formats.length<500,'style rectangles are merged');
});
test('text stays text, dates keep their serial and formulas become results',async()=>{
  const m=await withSheet('<sheetData><row r="1"><c r="A1" t="str"><v>007</v></c><c r="B1" s="0"><v>45000</v></c>'+
    '<c r="C1" t="b"><v>1</v></c><c r="D1"><f>1+2</f><v>3</v></c><c r="E1" t="str"><f>""</f><v></v></c></row></sheetData>');
  const {tab,warnings}=await m.readUpload('33-147');
  assert.deepEqual(tab.values,[['007',45000,true,3]]);
  assert.match(warnings.join(),/2 ô công thức/);
});
test('file content never blocks an upload: unsaved formulas stay visible as text and empty files pass',async()=>{
  const uncached=await withSheet('<sheetData><row r="1"><c r="A1"><f>1+2</f><v></v></c></row></sheetData>');
  const formula=await uncached.readUpload('33-147');
  assert.deepEqual(formula.tab.values,[['=1+2']]);
  assert.match(formula.warnings.join(),/chưa có kết quả.*A1/);
  const empty=await withSheet('<sheetData><row r="1"><c r="A1"/></row></sheetData>');
  const blank=await empty.readUpload('33-147');
  assert.deepEqual([blank.tab.values,blank.tab.rows,blank.tab.cols],[[],1,1]);
  assert.match(blank.warnings.join(),/không có dữ liệu/);
});
test('hidden columns and rows and explicit heights are kept',async()=>{
  const m=await withSheet('<cols><col min="2" max="2" width="20" hidden="1"/></cols><sheetData>'+
    '<row r="1" ht="30"><c r="A1" t="str"><v>a</v></c><c r="C1" t="str"><v>c</v></c></row><row r="2" hidden="1"><c r="A2" t="str"><v>b</v></c></row></sheetData>');
  const {tab}=await m.readUpload('33-147');
  assert.deepEqual(tab.columns.map(c=>c.hidden),[false,true,false]);
  assert.deepEqual(tab.rowSizes.map(r=>[r.start,r.hidden]),[[1,false],[2,true]]);
  assert.equal(tab.rowSizes[0].pixels,40);
});
test('number formats map to Google patterns',()=>{
  assert.equal(googleNumber('General'),null);
  assert.deepEqual(googleNumber('0000'),{kind:'NUMBER',pattern:'0000'});
  assert.deepEqual(googleNumber('[$-409]dd\\/mm\\/yyyy;@'),{kind:'DATE',pattern:'dd/mm/yyyy'});
  assert.deepEqual(googleNumber('h:mm'),{kind:'TIME',pattern:'h:mm'});
  assert.deepEqual(googleNumber('0.0%'),{kind:'PERCENT',pattern:'0.0%'});
  assert.deepEqual(googleNumber('"ngày" d'),{kind:'DATE',pattern:'dd/mm/yyyy'});
  assert.deepEqual(googleNumber('#,##0 "đ"'),{other:true});
});
test('style rectangles cover each styled cell exactly once',()=>{
  const grid=['aab','aab','.bb'],rects=styleRects(3,3,(r,c)=>grid[r-1][c-1]==='.'?undefined:grid[r-1][c-1]);
  const seen={};
  for(const {key,range} of rects)for(let r=range.r1;r<=range.r2;r++)for(let c=range.c1;c<=range.c2;c++){
    assert.equal(seen[r+','+c],undefined);seen[r+','+c]=key;assert.equal(grid[r-1][c-1],key);
  }
  assert.equal(Object.keys(seen).length,8);assert.equal(rects.length,3);
});
test('one bad file does not stop the others; an unknown outcome does and nothing is resent',async()=>{
  const sent=[];
  const run=errors=>uploadExcelFiles({
    files:classifyFiles(files(['1.xlsx','2.xlsx','3.xlsx']),[]),sleep:async()=>{},
    read:async id=>id,convert:async()=>({tab:{rows:1},warnings:[]}),
    send:async up=>{sent.push(up.title);if(errors[up.title])throw errors[up.title];return {id:'9',name:up.title};},
  });
  let out=await run({2:'DUPLICATE: đã có tab'});
  assert.deepEqual(out.map(r=>r.status),['ok','error','ok']);assert.equal(out[1].code,'DUPLICATE');
  sent.length=0;
  out=await run({2:'OUTCOME_UNKNOWN: mất phản hồi'});
  assert.deepEqual(out.map(r=>r.status),['ok','error','cancelled']);
  assert.deepEqual(sent,['1','2']);
});

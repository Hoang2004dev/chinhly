import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {parseXml} from '../src/lib/workbook-xml.js';
import {colorPalette,tabColor} from '../src/lib/tab-colors.js';

test('stored tab colors are available before loading cell grids, and color edits undo and round-trip',async()=>{
  const zip=await JSZip.loadAsync(await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url)));
  const path='xl/worksheets/sheet2.xml';
  const source=await zip.file(path).async('string');
  const altered=source.replace(/<x:sheetPr\b[^>]*>[\s\S]*?<\/x:sheetPr>|<x:sheetPr\s*\/>/,'').replace(/(<x:worksheet\b[^>]*>)/,'$1<x:sheetPr><x:tabColor rgb="FFFF0000"/></x:sheetPr>');
  zip.file(path,Buffer.concat([Buffer.from([255,254]),Buffer.from(altered,'utf16le')]));
  const m=new WorkbookModel(),info=await m.open(await zip.generateAsync({type:'uint8array'}));
  const id=info.sheets[1].id;assert.equal(info.sheets[1].color,'#FF0000');assert.ok(m.sheets.every(s=>!s.base));
  await m.sheetAction(id,'color','#275413');assert.equal(m.info().sheets[1].color,'#275413');m.undo();
  assert.equal(m.info().sheets[1].color,'#FF0000');m.redo();
  const restored=new WorkbookModel();assert.equal((await restored.open(await m.exportBytes())).sheets[1].color,'#275413');
  await m.sheetAction(id,'color','');assert.equal(m.info().sheets[1].color,'');
});
test('tab colors support theme/system colors, luminance tint and indexed palettes',()=>{
  const theme=parseXml('<theme><themeElements><clrScheme><lt1><sysClr val="window" lastClr="FFFFFF"/></lt1><accent1><srgbClr val="008000"/></accent1></clrScheme></themeElements></theme>').root;
  const palette=colorPalette(null,theme);
  assert.equal(tabColor({theme:'0'},palette),'#FFFFFF');
  assert.equal(tabColor({theme:'4',tint:'-0.5'},palette),'#004000');
  assert.equal(tabColor({indexed:'5'},palette),'#FFFF00');
  assert.equal(tabColor({auto:'1'},palette),'');
  const style=parseXml('<styleSheet><colors><indexedColors><rgbColor rgb="FFAABBCC"/></indexedColors></colors></styleSheet>').root;
  assert.equal(tabColor({indexed:'0'},colorPalette(style,null)),'#AABBCC');
  assert.equal(tabColor({rgb:'ffea3323'},colorPalette(null,null)),'#ea3323');
});

test('readHeader still finds sheetPr tabColor when preceded by dimension or sheetViews',async()=>{
  const zip=await JSZip.loadAsync(await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url)));
  const path='xl/worksheets/sheet2.xml';
  const source=await zip.file(path).async('string');
  const altered=source.replace(/<x:sheetPr\b[^>]*>[\s\S]*?<\/x:sheetPr>|<x:sheetPr\s*\/>/,'').replace(/(<x:worksheet\b[^>]*>)/,'$1<x:dimension ref="A1"/><x:sheetPr><x:outlinePr summaryBelow="1"/><x:tabColor rgb="ffc00000"/></x:sheetPr>');
  zip.file(path,Buffer.from(altered,'utf8'));
  const m=new WorkbookModel(),info=await m.open(await zip.generateAsync({type:'uint8array'}));
  assert.equal(info.sheets[1].color,'#c00000');
});

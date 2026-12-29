import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { PDFDocument } from 'pdf-lib';
import {
  DUPLEX_FILTERS, colorType, isPrintableName, printableTabs, countByColor, filterTabs, excludeColors, verifySelection,
  exportDuplexBatch, mergeDuplex, duplexFileName, duplexColorNotes, formatEta, unpackPdfParts
} from '../src/lib/duplex-print.js';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { LocalWorkbookProvider } from '../src/lib/services/sheet-provider.js';
import JSZip from 'jszip';

const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

async function pdfWith(pages, size = [595.28, 841.89]) {
  const doc = await PDFDocument.create();
  for (let i = 0; i < pages; i++) doc.addPage(size);
  return doc.save();
}

const tabs = [
  { id: '1', name: '1-01', color: '#ff0000', hidden: false },
  { id: '2', name: 'Mẫu scan', color: '#FF0000', hidden: false },
  { id: '3', name: '1-02', color: '', hidden: true },
  { id: '4', name: '1-03', color: '#34A853', hidden: false },
  { id: '5', name: '2-01', color: '#EA3323', hidden: false },
  { id: '6', name: '2-02', color: '#FFFF00', hidden: false },
];

test('tab colours and names are classified like the Apps Script', () => {
  assert.equal(colorType('#ea3323'), 'red');
  assert.equal(colorType('#C00000'), 'red');
  assert.equal(colorType('#EA4335'), 'red');
  assert.equal(colorType('#CC0000'), 'red');
  assert.equal(colorType('#FFFFFF'), 'white');
  assert.equal(colorType(''), 'white');
  assert.equal(colorType('#00b050'), 'green');
  assert.equal(colorType('#123456'), 'blue');
  assert.equal(colorType('theme'), 'other');
  assert.ok(isPrintableName('12-03'));
  assert.ok(!isPrintableName(' 12-03'));
  assert.ok(!isPrintableName('Mẫu scan'));

  const list = printableTabs(tabs);
  assert.deepEqual(list.map(t => t.name), ['1-01', '1-02', '1-03', '2-01', '2-02']);
  const counts = Object.entries(countByColor(list)).filter(([, n]) => n);
  assert.deepEqual(Object.fromEntries(counts), { all: 5, red: 2, white: 1, green: 1, yellow: 1 });
  assert.deepEqual(filterTabs(list).map(t => t.id), ['1', '5']);
  assert.deepEqual(filterTabs(list, 'all', '2-').map(t => t.id), ['5', '6']);
  assert.equal(filterTabs(list, 'white')[0].hidden, true);

  const allTabs = printableTabs(tabs, { includeNonNumeric: true });
  assert.deepEqual(allTabs.map(t => t.name), ['1-01', 'Mẫu scan', '1-02', '1-03', '2-01', '2-02']);
  assert.equal(verifySelection([allTabs[1]], allTabs, { includeNonNumeric: true })[0].name, 'Mẫu scan');
});

test('every tab colour falls into a named group and groups can be excluded from printing', () => {
  const groups = {
    red: ['#EA3323', '#FF0000', '#C00000', '#EA4335', '#CC0000', '#D93025', '#990000', '#DC2626', '#B91C1C', '#E06666'],
    orange: ['#FF9900', '#ED7D31', '#F6B26B'],
    yellow: ['#FFFF00', '#FFC000', '#FBBC04', '#F1C232', '#FFF2CC'],
    green: ['#00FF00', '#34A853', '#00B050', '#008000', '#16A34A', '#15803D', '#92D050', '#D9EAD3'],
    blue: ['#0000FF', '#4285F4', '#00B0F0', '#00FFFF', '#CFE2F3'],
    purple: ['#7030A0', '#9900FF', '#674EA7'],
    pink: ['#FF00FF', '#EA9999', '#F4CCCC', '#A64D79'],
    gray: ['#808080', '#D9D9D9', '#434343'],
    black: ['#000000', '#121212'],
  };
  for (const [group, colors] of Object.entries(groups)) {
    for (const c of colors) assert.equal(colorType(c), group, c);
  }
  const labels = new Set(DUPLEX_FILTERS.map(f => f.value));
  for (const group of Object.keys(groups)) assert.ok(labels.has(group));

  const list = printableTabs(tabs);
  assert.deepEqual(excludeColors(list, new Set(['yellow'])).map(t => t.id), ['1', '3', '4', '5']);
  assert.deepEqual(excludeColors(list, new Set(['yellow', 'red'])).map(t => t.id), ['3', '4']);
  assert.equal(excludeColors(list, new Set()).length, list.length);
});

test('selection is rejected when a sheet was renamed or removed', () => {
  const list = printableTabs(tabs);
  assert.throws(() => verifySelection([list[0]], printableTabs([{ ...tabs[0], name: '1-01 moi' }])), /Tên sheet đã thay đổi/);
  assert.throws(() => verifySelection([list[0]], []), /Không tìm thấy sheet/);
  assert.equal(verifySelection([list[0]], printableTabs([{ ...tabs[0], color: '#FFFFFF' }]))[0].colorType, 'white');
});

test('odd-page records get one blank page so every record starts on a front side', async () => {
  const logs = [];
  const merged = await mergeDuplex([
    { name: '1-01', bytes: await pdfWith(3) },
    { name: '1-02', bytes: await pdfWith(2) },
    { name: '1-03', bytes: await pdfWith(1, [600, 400]) },
  ], PDFDocument, e => logs.push([e.name, e.pages, e.blank]));
  assert.equal(merged.originalPages, 6);
  assert.equal(merged.blankPages, 2);
  assert.equal(merged.totalPages, 8);
  assert.equal(merged.sheets, 4);
  assert.deepEqual(logs, [
    ['1-01', 3, true],
    ['1-02', 2, false],
    ['1-03', 1, true],
  ]);
  const out = await PDFDocument.load(merged.bytes);
  assert.equal(out.getPageCount(), 8);
  // Each record starts on an odd (front) page: 1, 5, 7.
  const blank = out.getPage(7).getSize();
  assert.deepEqual([blank.width, blank.height], [600, 400]);
  assert.equal(duplexFileName('Mục lục 2026', 3), 'IN_2_MAT - Mục lục 2026 - 3 HO SO.pdf');
});

test('colour notes mention only what happened and remind local users to save', () => {
  assert.deepEqual(duplexColorNotes(null), []);
  assert.deepEqual(duplexColorNotes({ cleared: [], kept: [], skipped: [] }), []);
  assert.doesNotMatch(duplexColorNotes({ cleared: ['1-01'], kept: [], skipped: [] })[0], /Ctrl\+S/);
  const notes = duplexColorNotes({ cleared: ['1-01'], kept: ['1-02'], skipped: ['1-03'] }, { local: true });
  assert.match(notes[0], /1 sheet.*Ctrl\+S/);
  assert.match(notes[1], /1-02/);
  assert.match(notes[2], /1-03/);
});

test('stopping while merging aborts before a PDF is produced', async () => {
  const seen = [];
  const parts = [{ name: 'a', bytes: await pdfWith(1) }, { name: 'b', bytes: await pdfWith(1) }];
  await assert.rejects(mergeDuplex(parts, PDFDocument, async e => {
    await new Promise(r => setTimeout(r, 1));
    seen.push(e.name);
    throw Error('Đã dừng theo yêu cầu.');
  }), /Đã dừng/);
  assert.deepEqual(seen, ['a']);
});

test('a retry exports only the sheets missing from the previous attempt', async () => {
  const selected = ['1', '2', '3'].map(id => ({ id, name: '1-0' + id }));
  const cache = new Map(), calls = [];
  let broken = true;
  const exportOne = async tab => {
    calls.push(tab.id);
    if (tab.id === '2' && broken) throw Error('HTTP 500');
    return new Uint8Array([Number(tab.id)]);
  };
  await assert.rejects(exportDuplexBatch(selected, exportOne, { concurrency: 1, cache }), /HTTP 500/);
  broken = false;
  const parts = await exportDuplexBatch(selected, exportOne, { concurrency: 1, cache });
  assert.deepEqual(calls, ['1', '2', '2', '3']);
  assert.deepEqual(parts.map(p => p.bytes[0]), [1, 2, 3]);
});

test('an empty export aborts the whole merge', async () => {
  const empty = { getPageCount: () => 0 };
  const fake = { create: PDFDocument.create.bind(PDFDocument), load: async () => empty };
  await assert.rejects(mergeDuplex([{ name: '9-9', bytes: new Uint8Array() }], fake), /không có trang PDF/);
});

test('duplex print commands are registered and wired to the toolbar', () => {
  const desktop = read('src-tauri/src/desktop.rs');
  for (const cmd of ['gsheet_print_tabs', 'gsheet_export_pdf', 'gsheet_clear_tab_colors', 'save_pdf_file']) {
    assert.match(desktop, new RegExp('tauri::generate_handler!\\[[^\\]]*\\b' + cmd + '\\b'));
  }
  const api = read('src/lib/gsheet-api.js');
  assert.match(api, /invoke\('save_pdf_file', bytes, \{ headers: \{ 'x-file-name': encodeURIComponent\(fileName\) \} \}\)/);
  const pane = read('src/lib/ExcelPane.svelte');
  assert.match(pane, /if\(kind==='duplexPrint'\)\{\s*openDuplexPrint\(\);/);
  assert.ok(pane.includes('<DuplexPrintDialog'));
  const dialog = read('src/lib/DuplexPrintDialog.svelte');
  // Tab colours change only after the merged PDF is saved.
  assert.ok(dialog.indexOf('api.savePdfFile') < dialog.indexOf('api.gsheetClearTabColors'));
  assert.ok(read('src/App.svelte').includes("onclick={()=>openCatalogTool('duplexPrint')}"));
});

test('exportDuplexBatch exports concurrently while preserving exact sheet order', async () => {
  const selected = [
    { id: '1', name: '1-01' },
    { id: '2', name: '1-02' },
    { id: '3', name: '1-03' },
    { id: '4', name: '1-04' },
  ];
  let inFlight = 0;
  let peak = 0;
  const delays = { '1': 45, '2': 10, '3': 30, '4': 5 };
  const progress = [];
  const parts = await exportDuplexBatch(
    selected,
    async tab => {
      inFlight++;
      peak = Math.max(peak, inFlight);
      await new Promise(r => setTimeout(r, delays[tab.id]));
      inFlight--;
      return new Uint8Array([Number(tab.id)]);
    },
    { concurrency: 4, staggerMs: 0, onProgress: ev => progress.push(ev.done) }
  );
  assert.ok(peak >= 2, `expected parallel exports, got peak=${peak}`);
  assert.deepEqual(parts.map(p => p.name), ['1-01', '1-02', '1-03', '1-04']);
  assert.deepEqual(parts.map(p => p.bytes[0]), [1, 2, 3, 4]);
  assert.deepEqual(progress, [1, 2, 3, 4]);
});

test('exportDuplexBatch throttles and retries once on 429 rate limit and supports cancel', async () => {
  const selected = [{ id: '1', name: '1-01' }, { id: '2', name: '1-02' }];
  let firstAttempts = 0;
  let sawThrottle = false;
  const parts = await exportDuplexBatch(
    selected,
    async tab => {
      if (tab.id === '1' && firstAttempts++ === 0) {
        throw Error('Không xuất được PDF: Google đang giới hạn tốc độ xuất PDF.');
      }
      return new Uint8Array([Number(tab.id)]);
    },
    {
      concurrency: 2,
      staggerMs: 0,
      rateLimitPauseMs: 5,
      onProgress: ev => { if (ev.throttled) sawThrottle = true; },
    }
  );
  assert.equal(sawThrottle, true);
  assert.equal(firstAttempts, 2);
  assert.deepEqual(parts.map(p => p.name), ['1-01', '1-02']);

  let cancel = false;
  await assert.rejects(
    exportDuplexBatch(
      selected,
      async tab => {
        cancel = true;
        return new Uint8Array([Number(tab.id)]);
      },
      { concurrency: 1, staggerMs: 0, isCancelled: () => cancel }
    ),
    /Đã dừng theo yêu cầu/
  );
});

test('duplex print UI and filters use clean icons without emojis and format ETA', () => {
  const emojiRe = /[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u;
  for (const f of DUPLEX_FILTERS) {
    assert.equal(emojiRe.test(f.label), false);
    assert.equal('icon' in f, false);
  }
  const dialog = read('src/lib/DuplexPrintDialog.svelte');
  assert.equal(emojiRe.test(dialog), false);
  assert.equal(formatEta(0), '');
  assert.equal(formatEta(12400), '~12 giây');
  assert.equal(formatEta(85000), '~1 phút 25 giây');
});

test('unpackPdfParts decodes framed local PDFs and rejects malformed buffers', () => {
  const a = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x31]);
  const b = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x32, 0x33]);
  const buf = new Uint8Array(4 + 4 + a.length + 4 + b.length);
  const dv = new DataView(buf.buffer);
  dv.setUint32(0, 2, true);
  dv.setUint32(4, a.length, true);
  buf.set(a, 8);
  dv.setUint32(8 + a.length, b.length, true);
  buf.set(b, 12 + a.length);

  const parts = unpackPdfParts(buf, ['1-01', '1-02']);
  assert.deepEqual(parts.map(p => p.name), ['1-01', '1-02']);
  assert.deepEqual([...parts[0].bytes], [...a]);
  assert.deepEqual([...parts[1].bytes], [...b]);
  assert.throws(() => unpackPdfParts(buf, ['1-01']), /không khớp số sheet/);
  assert.throws(() => unpackPdfParts(buf.subarray(0, 10), ['1-01', '1-02']), /thiếu trang/);
});

test('WorkbookModel printTabs and clearTabColors support hidden tabs and undoable red clearing', async () => {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="1-01" sheetId="1" r:id="rId1"/><sheet name="1-02" sheetId="2" state="hidden" r:id="rId2"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs></styleSheet>');
  zip.file('xl/worksheets/sheet1.xml', '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><tabColor rgb="FFFF0000"/></sheetPr><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>STT</t></is></c></row></sheetData></worksheet>');
  zip.file('xl/worksheets/sheet2.xml', '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><tabColor rgb="FFEA3323"/></sheetPr><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>STT</t></is></c></row></sheetData></worksheet>');

  const model = new WorkbookModel();
  await model.open(await zip.generateAsync({ type: 'uint8array' }));
  const listed = await model.printTabs();
  assert.deepEqual(listed, [
    { id: 'rId1', name: '1-01', color: '#FF0000', hidden: false },
    { id: 'rId2', name: '1-02', color: '#EA3323', hidden: true },
  ]);

  const res = await model.clearTabColors([
    { id: 'rId1', name: '1-01', color: '#FF0000' },
    { id: 'rId2', name: '1-02', color: '#00FF00' },
    { id: 'rId9', name: '9-99', color: '#FF0000' },
  ]);
  assert.deepEqual(res, { cleared: ['1-01'], kept: ['1-02'], skipped: ['9-99'] });
  assert.equal((await model.printTabs())[0].color, '');
  model.undo();
  assert.equal((await model.printTabs())[0].color, '#FF0000');
});

test('local Excel duplex print commands are registered and wired', async () => {
  const desktop = read('src-tauri/src/desktop.rs');
  for (const cmd of ['export_local_excel_pdfs', 'cancel_local_excel_pdf']) {
    assert.match(desktop, new RegExp('tauri::generate_handler!\\[[^\\]]*\\b' + cmd + '\\b'));
  }
  const files = read('src/lib/files.js');
  assert.ok(files.includes("invoke('export_local_excel_pdfs'"));
  assert.ok(files.includes("invoke('cancel_local_excel_pdf')"));
  const pane = read('src/lib/ExcelPane.svelte');
  assert.ok(pane.includes('exportLocalExcelPdfs'));

  const calls = [];
  const provider = new LocalWorkbookProvider({
    printTabs: async () => { calls.push('printTabs'); return []; },
    clearTabColors: async items => { calls.push(['clearTabColors', items.length]); return { cleared: [], kept: [], skipped: [] }; },
  });
  await provider.printTabs();
  await provider.clearTabColors([{ id: '1', name: '1-01', color: '#FF0000' }]);
  assert.deepEqual(calls, ['printTabs', ['clearTabColors', 1]]);
});

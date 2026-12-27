import test from 'node:test';
import assert from 'node:assert/strict';
import { planHighlights } from '../src/lib/catalog-highlights.js';

function scan(data, columns, extra = {}, options = {}) {
  const cells = { A3: { text: 'Năm: 2024' } };
  for (const [address, value] of Object.entries(data)) {
    cells[address] = typeof value === 'object' ? value : { text: String(value) };
  }
  return planHighlights({ id:'1', name:'1-1', signature:'s', maxCol:8, merges:[], cells, ...extra },
    { detailed:true, columns, ...options });
}

const addresses = row => row.issues.map(issue => issue.address);
const byColumn = (column, values) => scan(Object.fromEntries(values.map((value, i) =>
  [column + (i + 5), value])), [column]);

test('detailed scan distinguishes empty rows, note-only rows and merged headings from records', async () => {
  const row = await scan({
    A3:'2024', A5:{ text:'1', formula:true }, D5:'Hồ sơ', G7:'Chú ý', D8:'Tiêu đề',
    A9:2, D9:'Hồ sơ khác', A10:3
  }, ['A','G'], { merges:[{ r1:8, r2:8, c1:1, c2:8 }] });
  assert.deepEqual(addresses(row), ['A3','A5','A6','G7']);
  assert.match(row.issues[1].reason, /công thức/);
  assert.equal(row.status, 'review');
  assert.equal(row.changes.length, 0);
});

test('document numbers accept sub-numbers and annexes and normalize equivalent series', async () => {
  for (const numbers of [
    ['5','5a','5b','6'], ['38','38/1','39'],
    ['1/BC.UBX','2/BC-UBX','3/BC/UBX'], ['1/TLKT','2/TLKT-BS','3/2022/TLKT']
  ]) assert.deepEqual(addresses(await byColumn('B', numbers)), []);
  const annex = await scan({ B5:'1/QĐ', B6:'01/QĐ', D6:'Phụ lục kèm theo Quyết định số 1', B7:'2/QĐ' }, ['B']);
  assert.deepEqual(addresses(annex), []);
  const row = await byColumn('B', ['01/BC.UBX','1/BC/UBX','5/BC-UBX','3/BC.UBX','1/QĐ']);
  assert.deepEqual(addresses(row), ['B5','B6','B7','B8']);
  assert.match(row.issues[0].reason, /Trùng/);
  assert.match(row.issues[2].reason, /Nhảy số/);
  assert.match(row.issues[3].reason, /đi lùi/);
});

test('dates use A3 or the predominant year, calendar days and both Excel date systems', async () => {
  const row = await byColumn('C', ['29/02/2024','1/1/2024','31/4/2024','1/1/2023','03/2024','2024',45292]);
  assert.deepEqual(addresses(row), ['C7','C8','C9','C10']);
  assert.deepEqual(row.changes.map(i => i.address), ['C7','C8']);
  assert.match(row.issues[1].reason, /A3/);
  assert.equal((await scan({ C5:45292 - 1462 }, ['C'], { date1904:true })).status, 'correct');
  const inferred = await scan({ A3:'', C5:'2024', C6:'2/3/2024', C7:'1/1/2023' }, ['C']);
  assert.deepEqual(addresses(inferred), ['C5','C7']);
  assert.match(inferred.issues[1].reason, /chủ đạo/);
});

test('folio gaps distinguish proposed ranges, missing pages and isolated transcription errors', async () => {
  const range = await byColumn('F', ['1','4','5-5']);
  assert.deepEqual(addresses(range), ['F5','F7']);
  assert.equal(range.issues[0].suggestion, '1-3');
  assert.equal(range.issues[0].blocked, 'review');
  const gap = await byColumn('F', ['1-2','4']);
  assert.match(gap.changes[0].reason, /Khuyết tờ 3/);
  const spike = await byColumn('F', ['1-31','32','46','39']);
  assert.deepEqual(addresses(spike), ['F7']);
  assert.match(spike.issues[0].reason, /vọt cao/);
  const suspect = await byColumn('F', ['1-270','271','281','273']);
  assert.deepEqual(addresses(suspect), ['F7']);
  assert.equal((await byColumn('F',['1-6','7','8'])).status, 'correct');
  assert.match((await byColumn('F',['1-270','271','281'])).issues[0].reason, /7\/8/);
});

test('titles, names, agencies and H4 are review-only while H data errors are fillable in Tư pháp hộ tịch', async () => {
  const row = await scan({
    D5:'Về việc đăng ký khai sinh cho Nguyễn Văn An', E5:'UBND xã Minh An', F5:'1-3', H5:'1, 2, 3, GSK, Tờ khai',
    D6:'Về việc đăng ký kết hôn giữa Nguyễn Văn An', E6:'Nguyễn Văn An', F6:'4-6', H6:'1,01,BHYT',
    D7:'Về việc đăng ký lại khai sinh cho NGUYỄN VĂN BÌNH', E7:'UBND', F7:'7-9', H7:'1;2',
    D8:'Về việc đăng ký khai sinh cho Lê Thị Cúc', E8:'UBND xã Minh An', F8:'10-12', H8:'',
    D9:'Về việc đăng ký khai sinh cho Phạm Văn Dũng', E9:'UBND xã Minh An', F9:'13-15', H9:'1, 2, BHYT',
    D10:'Về việc đăng ký khai sinh cho Võ Văn Em', E10:'UBND xã Minh An', F10:'16', H10:''
  }, ['D','E','H'], {}, { docType:'tu_phap_ho_tich' });
  assert.deepEqual(addresses(row), ['H4','D6','E6','H6','D7','E7','H7','H8','H9']);
  assert.equal(row.issues[0].suggestion, 'Hồ sơ kèm theo');
  assert.equal(row.issues[0].blocked, 'review');
  assert.match(row.issues[3].reason, /Trùng mã.*Bảo Hiểm/);
  assert.match(row.issues[7].reason, /Thiếu hồ sơ kèm theo/);
  assert.equal(row.issues[8].blocked, 'review');
  assert.deepEqual(row.changes.map(i => i.address), ['H6','H7','H8']);
  assert.equal(row.status, 'ready');
});

test('Văn bản đi detailed scan excludes column H and skips civil-status title templates', async () => {
  await assert.rejects(
    scan({ B5:'1/BC', D5:'Thông báo', H5:'1, 2' }, ['D','H'], {}, { docType:'van_ban_di' }),
    /Cột kiểm tra không hợp lệ/
  );
  const admin = await scan({
    B5:'1/BC', D5:'Thông báo',
    B6:'2/BC', D6:'Thông báo',
    B7:'3/CV', D7:'Giấy khai sinh mẫu gửi đơn vị',
    H8:'1, 2'
  }, ['D'], {}, { docType:'van_ban_di' });
  assert.deepEqual(addresses(admin), ['D5','D6']);
  assert.match(admin.issues[0].reason, /ký hiệu BC.*Trùng/);
});

test('G appends reasons without repeating notes, and hand-colored cells stay out of the fill selection', async () => {
  const row = await scan({
    A5:{ text:'8', fill:'#ff0000' }, B5:{ text:'', fill:'#ffdd00' },
    C5:'02/2024', F5:'5-5', G5:'Đã đối chiếu; khuyết số, ký hiệu'
  }, ['A','B','C','F','G']);
  assert.deepEqual(row.issues.map(i => i.blocked), ['red','colored','review','','review']);
  const suggestion = row.issues.at(-1).suggestion;
  assert.match(suggestion, /^Đã đối chiếu; khuyết số, ký hiệu; Ngày tháng .*; Tờ số /);
  assert.deepEqual(row.changes.map(i => i.address), ['F5']);
  const checked = await scan({ D5:'Hồ sơ', C5:'02/2024', F5:'5-5', G5:suggestion }, ['B','C','F','G']);
  assert.deepEqual(addresses(checked), ['B5','C5','F5']);
});

// A name or note after the code is ignored: "84 (Đàm Linh)", "11-84 Đàm Linh", "11-84-Đàm Linh".
const NOTE = String.raw`(?=$|\s|\(|[-_.,]\p{L})`;
// Part number and/or letter attached to the dossier: "84.1", "84,1", "84a", "84.1a".
const FULL = new RegExp(String.raw`^(\d+)\s*-\s*(\d+)(?:([-_.,])(\d+))?(\p{L}+)?` + NOTE, 'u');
// "84-1" is box 84, so a dossier without a box cannot use "-" for its part.
const BARE = new RegExp(String.raw`^(\d+)(?:([_.,])(\d+))?(\p{L}+)?` + NOTE, 'u');

export function classify(name) {
  const value = name.trim().normalize('NFC');
  if (/^\p{L}/u.test(value)) return {kind: 'text'};
  const code = (dossier, mark, sub, letter) => ({
    dossier: BigInt(dossier),
    sub: sub === undefined ? -1n : BigInt(sub),
    comma: mark === ',',
    letter: (letter || '').toLocaleLowerCase('vi')
  });
  // Try the full code first so "11 - 84" is not mistaken for dossier 11 with a note.
  const full = FULL.exec(value);
  if (full) return {kind: 'full', box: BigInt(full[1]), ...code(...full.slice(2))};
  const bare = BARE.exec(value);
  return bare ? {kind: 'bare', ...code(...bare.slice(1))} : {kind: 'other'};
}

const compare = (a, b) => a < b ? -1 : a > b ? 1 : 0;
const compareDossier = (a, b) => compare(a.dossier, b.dossier) || compare(a.sub, b.sub)
  || compare(a.comma, b.comma) || a.letter.localeCompare(b.letter, 'vi');

function readTabs(tabs) {
  const ids = new Set();
  return tabs.map(({id, name, color}) => {
    if (id == null || id === '' || ids.has(String(id)) || typeof name !== 'string') {
      throw Error('Danh sách tab không hợp lệ. Hãy tải lại Google Sheet.');
    }
    ids.add(String(id));
    const key = classify(name);
    return {key, tab: {id, name, color, kind: key.kind}};
  });
}

// Tabs that look like the same dossier entered twice. Equal numbers in different
// boxes are normal when every box restarts its numbering, so they are skipped then.
function findDuplicates(items, hasNumberReset) {
  const groups = new Map();
  for (const {key, tab} of items) {
    if (key.kind !== 'full' && key.kind !== 'bare') continue;
    const code = [key.dossier, key.sub, key.comma, key.letter].join('|');
    groups.set(code, [...(groups.get(code) || []), {box: key.box, tab}]);
  }
  const duplicates = [];
  for (const group of groups.values()) {
    if (group.length < 2) continue;
    if (!hasNumberReset || group.some(item => item.box === undefined)) {
      duplicates.push(group.map(item => item.tab.id));
      continue;
    }
    const boxes = new Map();
    for (const {box, tab} of group) boxes.set(box, [...(boxes.get(box) || []), tab.id]);
    duplicates.push(...[...boxes.values()].filter(ids => ids.length > 1));
  }
  return duplicates;
}

function buildReport(items, after, hasNumberReset) {
  const before = items.map(item => item.tab);
  const counts = {text: 0, full: 0, bare: 0, other: 0};
  for (const tab of before) counts[tab.kind]++;
  const changed = after.reduce((count, tab, i) => count + Number(tab.id !== before[i].id), 0);
  return {before, after, counts, changed, hasNumberReset, duplicates: findDuplicates(items, hasNumberReset)};
}

function sortItems(items) {
  const of = kind => items.filter(item => item.key.kind === kind);
  const full = of('full').sort((a, b) => compare(a.key.box, b.key.box) || compareDossier(a.key, b.key));
  const bare = of('bare').sort((a, b) => compareDossier(a.key, b.key));

  // Mixing both numbering schemes in one comparator would create cycles
  // when a new box restarts dossier numbers. Merge at the first larger code.
  const after = of('text');
  let next = 0, hasNumberReset = false;
  for (const [index, item] of full.entries()) {
    if (index && item.key.dossier < full[index - 1].key.dossier) hasNumberReset = true;
    while (next < bare.length && compareDossier(bare[next].key, item.key) < 0) after.push(bare[next++]);
    after.push(item);
  }
  after.push(...bare.slice(next), ...of('other'));
  return {after: after.map(item => item.tab), hasNumberReset};
}

export function planTabSort(tabs) {
  const items = readTabs(tabs);
  const {after, hasNumberReset} = sortItems(items);
  return buildReport(items, after, hasNumberReset);
}

/** Đưa tab về thứ tự đã lưu; tab tạo sau đó vẫn đứng ngay sau tab liền trước hiện tại. */
export function planTabRestore(tabs, savedIds) {
  const items = readTabs(tabs);
  const rank = new Map(savedIds.map((id, i) => [String(id), i]));
  const known = tab => rank.has(String(tab.id));
  const before = items.map(item => item.tab);
  const after = before.filter(known).sort((a, b) => rank.get(String(a.id)) - rank.get(String(b.id)));
  before.forEach((tab, i) => {
    if (!known(tab)) after.splice(i ? after.indexOf(before[i - 1]) + 1 : 0, 0, tab);
  });
  return buildReport(items, after, sortItems(items).hasNumberReset);
}

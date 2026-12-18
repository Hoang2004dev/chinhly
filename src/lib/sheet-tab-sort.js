export function classify(name) {
  const value = name.trim();
  if (/^\p{L}/u.test(value)) return {kind: 'text'};
  if (/^\d+$/.test(value)) return {kind: 'bare', dossier: BigInt(value)};
  // Ignore annotations after whitespace or an opening parenthesis, keeping the original title.
  const match = /^(\d+)-(\d+)(?:([-_.,])(\d+))?(?=$|\s|\()/.exec(value);
  if (!match) return {kind: 'other'};
  return {
    kind: 'full',
    box: BigInt(match[1]),
    dossier: BigInt(match[2]),
    sub: match[4] === undefined ? -1n : BigInt(match[4]),
    comma: match[3] === ','
  };
}

const compare = (a, b) => a < b ? -1 : a > b ? 1 : 0;

export function planTabSort(tabs) {
  const before = [], text = [], full = [], bare = [], other = [];
  const ids = new Set();
  for (const {id, name, color} of tabs) {
    if (id == null || id === '' || ids.has(String(id)) || typeof name !== 'string') {
      throw Error('Danh sách tab không hợp lệ. Hãy tải lại Google Sheet.');
    }
    ids.add(String(id));
    const key = classify(name);
    const tab = {id, name, color, kind: key.kind};
    before.push(tab);
    if (key.kind === 'text') text.push(tab);
    else if (key.kind === 'full') full.push({...key, tab});
    else if (key.kind === 'bare') bare.push({...key, tab});
    else other.push(tab);
  }
  full.sort((a, b) => compare(a.box, b.box) || compare(a.dossier, b.dossier)
    || compare(a.sub, b.sub) || compare(a.comma, b.comma));
  bare.sort((a, b) => compare(a.dossier, b.dossier));

  // Mixing both numbering schemes in one comparator would create cycles
  // when a new box restarts dossier numbers. Merge at the first larger dossier.
  const after = [...text];
  let next = 0, hasNumberReset = false;
  for (const [index, item] of full.entries()) {
    if (index && item.dossier < full[index - 1].dossier) hasNumberReset = true;
    while (next < bare.length && bare[next].dossier < item.dossier) after.push(bare[next++].tab);
    after.push(item.tab);
  }
  while (next < bare.length) after.push(bare[next++].tab);
  after.push(...other);
  const counts = {text: text.length, full: full.length, bare: bare.length, other: other.length};
  const changed = after.reduce((count, tab, i) => count + Number(tab.id !== before[i].id), 0);
  return {before, after, counts, changed, hasNumberReset};
}

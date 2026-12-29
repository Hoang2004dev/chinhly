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


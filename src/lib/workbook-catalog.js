// Bulk tools may touch hundreds of tabs. Keep only previously opened sheets
// cached, and only retain the actual edit patches in the undo history.
export async function catalogBase(model, sheet) {
  const cached = sheet.base;
  const base = cached || await model.load(sheet);
  if (!cached) delete sheet.base;
  if (base.invalidSerialAddress) {
    throw Error('Địa chỉ ô ' + base.invalidSerialAddress + ' không rõ hoặc bị trùng trên tab ' + sheet.name + '.');
  }
  return base;
}

export async function catalogFingerprint(sheet, base, merges, records, maxCol) {
  records.sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0);
  const source = JSON.stringify([sheet.id, sheet.name, base.maxRow, maxCol, merges, records]);
  const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(source));
  return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join('');
}

export function commitCatalog(model, prepared) {
  function put(side) {
    for (const [sheet, changes] of prepared) {
      if (changes.maxCol && sheet.base) sheet.base.maxCol = changes.maxCol[side];
      for (const [address, patch] of changes[side]) {
        if (patch === undefined) sheet.edits.delete(address);
        else sheet.edits.set(address, patch);
      }
    }
  }
  if ([...prepared.values()].some(p => p.after.size)) model.txn(() => put('after'), () => put('before'));
  return model.status();
}

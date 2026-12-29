const PREFIX = 'doi-chieu.sheets-recovery.v1.';

// Each opening has its own record so a later session cannot overwrite a crash backup.
export function createSheetsRecovery(storage, spreadsheetId, title, sessionKey) {
  const key = PREFIX + encodeURIComponent(spreadsheetId) + '.' + sessionKey;
  let record = { version: 1, spreadsheetId, title, updatedAt: '', state: 'pending', ops: [], draft: null };
  function write(next) {
    const value = { ...next, updatedAt: new Date().toISOString() };
    if (!value.ops.length && !value.draft) storage.removeItem(key);
    else storage.setItem(key, JSON.stringify(value));
    record = value;
  }
  return {
    key,
    setOps(ops, state = record.state) { write({ ...record, ops: structuredClone(ops), state }); },
    setDraft(draft) { write({ ...record, draft: draft ? structuredClone(draft) : null }); }
  };
}

export function listSheetsRecovery(storage, spreadsheetId) {
  const prefix = PREFIX + encodeURIComponent(spreadsheetId) + '.';
  const records = [];
  for (let i = 0; i < storage.length; i++) {
    const key = storage.key(i);
    if (!key?.startsWith(prefix)) continue;
    try {
      const record = JSON.parse(storage.getItem(key));
      if (record?.version === 1 && record.spreadsheetId === spreadsheetId) records.push({ key, record });
    } catch { /* Keep unreadable records untouched. */ }
  }
  return records.sort((a, b) => (b.record.updatedAt || '').localeCompare(a.record.updatedAt || ''));
}

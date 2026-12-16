let database;

function openDatabase() {
  if (database) return database;
  database = new Promise((resolve, reject) => {
    const request = indexedDB.open('doi-chieu.google-sheet-drafts', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('spreadsheets');
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  }).catch(error => {
    database = undefined;
    throw error;
  });
  return database;
}

async function transact(mode, operation) {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('spreadsheets', mode);
    const request = operation(tx.objectStore('spreadsheets'));
    tx.oncomplete = () => resolve(request.result);
    tx.onabort = () => reject(tx.error || request.error);
  });
}

export const googleSheetDraftStore = {
  async load(spreadsheetId) {
    return (await transact('readonly', store => store.get(spreadsheetId))) || new Map();
  },
  save(spreadsheetId, drafts) {
    return transact('readwrite', store => drafts.size
      ? store.put(drafts, spreadsheetId)
      : store.delete(spreadsheetId));
  },
};

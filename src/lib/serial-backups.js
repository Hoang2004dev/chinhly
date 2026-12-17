// Keep the last run per document in the desktop WebView's local database.
// Only serial values and fingerprints are stored, never the contents of B:H.
function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('doi-chieu.stt', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('runs');
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(Error('Kho sao lưu STT đang bận.'));
    request.onsuccess = () => resolve(request.result);
  });
}

async function access(key, data) {
  const db = await openDatabase();
  try {
    return await new Promise((resolve, reject) => {
      const writing = data !== undefined;
      const tx = writing
        ? db.transaction('runs', 'readwrite', { durability: 'strict' })
        : db.transaction('runs', 'readonly');
      const store = tx.objectStore('runs');
      const request = writing ? store.put(data, key) : store.get(key);
      tx.oncomplete = () => resolve(request.result);
      tx.onabort = () => reject(tx.error || Error('Giao dịch sao lưu STT bị hủy.'));
    });
  } finally {
    db.close();
  }
}

export const serialBackups = {
  async save(key, run) {
    const data = JSON.stringify(run);
    await access(key, data);
    if (await access(key) !== data) throw Error('Không xác minh được bản sao lưu STT.');
  },
  async load(key) {
    const data = await access(key);
    return data ? JSON.parse(data) : null;
  }
};

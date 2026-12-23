// Thứ tự tab trước lần sắp xếp gần nhất của mỗi bảng; chỉ lưu mã tab, không lưu nội dung.
const PREFIX = 'doi-chieu.tab-order.v1:';
const browserStorage = () => (typeof localStorage !== 'undefined' ? localStorage : null);

export function createTabOrderBackups(getStorage = browserStorage) {
  return {
    load(book) {
      try {
        const data = JSON.parse(getStorage()?.getItem(PREFIX + book) || 'null');
        return Number.isFinite(data?.at) && Array.isArray(data.ids) && data.ids.length ? data : null;
      } catch {
        return null;
      }
    },
    /** backup = null để xóa. Trả về false nếu không lưu được. */
    save(book, backup) {
      try {
        const storage = getStorage();
        if (!storage) return false;
        if (backup) storage.setItem(PREFIX + book, JSON.stringify(backup));
        else storage.removeItem(PREFIX + book);
        return true;
      } catch {
        return false;
      }
    }
  };
}

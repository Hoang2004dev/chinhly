import { planTabSort, planTabRestore } from './sheet-tab-sort.js';
import { createTabOrderBackups } from './tab-order-backups.js';

/**
 * Sắp xếp tab của tệp Excel cục bộ, cùng quy tắc và báo cáo với Google Sheets.
 * Thứ tự cũ được lưu theo tên tab vì Excel có thể đánh lại mã liên kết của sheet khi lưu.
 */
export function createLocalTabSort(book, key, backups = createTabOrderBackups()) {
  const id = 'excel:' + key;
  const restorePlan = (tabs, backup) => {
    const byName = new Map(tabs.map(t => [t.name, t.id]));
    return planTabRestore(tabs, backup.ids.filter(name => byName.has(name)).map(name => byName.get(name)));
  };
  return {
    async preview() { return planTabSort((await book.info()).sheets); },
    backupAt: () => backups.load(id)?.at || null,
    async restore() {
      const backup = backups.load(id);
      if (!backup) throw Error('Chưa có thứ tự cũ để khôi phục cho tệp này trên máy.');
      return { restoreAt: backup.at, ...restorePlan((await book.info()).sheets, backup) };
    },
    async apply(report) {
      const backup = backups.load(id);
      if (report.restoreAt && backup?.at !== report.restoreAt)
        throw Error('Thứ tự đã lưu không còn khớp. Hãy đọc lại danh sách.');
      const { before, after, changed } = report.restoreAt ? restorePlan(report.before, backup) : planTabSort(report.before);
      if (!changed) return 0;
      await book.sortTabs(before.map(({ id, name }) => ({ id, name })), after.map(t => t.id));
      backups.save(id, { at: Math.max(Date.now(), (backup?.at || 0) + 1), ids: before.map(t => t.name) });
      return changed;
    },
  };
}

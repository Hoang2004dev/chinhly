<script>
  import { onMount } from 'svelte';
  import './catalog-batch.css';
  import { formatOpenedAt } from '../gsheet-url.js';

  export let fileName = '';
  export let liveSync = true;
  export let onscan;
  export let onapply;
  /** Xem trước việc đưa tab về thứ tự trước lần xếp gần nhất. */
  export let onrestore;
  /** Thời điểm của lần xếp có thể khôi phục, hoặc null. */
  export let getBackupAt = () => null;
  export let onclose;

  const fmt = new Intl.NumberFormat('vi-VN').format;
  const labels = { text: 'Bắt đầu bằng chữ', full: 'Đủ mã', bare: 'Thiếu số hộp', other: 'Không nhận diện' };
  const filters = [
    ['all', 'Tất cả'], ['changed', 'Đổi vị trí'], ['duplicate', 'Có thể trùng tập'],
    ['bare', labels.bare], ['other', labels.other], ['full', labels.full], ['text', labels.text]
  ];
  let dialog, report = null, phase = '', error = '', completed = false, backupAt = null, filter = 'all';

  $: duplicateIds = new Set(report?.duplicates.flat());
  $: rows = report ? toRows(report, duplicateIds) : [];
  $: counts = Object.fromEntries(filters.map(([id]) => [id, rows.filter(row => matches(row, id)).length]));
  $: shown = rows.filter(row => matches(row, filter));

  function toRows({ before, after }, duplicates) {
    const from = new Map(before.map((tab, i) => [tab.id, i + 1]));
    return after.map((tab, i) => ({
      tab, position: i + 1, from: from.get(tab.id), old: before[i],
      changed: before[i].id !== tab.id, duplicate: duplicates.has(tab.id)
    }));
  }
  const matches = (row, id) => id === 'all' || row[id] === true || row.tab.kind === id;

  onMount(() => {
    dialog.showModal();
    run('scan');
  });

  async function run(action) {
    if (phase || (action === 'apply' && (!report?.changed || completed))) return;
    phase = action;
    error = '';
    try {
      if (action === 'apply') {
        await onapply(report);
        completed = true;
      } else {
        completed = false;
        filter = 'all';
        report = await (action === 'restore' ? onrestore() : onscan());
      }
    } catch (err) {
      report = null;
      error = err?.message || String(err);
    } finally {
      backupAt = getBackupAt();
      phase = '';
    }
  }

  function close() {
    if (phase) return;
    dialog.close();
    onclose();
  }
</script>

<dialog class="catalog-batch" bind:this={dialog} aria-label="Sắp xếp tất cả tab" on:cancel|preventDefault={close}>
  <header>
    <h2>Sắp xếp tất cả tab</h2>
    <span class="source" class:live={liveSync}>{liveSync ? 'Google Sheets' : 'Excel cục bộ'}</span>
    <span class="file" title={fileName}>{fileName}</span>
    <button type="button" class="close" aria-label="Đóng hộp thoại" disabled={!!phase} on:click={close}>×</button>
  </header>
  <section class="rules">
    <p>Tab chữ lên đầu theo thứ tự cũ. Các mã hồ sơ tăng dần theo <b>hộp → hồ sơ → số phụ</b>. Tab chỉ có số được chèn theo số hồ sơ. Tên không nhận diện được xếp cuối.</p>
    <p>Bỏ qua tên hoặc ghi chú đứng sau mã, kể cả tab thiếu số hộp. Ví dụ 11-83 → 11-84 (Nguyễn Văn A) → 84 (Đàm Linh) → 84a → 84.1 → 84,1 → 11-85.</p>
  </section>
  {#if phase}
    <div class="progress" role="status">
      <strong>{phase === 'apply' ? 'Đang ghi thứ tự mới và kiểm tra kết quả…' : 'Đang đọc danh sách tab…'}</strong>
      <progress></progress>
    </div>
  {:else if error}
    <p class="notice error" role="alert">{error}</p>
  {:else if report}
    <div class="summary" role="status">
      <strong>
        {#if completed}
          {liveSync ? 'Đã xác minh thứ tự mới trên Google Sheets' : 'Đã đổi thứ tự tab. Nhấn Ctrl+S / ⌘S để lưu vào tệp Excel'}
        {:else if report.restoreAt}
          {report.changed ? `Khôi phục thứ tự cũ: ${fmt(report.changed)} tab sẽ đổi vị trí` : 'Các tab đang ở đúng thứ tự cũ'}
        {:else if report.changed}
          {fmt(report.changed)} tab sẽ đổi vị trí
        {:else}
          Các tab đã đúng thứ tự
        {/if}
      </strong>
      <span>{report.restoreAt ? `Thứ tự trước lần xếp: ${formatOpenedAt(report.restoreAt)}` : `${fmt(report.before.length)} tab hiển thị`}</span>
    </div>
    <div class="filters" role="group" aria-label="Lọc danh sách tab">
      {#each filters as [id, label] (id)}
        {#if id === 'all' || counts[id]}
          <button type="button" class:warn={id === 'other' || id === 'duplicate'} aria-pressed={filter === id} on:click={() => (filter = id)}>{label} {fmt(counts[id])}</button>
        {/if}
      {/each}
    </div>
    {#if duplicateIds.size}
      <p class="notice warn">Có {fmt(report.duplicates.length)} số tập xuất hiện ở nhiều tab, có thể bị nhập hai lần. Bấm “Có thể trùng tập” để kiểm tra. Việc sắp xếp không xóa hay gộp tab nào.</p>
    {/if}
    {#if !report.restoreAt && report.hasNumberReset && report.counts.bare}
      <p class="notice warn">Số hồ sơ giảm khi sang hộp mới. Tab thiếu số hộp được chèn trước hồ sơ đầu tiên có số lớn hơn.</p>
    {/if}
    <div class="list">
      <table aria-label="So sánh thứ tự tab">
        <thead>
          <tr><th>Vị trí</th><th>{completed ? 'Trước khi xếp' : 'Hiện tại'}</th><th>{report.restoreAt ? 'Sau khi khôi phục' : 'Sau khi xếp'}</th><th>Từ vị trí</th><th>Loại tab</th></tr>
        </thead>
        <tbody>
          {#each shown as { tab, old, position, from, changed, duplicate } (tab.id)}
            <tr class:changed>
              <td>{position}</td>
              <td title={old.name}>{old.name}</td>
              <td title={tab.name}>{tab.name}</td>
              <td>{from}</td>
              <td class:warn={duplicate || tab.kind === 'other' || tab.kind === 'bare'}>{labels[tab.kind]}{duplicate ? ' · có thể trùng' : ''}</td>
            </tr>
          {/each}
        </tbody>
      </table>
    </div>
  {/if}
  <footer>
    <p>Chỉ đổi vị trí tab hiển thị{liveSync ? ' trên Google Sheets' : ''}. Tab ẩn giữ nguyên vị trí.{liveSync ? '' : ' Có thể hoàn tác bằng Ctrl+Z / ⌘Z.'}</p>
    <div class="buttons">
      {#if !completed}
        <button type="button" disabled={!!phase} on:click={() => run('scan')}>{report?.restoreAt ? 'Quay lại sắp xếp' : 'Đọc lại danh sách'}</button>
      {/if}
      {#if backupAt && (completed || !report?.restoreAt)}
        <button type="button" disabled={!!phase} title={'Xem trước thứ tự trước lần xếp ' + formatOpenedAt(backupAt)} on:click={() => run('restore')}>Khôi phục thứ tự cũ…</button>
      {/if}
      <span class="spacer"></span>
      <button type="button" disabled={!!phase} on:click={close}>{completed || !report?.changed ? 'Đóng' : 'Hủy'}</button>
      {#if !completed}
        <button type="button" class="primary" disabled={!!phase || !report?.changed} on:click={() => run('apply')}>{report?.restoreAt ? 'Khôi phục' : 'Áp dụng'}</button>
      {/if}
    </div>
  </footer>
</dialog>

<style>
  table { width: 100%; border-spacing: 0; table-layout: fixed; text-align: left; }
  th, td { padding: 7px 12px; border-bottom: 1px solid var(--ui-border); }
  th { position: sticky; top: 0; background: var(--ui-ribbon); color: var(--ui-muted); font-size: var(--fs); }
  th:is(:first-child, :nth-child(4)), td:is(:first-child, :nth-child(4)) { width: 76px; text-align: right; color: var(--ui-muted); }
  th:last-child, td:last-child { width: 190px; font-size: var(--fs); }
  td { overflow: hidden; white-space: pre; text-overflow: ellipsis; }
  .changed td:nth-child(3) { background: var(--ui-success-soft); color: var(--ui-success); font-weight: 600; }
</style>

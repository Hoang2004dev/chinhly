<script>
  import { onMount } from 'svelte';
  import './catalog-batch.css';

  export let fileName = '';
  export let onscan;
  export let onapply;
  export let onclose;

  const fmt = new Intl.NumberFormat('vi-VN').format;
  const labels = { text: 'Bắt đầu bằng chữ', full: 'Đủ mã', bare: 'Thiếu số hộp', other: 'Không nhận diện' };
  let dialog, report = null, phase = '', error = '', completed = false;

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
        report = await onscan();
      }
    } catch (err) {
      report = null;
      error = err?.message || String(err);
    } finally {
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
    <span class="source live">Google Sheets</span>
    <span class="file" title={fileName}>{fileName}</span>
    <button type="button" class="close" aria-label="Đóng hộp thoại" disabled={!!phase} on:click={close}>×</button>
  </header>
  <section class="rules">
    <p>Tab chữ lên đầu theo thứ tự cũ. Các mã hồ sơ tăng dần theo <b>hộp → hồ sơ → số phụ</b>. Tab chỉ có số được chèn theo số hồ sơ. Tên không nhận diện được xếp cuối.</p>
    <p>Bỏ qua ghi chú trong ngoặc hoặc sau khoảng trắng khi xếp. Ví dụ 51-221 → 52-222 (Nguyễn Văn A) → 52-222.1 → 52-222,1.</p>
  </section>
  {#if phase}
    <div class="progress" role="status">
      <strong>{phase === 'apply' ? 'Đang sắp xếp và kiểm tra kết quả…' : 'Đang đọc danh sách tab…'}</strong>
      <progress></progress>
    </div>
  {:else if error}
    <p class="notice error" role="alert">{error}</p>
  {:else if report}
    <div class="summary" role="status">
      <strong>
        {#if completed}
          Đã xác minh thứ tự mới trên Google Sheets
        {:else if report.changed}
          {fmt(report.changed)} tab sẽ đổi vị trí
        {:else}
          Các tab đã đúng thứ tự
        {/if}
      </strong>
      <span>{fmt(report.before.length)} tab hiển thị</span>
    </div>
    <div class="counts">
      {#each Object.entries(labels) as [key, label]}
        <span class:warn={key === 'other' && report.counts.other}>{label} <b>{fmt(report.counts[key])}</b></span>
      {/each}
    </div>
    {#if report.hasNumberReset && report.counts.bare}
      <p class="notice warn">Số hồ sơ giảm khi sang hộp mới. Tab thiếu số hộp được chèn trước hồ sơ đầu tiên có số lớn hơn.</p>
    {/if}
    <div class="list">
      <table aria-label="So sánh thứ tự tab">
        <thead>
          <tr><th>Vị trí</th><th>{completed ? 'Trước khi xếp' : 'Hiện tại'}</th><th>Sau khi xếp</th><th>Loại tab sau khi xếp</th></tr>
        </thead>
        <tbody>
          {#each report.after as tab, i (tab.id)}
            {@const old = report.before[i]}
            <tr class:changed={old.id !== tab.id}>
              <td>{i + 1}</td>
              <td title={old.name}>{old.name}</td>
              <td title={tab.name}>{tab.name}</td>
              <td class:warn={tab.kind === 'other' || tab.kind === 'bare'}>{labels[tab.kind]}</td>
            </tr>
          {/each}
        </tbody>
      </table>
    </div>
  {/if}
  <footer>
    <p>Chỉ đổi vị trí tab hiển thị trên Google Sheets. Tab ẩn giữ nguyên vị trí.</p>
    <div class="buttons">
      {#if !completed}
        <button type="button" disabled={!!phase} on:click={() => run('scan')}>Đọc lại danh sách</button>
      {/if}
      <span class="spacer"></span>
      <button type="button" disabled={!!phase} on:click={close}>{completed || !report?.changed ? 'Đóng' : 'Hủy'}</button>
      {#if !completed}
        <button type="button" class="primary" disabled={!!phase || !report?.changed} on:click={() => run('apply')}>Áp dụng</button>
      {/if}
    </div>
  </footer>
</dialog>

<style>
  .counts { display: flex; flex-wrap: wrap; gap: 4px 20px; padding: 8px 16px 10px; color: #465e70; font-size: 12px; }
  .counts b { margin-left: 3px; }
  table { width: 100%; border-spacing: 0; table-layout: fixed; text-align: left; }
  th, td { padding: 7px 12px; border-bottom: 1px solid #e6edf2; }
  th { position: sticky; top: 0; background: #f2f6fa; color: #455d72; font-size: 12px; }
  th:first-child, td:first-child { width: 70px; text-align: right; color: #52697b; }
  th:last-child, td:last-child { width: 160px; font-size: 12px; }
  td { overflow: hidden; white-space: pre; text-overflow: ellipsis; }
  .changed td:nth-child(3) { background: #eef8f4; color: #146347; font-weight: 600; }
</style>

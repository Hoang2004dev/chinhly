<script>
  import { onMount } from 'svelte';
  import { findMissingVolumes, formatMissingVolumes } from '../missing-volumes.js';
  import './catalog-batch.css';

  export let fileName = '';
  export let liveSync = false;
  export let onscan;
  export let onclose;

  let dialog, report = null, busy = false, error = '', copied = false;
  $: list = report ? formatMissingVolumes(report) : '';
  $: output = report?.count ? 'Các tập bị thiếu: ' + list : '';

  onMount(() => { dialog.showModal(); scan(); });

  async function scan() {
    if (busy) return;
    busy = true; error = ''; copied = false; report = null;
    try { report = findMissingVolumes(await onscan()); }
    catch (err) { error = err?.message || String(err); }
    finally { busy = false; }
  }

  async function copy() {
    try {
      await navigator.clipboard.writeText(output);
      copied = true;
      error = '';
    } catch {
      error = 'Không thể sao chép tự động. Hãy chọn nội dung bên dưới và nhấn Ctrl+C.';
    }
  }

  function close() { if (!busy) { dialog.close(); onclose(); } }
</script>

<dialog class="catalog-batch" bind:this={dialog} aria-label="Báo cáo tập bị thiếu" on:cancel|preventDefault={close}>
  <header>
    <h2>Báo cáo tập bị thiếu</h2>
    <span class="source" class:live={liveSync}>{liveSync ? 'Google Sheets' : 'Excel cục bộ'}</span>
    <span class="file" title={fileName}>{fileName}</span>
    <button type="button" class="close" aria-label="Đóng hộp thoại" disabled={busy} on:click={close}>×</button>
  </header>
  <section class="rules">
    <p>Kiểm tra từ tập 1 đến số tập lớn nhất tìm thấy trong các tab hiển thị. Ví dụ: 1-2 và 2 đều là tập 2; 2-6 là tập 6.</p>
  </section>
  {#if busy}
    <div class="progress" role="status"><strong>Đang đọc danh sách tab…</strong><progress></progress></div>
  {:else}
    {#if error}<p class="notice error" role="alert">{error}</p>{/if}
    {#if report}
      <div class="summary" role="status">
        <strong>{!report.present ? 'Không tìm thấy số tập' : report.count ? 'Thiếu ' + report.count.toLocaleString('vi-VN') + ' tập' : 'Không thiếu tập trong khoảng đã kiểm tra'}</strong>
        {#if report.max}<span>Đã kiểm tra từ 1 đến {report.max.toString()}</span>{/if}
      </div>
      {#if report.count}
        <div class="result">
          <label for="missing-volume-result">Danh sách để gửi cho nhóm</label>
          <textarea id="missing-volume-result" readonly value={output} on:focus={e => e.currentTarget.select()}></textarea>
          <span>Các số liên tiếp được ghi thành khoảng, ví dụ 7–10.</span>
        </div>
      {/if}
      {#if report.unrecognized.length}
        <details class="unrecognized">
          <summary>Không nhận diện {report.unrecognized.length} tab bắt đầu bằng số</summary>
          <p>{report.unrecognized.join(', ')}</p>
        </details>
      {/if}
    {/if}
  {/if}
  <footer>
    <div class="buttons">
      <button type="button" disabled={busy} on:click={scan}>Kiểm tra lại</button>
      <span class="spacer"></span>
      <button type="button" disabled={busy} on:click={close}>Đóng</button>
      {#if report?.count}<button type="button" class="primary" on:click={copy}>{copied ? 'Đã sao chép' : 'Sao chép danh sách'}</button>{/if}
    </div>
  </footer>
</dialog>

<style>
  .result { display: grid; gap: 7px; padding: 14px 16px; }
  .result label { font-weight: 600; color: var(--ui-text); }
  .result textarea { box-sizing: border-box; width: 100%; min-height: 110px; resize: vertical; padding: 9px; font: inherit; }
  .result span, .unrecognized { color: var(--ui-muted); font-size: var(--fs); }
  .unrecognized { padding: 0 16px; overflow-wrap: anywhere; }
  .unrecognized summary { cursor: pointer; color: var(--ui-warm); }
</style>

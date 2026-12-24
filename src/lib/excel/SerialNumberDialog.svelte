<script>
  import { onMount } from 'svelte';
  import './catalog-batch.css';

  export let fileName = '';
  export let liveSync = false;
  export let onscan;
  export let onrestorePreview;
  export let onapply;
  export let onclose;

  const labels = {
    correct: 'Đã đúng', empty: 'Không có dữ liệu', skipped: 'Bỏ qua',
    unavailable: 'Không thể sửa', changed: 'Dữ liệu đã đổi', unknown: 'Chưa xác minh',
    error: 'Lỗi', cancelled: 'Chưa thực hiện'
  };
  const fmt = new Intl.NumberFormat('vi-VN').format;
  const dateTime = new Intl.DateTimeFormat('vi-VN', { dateStyle: 'short', timeStyle: 'medium' });
  const sampleSize = 12;
  let dialog, report = null, restoring = false, completed = false, skipBlanks = false;
  let phase = '', stopping = false, progress = {}, message = '', error = '';
  let filter = 'all', expanded = null, offset = 0, backupTime = '';

  function group(status) {
    if (status === 'ready' || status === 'applied') return status;
    if (status === 'correct') return 'correct';
    if (['empty', 'skipped', 'cancelled'].includes(status)) return 'skipped';
    return 'review';
  }
  function display(value) {
    if (value == null || value === '') return '(trống)';
    if (typeof value !== 'string') return String(value);
    return value.trim() ? '“' + value + '”' : '(khoảng trắng)';
  }

  $: busy = !!phase;
  $: rows = report?.rows || [];
  $: target = completed ? 'applied' : 'ready';
  $: targetRows = rows.filter(row => row.status === target);
  $: cellCount = targetRows.reduce((sum, row) => sum + (row.changes?.length || 0), 0);
  $: affected = fmt(cellCount) + ' ô trên ' + fmt(targetRows.length) + ' tab';
  $: action = restoring ? 'Khôi phục' : 'Đánh lại STT';
  $: filters = [
    ['all', 'Tất cả', rows.length],
    [target, completed ? 'Đã áp dụng' : 'Cần sửa', targetRows.length],
    ['correct', 'Đã đúng', rows.filter(row => group(row.status) === 'correct').length],
    ['skipped', 'Bỏ qua', rows.filter(row => group(row.status) === 'skipped').length],
    ['review', 'Cần kiểm tra', rows.filter(row => group(row.status) === 'review').length]
  ];
  $: visible = filter === 'all' ? rows : rows.filter(row => group(row.status) === filter);

  onMount(() => {
    dialog.showModal();
    run('scan');
  });

  async function run(operation) {
    if (phase || (operation === 'apply' && (completed || report?.cancelled || !cellCount))) return;
    phase = operation;
    stopping = false;
    progress = {};
    message = error = '';
    expanded = null;
    const options = {
      onProgress: value => { progress = value; },
      isCancelled: () => stopping
    };
    try {
      if (operation === 'apply') {
        // Submit the entire reviewed plan, never just the visible filter.
        report = await onapply(report, options);
        completed = true;
        message = report.message || (stopping || report.cancelled ? 'Đã dừng. Kiểm tra kết quả từng tab bên dưới.' : '');
      } else {
        restoring = operation === 'restore';
        backupTime = '';
        report = null;
        completed = false;
        const next = restoring
          ? await onrestorePreview(options)
          : await onscan({ ...options, skipBlanks });
        if (stopping || next.cancelled) {
          message = 'Đã dừng xem trước. Chưa thay đổi ô nào.';
          return;
        }
        report = next;
        restoring = !!report.restore;
        const when = Date.parse(report.createdAt);
        if (restoring && Number.isFinite(when)) backupTime = dateTime.format(when);
        message = report.message || '';
      }
      const status = completed ? 'applied' : 'ready';
      filter = completed && report.rows.some(row => group(row.status) === 'review')
        ? 'review'
        : report.rows.some(row => row.status === status) ? status : 'all';
    } catch (err) {
      // A failed request may already have changed some tabs. Require a fresh preview.
      report = null;
      error = err?.message || String(err);
      if (operation === 'apply') message = 'Hãy quét lại để kiểm tra các ô trước khi tiếp tục.';
    } finally {
      phase = '';
      stopping = false;
    }
  }

  function close() {
    if (phase) { stopping = true; return; }
    dialog.close();
    onclose();
  }
</script>

<dialog
  class="catalog-batch"
  bind:this={dialog}
  aria-label={restoring ? 'Khôi phục STT' : 'Đánh lại STT'}
  on:cancel|preventDefault={close}
>
  <header>
    <h2>{restoring ? 'Khôi phục STT' : 'Đánh lại STT'}</h2>
    <span class="source" class:live={liveSync}>{liveSync ? 'Google Sheets' : 'Excel cục bộ'}</span>
    <span class="file" title={fileName}>{fileName}</span>
    <button type="button" class="close" aria-label="Đóng hộp thoại" disabled={busy} on:click={close}>×</button>
  </header>

  <section class="rules">
    {#if restoring}
      <p>Xem lại các ô cột A từ bản sao lưu STT gần nhất của bảng này{#if backupTime}{' lúc '}<b>{backupTime}</b>{/if}. Giữ nguyên thứ tự dòng và các cột khác.</p>
    {:else}
      <p>Áp dụng cho các tab hiển thị có tên bắt đầu bằng chữ số. Đánh số từ <b>1 ở A5</b> đến dòng cuối có dữ liệu ở <b>B–H</b>. Giữ nguyên thứ tự dòng và các cột khác.</p>
      <label>
        <input type="checkbox" checked={skipBlanks} disabled={busy}
          on:change={e => { skipBlanks = e.currentTarget.checked; run('scan'); }} />
        Bỏ qua dòng trống giữa bảng
        <span>{skipBlanks ? 'Giữ nguyên ô A nếu B–H đều trống.' : 'Mặc định vẫn tính dòng trống.'}</span>
      </label>
    {/if}
  </section>

  {#if busy}
    <div class="progress" role="status">
      <strong>{stopping ? 'Đang dừng…' : phase === 'apply' ? (restoring ? 'Đang khôi phục…' : 'Đang đánh lại STT…') : 'Đang kiểm tra để xem trước…'}</strong>
      {#if progress.total > 0}
        <progress value={progress.current || 0} max={progress.total}></progress>
        <span>{fmt(progress.current || 0)}/{fmt(progress.total)} tab {progress.name ? ' · ' + progress.name : ''}</span>
      {:else}
        <progress></progress>
      {/if}
      {#if phase === 'apply' && stopping}<span>Các thay đổi đã áp dụng vẫn được giữ lại.</span>{/if}
    </div>
  {:else}
    {#if error}<p class="notice error" role="alert">{error}</p>{/if}
    {#if message}<p class="notice" role="status">{message}</p>{/if}
    {#if report}
      <div class="summary" role="status">
        <strong>{completed ? (restoring ? 'Đã khôi phục' : 'Đã đánh lại STT') : 'Xem trước'} · {affected}</strong>
        {#if !completed && cellCount}<span>Áp dụng cho tất cả tab cần sửa, kể cả khi lọc danh sách.</span>{/if}
      </div>
      <div class="filters" role="group" aria-label="Lọc kết quả theo tab">
        {#each filters as [id, label, count] (id)}
          <button type="button" aria-pressed={filter === id} class:warn={id === 'review' && count > 0}
            disabled={!count} on:click={() => { filter = id; expanded = null; }}>
            {label} ({fmt(count)})
          </button>
        {/each}
      </div>
      {#key filter}
        <section class="list" aria-label="Kết quả từng tab">
          {#each visible as row (row.id)}
            {@const count = row.changes?.length || 0}
            {@const opened = expanded === row.id}
            {@const active = row.status === target}
            <div class="item">
              <button type="button" class="row" aria-expanded={count ? opened : undefined}
                disabled={!count} on:click={() => { expanded = opened ? null : row.id; offset = 0; }}>
                <span class="tab" title={row.name}><span aria-hidden="true">{count ? (opened ? '▾' : '▸') : ''}</span>{row.name}</span>
                <b class:active class:warn={group(row.status) === 'review'}>
                  {active ? fmt(count) + ' ô' : labels[row.status] || row.status}
                </b>
                <span class="reason">
                  {row.reason || (active ? (restoring ? 'Khôi phục cột A' : row.lastRow === 5 ? 'A5' : 'A5–A' + row.lastRow) : '')}
                  {#if row.blankCount && !restoring}
                    <span class="warn"> · {fmt(row.blankCount)} dòng trống</span>
                  {/if}
                </span>
              </button>
              {#if opened && count}
                {#if count > sampleSize}
                  <div class="pages">
                    <button type="button" disabled={!offset} on:click={() => offset -= sampleSize}>‹ Trước</button>
                    <span role="status">Ô {fmt(offset + 1)}–{fmt(Math.min(offset + sampleSize, count))} / {fmt(count)}</span>
                    <button type="button" disabled={offset + sampleSize >= count} on:click={() => offset += sampleSize}>Sau ›</button>
                  </div>
                {/if}
                <div class="samples">
                  {#each row.changes.slice(offset, offset + sampleSize) as change (change.r)}
                    <span><b>A{change.r}</b> {display(change.before)} → <strong>{display(change.value)}</strong></span>
                  {/each}
                </div>
              {/if}
            </div>
          {:else}
            <p class="empty">{restoring ? 'Không có ô STT để khôi phục.' : 'Không tìm thấy tab phù hợp.'}</p>
          {/each}
        </section>
      {/key}
    {/if}
  {/if}

  <footer>
    <p>{!restoring && !completed ? 'Ứng dụng sao lưu STT trên máy trước khi sửa. ' : ''}{liveSync ? 'Thay đổi được ghi trực tiếp lên Google Sheets.' : 'Excel cục bộ · Ctrl+Z để hoàn tác, Ctrl+S để lưu tệp.'}</p>
    <div class="buttons">
      {#if busy}
        <button type="button" class="stop" disabled={stopping} on:click={() => { stopping = true; }}>
          {stopping ? 'Đang dừng…' : 'Dừng'}
        </button>
      {:else}
        <button type="button" on:click={() => run('scan')}>{restoring ? 'Quay lại đánh STT' : 'Quét lại'}</button>
        <button type="button" on:click={() => run('restore')}>{restoring ? 'Đọc lại bản sao lưu' : 'Khôi phục STT…'}</button>
        <span class="spacer"></span>
        <button type="button" on:click={close}>Đóng</button>
        {#if !completed && cellCount}
          <button type="button" class="primary" on:click={() => run('apply')}>
            {action}{restoring ? ' ' : ' · '}{affected}
          </button>
        {/if}
      {/if}
    </div>
  </footer>
</dialog>

<style>
  .samples { display: flex; gap: 6px; align-items: center; flex-wrap: wrap; padding: 0 16px 8px 32px; font-size: var(--fs); }
  label { margin-top: 7px; flex-wrap: wrap; cursor: pointer; }
  .samples span { background: var(--ui-accent-soft); border-radius: 4px; padding: 4px 7px; overflow-wrap: anywhere; white-space: pre-wrap; }
  .samples b { color: var(--ui-accent); margin-right: 4px; }
  .samples strong { color: var(--ui-success); }
</style>

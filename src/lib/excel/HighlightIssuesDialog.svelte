<script>
  import { onMount } from 'svelte';
  import { MAX_WRITE } from '../catalog-batch.js';
  import './catalog-batch.css';

  export let fileName = '';
  export let liveSync = false;
  export let activeSheetName = '';
  export let onscan;
  export let onapply;
  export let onjump;
  export let onclose;

  const rules = {
    A: ['STT', 'Bắt đầu từ 1, mỗi hồ sơ tiếp theo tăng 1.'],
    B: ['Số, ký hiệu', 'Bắt buộc. Nhập số hoặc số/ký hiệu. Có thể nhảy số, không được lùi hay trùng dù khác ký hiệu.'],
    C: ['Ngày tháng', 'Bắt buộc. Ngày phải có thật và đúng định dạng dd/mm/yyyy.']
  };
  const blocked = {red: 'Đã có nền đỏ', locked: 'Bị khóa', merged: 'Ô gộp', missing: 'Ngoài bảng'};
  const labels = {
    correct: 'Không có lỗi', empty: 'Không có dữ liệu', skipped: 'Bỏ qua', review: 'Không cần tô thêm',
    changed: 'Dữ liệu đã đổi', unknown: 'Chưa xác minh', error: 'Lỗi', cancelled: 'Chưa thực hiện',
    unselected: 'Không chọn'
  };
  const fmt = new Intl.NumberFormat('vi-VN').format;
  const pageSize = 12;
  let dialog, report = null, completed = false;
  let scope = 'all', columns = Object.keys(rules);
  let phase = '', stopping = false, progress = {}, message = '', error = '';
  let filter = 'all', expanded = null, offset = 0;
  let selection = new Map(), onlyBlank = false;

  function group(status) {
    if (['ready', 'applied', 'review', 'unselected'].includes(status)) return 'issues';
    if (status === 'correct') return 'correct';
    if (['empty', 'skipped'].includes(status)) return 'skipped';
    return 'review';
  }

  function totals(rows) {
    const counts = {A: 0, B: 0, C: 0};
    let count = 0, blanks = 0;
    for (const row of rows) {
      for (const issue of row.issues || []) {
        counts[issue.kind]++;
        count++;
        if (row.status === 'ready' && !issue.blocked && issue.blank) blanks++;
      }
    }
    return {count, counts, blanks};
  }

  function selectAll(checked) {
    const next = new Map();
    if (checked) {
      for (const row of targets) {
        const addresses = new Set();
        for (const issue of row.changes) {
          if (!onlyBlank || issue.blank) addresses.add(issue.address);
        }
        if (addresses.size) next.set(row.id, addresses);
      }
    }
    selection = next;
  }

  function toggleBlank(checked) {
    onlyBlank = checked;
    // Leaving this mode keeps the checked blanks, without adding any other cells.
    if (checked) selectAll(true);
  }

  function toggleIssue(id, address, checked) {
    const addresses = selection.get(id) || new Set();
    if (checked) addresses.add(address);
    else addresses.delete(address);
    if (addresses.size) selection.set(id, addresses);
    else selection.delete(id);
    selection = selection;
  }

  function describe(count, tabs) {
    return fmt(count) + ' ô trên ' + fmt(tabs) + ' tab';
  }

  $: busy = !!phase;
  $: canScan = columns.length > 0;
  $: rows = report?.rows || [];
  $: target = completed ? 'applied' : 'ready';
  $: targets = rows.filter(row => row.status === target);
  $: cellCount = targets.reduce((sum, row) => sum + (row.changes?.length || 0), 0);
  $: affected = describe(cellCount, targets.length);
  $: detected = totals(rows);
  $: eligible = onlyBlank ? detected.blanks : cellCount;
  $: sizes = Array.from(selection.values(), addresses => addresses.size);
  $: selectedCount = sizes.reduce((total, size) => total + size, 0);
  $: overLimit = liveSync && sizes.some(size => size > MAX_WRITE);
  $: canApply = !completed && selectedCount > 0 && !overLimit && !report?.cancelled;
  $: breakdown = columns.map(k => 'Cột ' + k + ' (' + fmt(detected.counts[k]) + ')').join(' · ');
  $: filters = [
    ['all', 'Tất cả', rows.length],
    ['issues', 'Có lỗi', rows.filter(row => group(row.status) === 'issues').length],
    ['correct', labels.correct, rows.filter(row => row.status === 'correct').length],
    ['skipped', labels.skipped, rows.filter(row => group(row.status) === 'skipped').length],
    ['review', 'Cần kiểm tra', rows.filter(row => group(row.status) === 'review').length]
  ];
  $: visible = filter === 'all' ? rows : rows.filter(row => group(row.status) === filter);

  onMount(() => dialog.showModal());

  function jump(row, issue) {
    onjump({
      sheetId: row.id, sheetName: row.name, r: issue.r, c: issue.c,
      address: issue.address, message: issue.reason
    });
  }

  function invalidate() {
    report = null;
    selection = new Map();
    onlyBlank = false;
    completed = false;
    message = error = '';
  }

  async function run(operation) {
    if (phase || !canScan || (operation === 'apply' && !canApply)) return;
    phase = operation;
    stopping = false;
    progress = {};
    expanded = null;
    message = error = '';
    const options = {
      onProgress: value => { progress = value; },
      isCancelled: () => stopping
    };
    try {
      if (operation === 'apply') {
        report = await onapply(report, {...options, selection, onlyBlank});
        completed = true;
        message = report.message || (stopping || report.cancelled ? 'Đã dừng. Kiểm tra kết quả từng tab bên dưới.' : '');
      } else {
        invalidate();
        const next = await onscan({scope, columns: [...columns], ...options});
        if (stopping || next.cancelled) {
          message = 'Đã dừng quét. Chưa tô ô nào.';
          return;
        }
        report = next;
        message = next.message || '';
      }
      filter = completed && report.rows.some(row => group(row.status) === 'review')
        ? 'review'
        : report.rows.some(row => group(row.status) === 'issues') ? 'issues' : 'all';
    } catch (err) {
      invalidate();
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

<dialog class="catalog-batch" bind:this={dialog} aria-label="Kiểm tra lỗi hồ sơ" on:cancel|preventDefault={close}>
  <header>
    <h2>Kiểm tra lỗi hồ sơ</h2>
    <span class="source" class:live={liveSync}>{liveSync ? 'Google Sheets' : 'Excel cục bộ'}</span>
    <span class="file" title={fileName}>{fileName}</span>
    <button type="button" class="close" aria-label="Đóng hộp thoại" disabled={busy} on:click={close}>×</button>
  </header>

  <section class="rules" aria-label="Phạm vi và quy tắc">
    <label>
      Phạm vi
      <select bind:value={scope} disabled={busy} on:change={invalidate}>
        <option value="all">Tất cả tab hiển thị có tên bắt đầu bằng số</option>
        <option value="current" disabled={!/^\d/.test(activeSheetName)}>Tab hiện tại · {activeSheetName}</option>
      </select>
      <span>Kiểm tra từng tab từ dòng 5.</span>
    </label>
    {#each Object.entries(rules) as [key, [title, hint]] (key)}
      <label>
        <input type="checkbox" value={key} bind:group={columns} disabled={busy} on:change={invalidate} />
        <b>{key} · {title}</b>
        <span>{hint}</span>
      </label>
    {/each}
  </section>

  {#if busy}
    <div class="progress" role="status">
      <strong>{stopping ? 'Đang dừng…' : phase === 'apply' ? 'Đang tô nền đỏ…' : 'Đang quét lỗi…'}</strong>
      {#if progress.total > 0}
        <progress value={progress.current || 0} max={progress.total}></progress>
        <span>{fmt(progress.current || 0)}/{fmt(progress.total)} tab {progress.name ? ' · ' + progress.name : ''}</span>
      {:else}
        <progress></progress>
      {/if}
      {#if phase === 'apply' && stopping}<span>Các ô đã tô vẫn giữ nền đỏ.</span>{/if}
    </div>
  {:else}
    {#if error}<p class="notice error" role="alert">{error}</p>{/if}
    {#if message}<p class="notice" role="status">{message}</p>{/if}
    {#if report}
      <div class="summary" role="status">
        <strong>Phát hiện {fmt(detected.count)} lỗi · {completed ? 'Đã tô đỏ' : 'Có thể tô'} {affected}</strong>
        <span>{breakdown}</span>
      </div>
      <div class="filters" role="group" aria-label="Lọc kết quả theo tab">
        {#each filters as [id, label, count] (id)}
          <button type="button" aria-pressed={filter === id} class:warn={id === 'review' && count > 0}
            disabled={!count} on:click={() => { filter = id; expanded = null; }}>
            {label} ({fmt(count)})
          </button>
        {/each}
      </div>
      {#if !completed && cellCount}
        <div class="selection" role="group" aria-label="Chọn lỗi cần tô đỏ">
          <label title="Áp dụng cho tất cả các tab và các trang trong kết quả quét">
            <input type="checkbox" checked={eligible > 0 && selectedCount === eligible}
              indeterminate={selectedCount > 0 && selectedCount < eligible}
              disabled={!eligible} on:change={e => selectAll(e.currentTarget.checked)} />
            Chọn tất cả ({fmt(eligible)})
          </label>
          <label title="Chọn các ô trống có thể tô và bỏ chọn các ô có nội dung">
            <input type="checkbox" checked={onlyBlank} on:change={e => toggleBlank(e.currentTarget.checked)} />
            Chỉ tô ô trống ({fmt(detected.blanks)})
          </label>
          <strong aria-live="polite">{onlyBlank && !eligible ? 'Không có ô trống cần tô' : 'Đã chọn ' + describe(selectedCount, selection.size)}</strong>
        </div>
      {/if}
      {#key filter}
        <section class="list" aria-label="Kết quả từng tab">
          {#each visible as row (row.id)}
            {@const count = row.issues?.length || 0}
            {@const toFill = row.changes?.length || 0}
            {@const opened = expanded === row.id}
            {@const active = row.status === target}
            {@const chosen = selection.get(row.id)}
            <div class="item">
              <button type="button" class="row" aria-expanded={count ? opened : undefined}
                disabled={!count} on:click={() => { expanded = opened ? null : row.id; offset = 0; }}>
                <span class="tab" title={row.name}><span aria-hidden="true">{count ? (opened ? '▾' : '▸') : ''}</span>{row.name}</span>
                <b class:active class:warn={group(row.status) === 'review'}>
                  {count ? fmt(count) + ' lỗi' : labels[row.status] || row.status}
                </b>
                <span class="reason">
                  {#if active}
                    {completed ? 'Đã tô ' + fmt(toFill) : 'Đã chọn ' + fmt(chosen?.size || 0) + '/' + fmt(toFill)} ô{row.reason ? ' · ' : ''}
                  {:else if count}
                    {labels[row.status]}{row.reason ? ' · ' : ''}
                  {/if}
                  {row.reason || ''}
                </span>
              </button>
              {#if opened && count}
                {#if count > pageSize}
                  <div class="pages">
                    <button type="button" disabled={!offset} on:click={() => offset -= pageSize}>‹ Trước</button>
                    <span role="status">Lỗi {fmt(offset + 1)}–{fmt(Math.min(offset + pageSize, count))} / {fmt(count)}</span>
                    <button type="button" disabled={offset + pageSize >= count} on:click={() => offset += pageSize}>Sau ›</button>
                  </div>
                {/if}
                <div class="details">
                  <div class="head"><span>Ô</span><span>Giá trị khi quét</span><span>Lý do</span><span>Màu nền</span></div>
                  {#each row.issues.slice(offset, offset + pageSize) as issue}
                    {@const value = String(issue.sample ?? '')}
                    {@const checked = !!chosen?.has(issue.address)}
                    <div class="issue" class:checked>
                      <input type="checkbox" aria-label={'Chọn ' + issue.address} {checked}
                        disabled={completed || !active || !!issue.blocked || (onlyBlank && !issue.blank)}
                        on:change={e => toggleIssue(row.id, issue.address, e.currentTarget.checked)} />
                      <button type="button" title={'Đi tới ' + row.name + ' · ' + issue.address} on:click={() => jump(row, issue)}>
                        <b>{issue.address}</b>
                        <span class="sample" title={value}>{value.trim() ? value : '(trống)'}</span>
                        <span>{issue.reason}</span>
                        <span class:warn={issue.blocked && issue.blocked !== 'red'}>
                          {blocked[issue.blocked] || (!checked ? 'Giữ nguyên' : active ? completed ? 'Đã tô đỏ' : 'Sẽ tô đỏ' : labels[row.status])}
                        </span>
                      </button>
                    </div>
                  {/each}
                </div>
              {/if}
            </div>
          {:else}
            <p class="empty">Không tìm thấy tab phù hợp.</p>
          {/each}
        </section>
      {/key}
    {:else if !message && !error}
      <p class="notice" role="status">{canScan ? 'Chọn cột rồi bấm Quét lỗi. Khi quét, ứng dụng chỉ đọc dữ liệu.' : 'Chọn ít nhất một cột để quét lỗi.'}</p>
    {/if}
  {/if}

  <footer>
    {#if detected.count && !busy}<p>Bấm tên tab để xem lỗi. Bấm vào một lỗi để đóng hộp thoại và đi tới ô đó.</p>{/if}
    {#if !completed && cellCount}
      <p>Chọn tất cả áp dụng cho mọi tab và mọi trang đã quét. Chỉ các ô đã chọn mới đổi màu nền.</p>
      {#if overLimit}<p class="warn">Mỗi tab Google Sheets chỉ được chọn tối đa {fmt(MAX_WRITE)} ô một lượt.</p>{/if}
    {/if}
    {#if cellCount}<p>{liveSync ? 'Màu nền được ghi trực tiếp lên Google Sheets.' : 'Ctrl+Z để hoàn tác, Ctrl+S để lưu tệp Excel.'}</p>{/if}
    <div class="buttons">
      {#if busy}
        <button type="button" class="stop" disabled={stopping} on:click={() => stopping = true}>
          {stopping ? 'Đang dừng…' : 'Dừng'}
        </button>
      {:else}
        <button type="button" class:primary={!cellCount || completed} disabled={!canScan} on:click={() => run('scan')}>Quét lỗi</button>
        <span class="spacer"></span>
        <button type="button" on:click={close}>Đóng</button>
        {#if !completed && cellCount}
          <button type="button" class="apply" disabled={!canApply} on:click={() => run('apply')}>Bôi đỏ {describe(selectedCount, selection.size)}</button>
        {/if}
      {/if}
    </div>
  </footer>
</dialog>

<style>
  select { width: min(308px, 64vw); text-overflow: ellipsis; }
  .rules label:first-child { flex-wrap: wrap; }
  .rules label + label { cursor: pointer; margin-top: 5px; }
  label b { min-width: 111px; }
  .selection {
    display: flex; align-items: center; flex-wrap: wrap; gap: 6px 20px;
    padding: 8px 16px; background: #eef5fa; color: #1e5272; border-top: 1px solid #dae5ed;
  }
  .selection label, .issue input:enabled { cursor: pointer; }
  .selection strong { margin-left: auto; }
  .details { padding: 0 16px 8px 32px; font-size: 12px; }
  .issue { display: grid; grid-template-columns: 26px minmax(0, 1fr); align-items: center; }
  .issue input { justify-self: center; }
  .details .head { margin-left: 26px; width: calc(100% - 26px); }
  .details .head, .details button {
    display: grid;
    grid-template-columns: 60px minmax(70px, 22%) 1fr 96px;
    gap: 8px;
    align-items: center;
    padding: 5px 6px;
    width: 100%;
    text-align: left;
    white-space: normal;
    overflow-wrap: anywhere;
    border: 0;
  }
  .head { color: #52697b; font-weight: 600; }
  .issue:nth-child(even) { background: #f4f8fb; }
  .issue.checked { background: #e4f1fb; }
  .details button { background: transparent; }
  .details button:hover { background: #e1f1fa; }
  .sample { overflow: hidden; text-overflow: ellipsis; white-space: pre; }
  .details b { color: #165e88; text-decoration: underline; }
  .apply { background: #b42325; border-color: #b42325; color: white; font-weight: 600; }
  .apply:hover:enabled { background: #921f21; border-color: #921f21; }
</style>

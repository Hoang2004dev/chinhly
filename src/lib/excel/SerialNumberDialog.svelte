<script>
  import { onMount } from 'svelte';
  import './catalog-batch.css';
  import SelectMenu from '../ui/SelectMenu.svelte';
  import { isCatalogTab, tabsInRange } from '../catalog-batch.js';
  import { eligibleTabs, toggleTab } from '../catalog-format.js';
  import { tabColorKey, tabColorLabel } from '../tab-color-filter.js';

  export let fileName = '';
  export let liveSync = false;
  export let activeSheetName = '';
  export let currentSheetId = '';
  export let sheets = [];
  export let onscan;
  export let onreplan = null;
  export let onrestorePreview;
  export let onapply;
  export let onclose;

  const STORE = 'doi-chieu.serials.v1';
  const labels = {
    correct: 'Đã đúng', empty: 'Không có dữ liệu', skipped: 'Bỏ qua',
    unavailable: 'Không thể sửa', changed: 'Dữ liệu đã đổi', unknown: 'Chưa xác minh',
    error: 'Lỗi', cancelled: 'Chưa thực hiện'
  };
  const fmt = new Intl.NumberFormat('vi-VN').format;
  const fmtSec = new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 1 }).format;
  const dateTime = new Intl.DateTimeFormat('vi-VN', { dateStyle: 'short', timeStyle: 'medium' });
  const sampleSize = 12;

  let dialog, report = null, restoring = false, completed = false, skipBlanks = false;
  let phase = '', stopping = false, progress = {}, message = '', error = '';
  let filter = 'all', expanded = null, offset = 0, backupTime = '', elapsedMs = 0;

  let scope = 'current';
  let fromId = '', toId = '', selectedColors = null;
  let chosen = new Set(), anchor = '', query = '', color = 'all';

  try {
    const saved = JSON.parse(localStorage.getItem(STORE) || '{}');
    if (saved.scope === 'all' || saved.scope === 'current') scope = saved.scope;
    else scope = liveSync ? 'current' : 'all';
  } catch {
    scope = liveSync ? 'current' : 'all';
  }

  function remember() {
    try {
      if (scope === 'current' || scope === 'all') {
        localStorage.setItem(STORE, JSON.stringify({ scope }));
      }
    } catch { /* bỏ qua nếu không lưu được */ }
  }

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
  $: numbered = sheets.filter(isCatalogTab);
  $: currentOk = /^\d/.test(activeSheetName);
  $: tabOptions = numbered.map(t => ({ value: t.id, label: t.name, dot: t.color }));
  $: if (numbered.length) {
    if (!numbered.some(t => t.id === fromId)) fromId = numbered[0].id;
    if (!numbered.some(t => t.id === toId)) toId = numbered[numbered.length - 1].id;
  }
  $: colorTabs = scope === 'range' ? tabsInRange(numbered, fromId, toId) : numbered;
  $: colorCounts = colorTabs.reduce((map, t) => {
    const key = tabColorKey(t.color);
    return map.set(key, (map.get(key) || 0) + 1);
  }, new Map());
  $: colorChoices = [...colorCounts.keys()].sort();
  $: tabColors = selectedColors === null ? null : colorChoices.filter(key => selectedColors.includes(key));
  $: allColors = tabColors === null || tabColors.length === colorChoices.length;
  $: matchingCount = allColors ? colorTabs.length : tabColors.reduce((sum, key) => sum + (colorCounts.get(key) || 0), 0);
  $: hasBlack = colorChoices.includes('#000000') && colorChoices.length > 1;
  $: nonBlackChoices = colorChoices.filter(k => k !== '#000000');
  $: colorOptions = [
    { value: 'all', label: 'Mọi màu' },
    ...[...colorCounts].map(([key, n]) => ({ value: key, label: `${tabColorLabel(key)} (${n})`, dot: key || '#FFFFFF' }))
  ];
  $: visibleTabs = eligibleTabs(numbered, { query }).filter(t => color === 'all' || tabColorKey(t.color) === color);
  $: allVisibleChosen = visibleTabs.length > 0 && visibleTabs.every(t => chosen.has(t.id));
  $: picked = numbered.filter(t => chosen.has(t.id));
  $: scopes = [
    ['current', 'Tab đang mở', activeSheetName || 'Chưa mở tab'],
    ['all', 'Tất cả tab', fmt(numbered.length) + ' tab bắt đầu bằng số'],
    ['range', 'Từ tab… đến tab…', 'Theo thứ tự bảng tính'],
    ['tabs', 'Chọn từng tab', picked.length ? 'Đã chọn ' + fmt(picked.length) : 'Tìm tên hoặc màu tab']
  ];
  $: targetCount = scope === 'current' ? Number(currentOk) : scope === 'tabs' ? picked.length : matchingCount;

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
  $: scopeSummary = report?.restore
    ? 'Bản sao lưu STT gần nhất'
    : scope === 'current'
      ? 'Tab đang mở (' + activeSheetName + ')'
      : scope === 'range'
        ? `Từ ${report?.fromName || ''} đến ${report?.toName || ''}${allColors ? '' : ' · lọc màu'}`
        : scope === 'tabs'
          ? `Đã chọn ${fmt(picked.length)} tab`
          : allColors ? 'Tất cả tab' : `Tất cả tab · ${fmt(tabColors?.length || 0)}/${fmt(colorChoices.length)} màu`;

  function scopePayload() {
    if (scope === 'tabs') return { scope, tabIds: picked.map(t => t.id) };
    if (scope === 'range') return { scope, fromId, toId, tabColors: allColors ? null : tabColors };
    if (scope === 'all') return { scope, tabColors: allColors ? null : tabColors };
    return { scope: 'current' };
  }

  function changeScope(next) {
    if (scope === next) return;
    scope = next;
    error = '';
    message = '';
  }

  function toggleColor(key, checked) {
    const next = new Set(selectedColors ?? colorChoices);
    if (checked) next.add(key);
    else next.delete(key);
    selectedColors = [...next];
  }

  function toggleSheet(e, tab) {
    chosen = toggleTab(chosen, visibleTabs, tab.id, e.currentTarget.checked, { shift: e.shiftKey, anchor });
    anchor = tab.id;
  }

  function toggleVisible() {
    const next = new Set(chosen);
    for (const t of visibleTabs) if (allVisibleChosen) next.delete(t.id); else next.add(t.id);
    chosen = next;
  }

  function backToScope() {
    if (busy) return;
    report = null;
    restoring = false;
    completed = false;
    expanded = null;
    message = '';
    error = '';
    elapsedMs = 0;
  }

  onMount(() => {
    dialog.showModal();
    if (!currentOk && scope === 'current') scope = 'all';
    // Tệp Excel cục bộ rất nhanh nên quét luôn; Google Sheets cho chọn phạm vi trước để tránh tải thừa.
    if (!liveSync) run('scan');
  });

  async function toggleSkipBlanks(checked) {
    skipBlanks = checked;
    if (!report || restoring || completed) return;
    if (onreplan) {
      error = '';
      message = '';
      expanded = null;
      const started = performance.now();
      try {
        report = await onreplan({ skipBlanks });
        elapsedMs = Math.max(0, performance.now() - started);
        filter = report.rows.some(row => row.status === 'ready') ? 'ready' : 'all';
        return;
      } catch {
        // Nếu không còn bản chụp trong bộ nhớ thì quét lại bình thường.
      }
    }
    run('scan');
  }

  async function run(operation) {
    if (phase || (operation === 'apply' && (completed || report?.cancelled || !cellCount))) return;
    if (operation === 'scan' && !targetCount) {
      error = scope === 'current' && !currentOk
        ? 'Tab đang mở không bắt đầu bằng chữ số. Hãy chọn phạm vi khác.'
        : 'Không có tab nào khớp phạm vi và màu đang chọn.';
      return;
    }
    phase = operation;
    stopping = false;
    progress = {};
    message = error = '';
    expanded = null;
    const started = performance.now();
    const options = {
      onProgress: value => { progress = value; },
      isCancelled: () => stopping
    };
    try {
      if (operation === 'apply') {
        // Submit the entire reviewed plan, never just the visible filter.
        report = await onapply(report, options);
        completed = true;
        elapsedMs = Math.max(0, performance.now() - started);
        message = report.message || (stopping || report.cancelled ? 'Đã dừng. Kiểm tra kết quả từng tab bên dưới.' : '');
      } else {
        restoring = operation === 'restore';
        backupTime = '';
        report = null;
        completed = false;
        if (!restoring) remember();
        const next = restoring
          ? await onrestorePreview(options)
          : await onscan({ ...scopePayload(), ...options, skipBlanks });
        if (stopping || next.cancelled) {
          message = 'Đã dừng xem trước. Chưa thay đổi ô nào.';
          return;
        }
        report = next;
        elapsedMs = Math.max(0, performance.now() - started);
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
  class="catalog-batch serial-dialog"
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
      <div class="rules-head">
        <p>Đánh số từ <b>1 ở A5</b> đến dòng cuối có dữ liệu ở <b>B–H</b> (các tab hiển thị bắt đầu bằng chữ số). Giữ nguyên thứ tự dòng và các cột khác.</p>
        {#if report && !busy}
          <button type="button" class="scope-change" on:click={backToScope}>Đổi phạm vi</button>
        {/if}
      </div>
      <label>
        <input type="checkbox" checked={skipBlanks} disabled={busy}
          on:change={e => toggleSkipBlanks(e.currentTarget.checked)} />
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

    {#if !report}
      <section class="scope-panel" aria-label="Chọn phạm vi kiểm tra STT">
        <div class="scopes" role="group" aria-label="Phạm vi quét">
          {#each scopes as [id, label, hint]}
            <button type="button" class:on={scope === id} aria-pressed={scope === id}
              disabled={busy || (id === 'range' && !numbered.length)} on:click={() => changeScope(id)}>
              <b>{label}</b>
              <small title={hint}>{hint}</small>
            </button>
          {/each}
        </div>

        {#if scope === 'current' && !currentOk}
          <p class="scope-warn">Tab đang mở (“{activeSheetName}”) không bắt đầu bằng chữ số. Hãy chọn phạm vi khác.</p>
        {/if}

        {#if scope === 'range'}
          <div class="tab-range">
            <label>Từ tab
              <SelectMenu bind:value={fromId} options={tabOptions} ariaLabel="Từ tab" width="100%" disabled={busy} />
            </label>
            <label>Đến tab
              <SelectMenu bind:value={toId} options={tabOptions} ariaLabel="Đến tab" width="100%" disabled={busy} />
            </label>
            <b class="range-count" role="status">
              {#if !colorTabs.length}Chọn lại hai tab.
              {:else if allColors}{fmt(matchingCount)} tab
              {:else}{fmt(matchingCount)}/{fmt(colorTabs.length)} tab khớp màu{/if}
            </b>
          </div>
        {/if}

        {#if (scope === 'all' || scope === 'range') && colorChoices.length > 1}
          <details class="colors" open={!allColors}>
            <summary>Lọc theo màu tab · {allColors ? 'Tất cả màu' : fmt(tabColors.length) + '/' + fmt(colorChoices.length) + ' màu'}</summary>
            <div class="color-bar">
              <button type="button" disabled={busy || allColors} on:click={() => { selectedColors = null; }}>Tất cả màu</button>
              {#if hasBlack}
                <button type="button" disabled={busy} on:click={() => { selectedColors = [...nonBlackChoices]; }}>Chỉ tab chưa tô đen</button>
              {/if}
              <button type="button" disabled={busy || !matchingCount} on:click={() => { selectedColors = []; }}>Bỏ chọn</button>
            </div>
            <div class="color-list" role="group" aria-label="Màu tab cần kiểm tra">
              {#each colorChoices as key (key)}
                <div class="color-choice">
                  <label>
                    <input type="checkbox" checked={tabColors === null || tabColors.includes(key)}
                      disabled={busy} on:change={e => toggleColor(key, e.currentTarget.checked)} />
                    <i class="dot" style:background={key || '#FFFFFF'}></i>
                    <span>{tabColorLabel(key)} <small>({fmt(colorCounts.get(key))})</small></span>
                  </label>
                  <button type="button" disabled={busy || (tabColors?.length === 1 && tabColors[0] === key)}
                    on:click={() => { selectedColors = [key]; }}>Chỉ màu này</button>
                </div>
              {/each}
            </div>
          </details>
        {/if}

        {#if scope === 'tabs'}
          <div class="pick-bar">
            <input type="search" bind:value={query} placeholder="Tìm tên tab…" aria-label="Tìm tên tab" />
            <SelectMenu bind:value={color} options={colorOptions} ariaLabel="Lọc theo màu tab" width="185px" />
            <button type="button" on:click={toggleVisible} disabled={!visibleTabs.length || busy}>
              {allVisibleChosen ? 'Bỏ chọn' : 'Chọn'} tất cả ({fmt(visibleTabs.length)})
            </button>
          </div>
          <div class="pick-list" role="group" aria-label="Danh sách tab">
            {#each visibleTabs as t (t.id)}
              <label class="pick-tab" class:sel={chosen.has(t.id)}>
                <input type="checkbox" checked={chosen.has(t.id)} disabled={busy} on:click={e => toggleSheet(e, t)} />
                <i class="dot" style:background={t.color || 'transparent'}></i>
                <span class="pick-name" title={t.name}>{t.name}</span>
                {#if t.id === currentSheetId}<small>đang mở</small>{/if}
              </label>
            {:else}
              <div class="pick-none">Không có tab nào khớp.</div>
            {/each}
          </div>
          <p class="pick-tip">Giữ Shift khi bấm để chọn liên tiếp nhiều tab.</p>
        {/if}
      </section>
    {:else}
      <div class="summary" role="status">
        <strong>
          {completed ? (restoring ? 'Đã khôi phục' : 'Đã đánh lại STT') : 'Xem trước'} · {affected}
          {#if elapsedMs > 0}
            <small class="elapsed">· {elapsedMs < 100 ? 'tức thì' : fmtSec(elapsedMs / 1000) + ' giây'}</small>
          {/if}
        </strong>
        <span>{scopeSummary}{!completed && cellCount ? ' · Áp dụng cho tất cả tab cần sửa' : ''}</span>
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
      {:else if !report}
        <button type="button" on:click={() => run('restore')}>Khôi phục STT…</button>
        <span class="spacer"></span>
        <button type="button" on:click={close}>Đóng</button>
        <button type="button" class="primary" disabled={!targetCount} on:click={() => run('scan')}>
          Kiểm tra ({fmt(targetCount)} tab)
        </button>
      {:else}
        <button type="button" on:click={() => (restoring && liveSync ? backToScope() : run('scan'))}>{restoring ? 'Quay lại đánh STT' : 'Quét lại'}</button>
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
  .rules-head { display: flex; align-items: flex-start; justify-content: space-between; gap: 10px; }
  .scope-change { flex: none; padding: 3px 10px; font-size: var(--fs); }
  .rules label { margin-top: 7px; flex-wrap: wrap; cursor: pointer; }

  .scope-panel { display: flex; flex-direction: column; gap: 10px; padding: 12px 16px; overflow: auto; min-height: 0; }
  .scopes { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 8px; }
  .scopes button {
    display: flex; flex-direction: column; align-items: flex-start; gap: 2px;
    padding: 8px 10px; border-radius: 7px; text-align: left; min-height: 52px;
    background: var(--ui-surface); border: 1px solid var(--ui-border-strong);
  }
  .scopes button.on { background: var(--ui-accent-soft); border-color: var(--ui-accent-line); color: var(--ui-accent-hover); }
  .scopes button b { font-size: var(--fs); font-weight: 600; }
  .scopes button small { font-size: var(--fs-small); color: var(--ui-muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 100%; }
  .scope-warn { padding: 8px 11px; border-radius: 6px; background: var(--ui-warm-soft); color: var(--ui-warm); font-size: var(--fs); }

  .tab-range { display: grid; grid-template-columns: 1fr 1fr auto; gap: 10px; align-items: end; }
  .tab-range label { display: flex; flex-direction: column; align-items: stretch; gap: 4px; font-size: var(--fs); font-weight: 600; }
  .range-count { font-size: var(--fs); color: var(--ui-accent); padding-bottom: 6px; white-space: nowrap; }

  .colors { border: 1px solid var(--ui-border); border-radius: 7px; padding: 8px 10px; background: var(--ui-surface); }
  .colors summary { cursor: pointer; font-weight: 600; color: var(--ui-accent); user-select: none; }
  .color-bar { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; }
  .color-bar button { padding: 2px 9px; font-size: var(--fs-small); min-height: 26px; }
  .color-list { display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr)); gap: 6px; margin-top: 8px; }
  .color-choice { display: flex; align-items: center; justify-content: space-between; gap: 6px; padding: 4px 7px; border-radius: 5px; background: var(--ui-ribbon); }
  .color-choice label { display: flex; align-items: center; gap: 6px; margin: 0; cursor: pointer; font-size: var(--fs); min-width: 0; }
  .color-choice label span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .color-choice small { color: var(--ui-muted); font-size: var(--fs-small); }
  .color-choice button { flex: none; padding: 2px 7px; font-size: var(--fs-small); min-height: 24px; }

  .pick-bar { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
  .pick-bar input[type="search"] { flex: 1; min-width: 150px; padding: 5px 9px; border-radius: 6px; border: 1px solid var(--ui-border-strong); background: var(--ui-surface); }
  .pick-list {
    display: grid; grid-template-columns: repeat(auto-fill, minmax(155px, 1fr)); align-content: start;
    gap: 2px; padding: 5px; max-height: 210px; overflow: auto;
    border: 1px solid var(--ui-border-strong); border-radius: 7px; background: var(--ui-surface);
  }
  .pick-tab { display: flex; align-items: center; gap: 6px; min-width: 0; padding: 4px 6px; border-radius: 5px; cursor: pointer; user-select: none; margin: 0; }
  .pick-tab:hover { background: var(--ui-hover); }
  .pick-tab.sel { background: var(--ui-accent-soft); }
  .pick-name { font-weight: 600; font-size: var(--fs); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .pick-tab small { color: var(--ui-muted); font-size: var(--fs-small); margin-left: auto; flex: none; }
  .pick-none { grid-column: 1 / -1; padding: 20px; text-align: center; color: var(--ui-muted); }
  .pick-tip { font-size: var(--fs-small); color: var(--ui-muted); }

  .dot { width: 9px; height: 9px; flex: none; border-radius: 50%; box-shadow: inset 0 0 0 1px #0f172a33; }
  .elapsed { font-weight: 500; color: var(--ui-muted); font-size: var(--fs); margin-left: 4px; }

  .samples { display: flex; gap: 6px; align-items: center; flex-wrap: wrap; padding: 0 16px 8px 32px; font-size: var(--fs); }
  .samples span { background: var(--ui-accent-soft); border-radius: 4px; padding: 4px 7px; overflow-wrap: anywhere; white-space: pre-wrap; }
  .samples b { color: var(--ui-accent); margin-right: 4px; }
  .samples strong { color: var(--ui-success); }

  @media (max-width: 640px) {
    .scopes { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    .tab-range { grid-template-columns: 1fr; }
  }
</style>

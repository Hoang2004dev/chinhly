<script>
  import { tick } from 'svelte';
  import { MAX_WRITE } from '../catalog-batch.js';
  import { tabColorKey, tabColorLabel } from '../tab-color-filter.js';
  import './catalog-batch.css';
  import SelectMenu from '../ui/SelectMenu.svelte';

  const MODES = [
    { value: 'check', label: 'Kiểm tra lỗi và tô đỏ' },
    { value: 'clear', label: 'Bỏ màu nền toàn tab' },
  ];

  export let fileName = '';
  export let liveSync = false;
  export let activeSheetName = '';
  export let sheets = [];
  export let onscan;
  export let onapply;
  export let onclear;
  export let onreport;
  export let onopenreport;
  export let onjump;
  export let docked = false;
  export let onexpand;
  export let onclose;

  const rules = {
    A: ['STT', 'Bắt đầu từ 1, mỗi hồ sơ tiếp theo tăng 1.'],
    B: ['Số, ký hiệu', 'Bắt buộc. Phân biệt số có hậu tố chữ, ví dụ 441 và 441a.'],
    C: ['Ngày tháng', 'Ngày có thật theo thứ tự ngày/tháng/năm; chấp nhận 2/12/2022.'],
    F: ['Tờ số / Trang số', 'Ghi một tờ (3) hoặc một khoảng (4-6), không nhảy hay trùng tờ. Nếu ô F trống, kiểm tra cả ô F của hồ sơ trước.']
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
  let scope = 'all', columns = Object.keys(rules), mode = 'check';
  let selectedColors = null;
  let colorsExpanded = false;
  let phase = '', stopping = false, progress = {}, message = '', error = '';
  let filter = 'all', expanded = null, offset = 0;
  let selection = new Map(), onlyBlank = false;
  let reviewList, followed = null, jumping = false, jumpError = '';
  let created = null;

  function group(status) {
    if (['ready', 'applied', 'review', 'unselected'].includes(status)) return 'issues';
    if (status === 'correct') return 'correct';
    if (['empty', 'skipped'].includes(status)) return 'skipped';
    return 'review';
  }

  function totals(rows) {
    const counts = Object.fromEntries(Object.keys(rules).map(key => [key, 0]));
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
  $: colorCounts = sheets.filter(tab => (mode === 'clear' && scope === 'current') ? tab.name === activeSheetName : /^\d/.test(tab.name)).reduce((map, tab) => {
    const key = tabColorKey(tab.color); map.set(key,(map.get(key) || 0) + 1); return map;
  },new Map());
  $: colorChoices = [...colorCounts.keys()].sort((a,b) => a.localeCompare(b));
  $: canScan = (mode === 'clear' ? liveSync : columns.length > 0) && (selectedColors === null || selectedColors.length > 0);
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
    ['issues', mode === 'clear' ? 'Có nền đỏ' : 'Có lỗi', rows.filter(row => group(row.status) === 'issues').length],
    ['correct', labels.correct, rows.filter(row => row.status === 'correct').length],
    ['skipped', labels.skipped, rows.filter(row => group(row.status) === 'skipped').length],
    ['review', 'Cần kiểm tra', rows.filter(row => group(row.status) === 'review').length]
  ];
  $: visible = filter === 'all' ? rows : rows.filter(row => group(row.status) === filter);

  $: issueRows = rows.filter(row => row.issues?.length);
  $: reviewRow = issueRows.find(row => row.id === expanded);
  $: if (dialog) {
    if (docked && dialog.open) dialog.close();
    else if (!docked && !dialog.open) {
      dialog.showModal();
      dialog.querySelector('[aria-current="true"]')?.scrollIntoView({block:'nearest'});
    }
  }

  async function jump(row, issue) {
    if (jumping) return;
    jumping = true;
    jumpError = '';
    try {
      const moved = await onjump({
        sheetId: row.id, sheetName: row.name, r: issue.r, c: issue.c,
        address: issue.address, message: issue.reason
      });
      if (moved === false) return;
      followed = issue;
      await tick();
      reviewList?.querySelector('[aria-current="true"]')?.scrollIntoView({block:'nearest'});
    } catch (err) {
      jumpError = err?.message || String(err);
    } finally {
      jumping = false;
    }
  }

  function reviewPage(row, start) {
    expanded = row.id;
    offset = start;
    jump(row, row.issues[start]);
  }

  function invalidate() {
    report = null;
    created = null;
    selection = new Map();
    onlyBlank = false;
    completed = false;
    followed = null;
    message = error = jumpError = '';
  }

  function toggleColor(color, checked) {
    const next = new Set(selectedColors === null ? colorChoices : selectedColors);
    if (checked) next.add(color); else next.delete(color);
    selectedColors = [...next];
    invalidate();
  }

  function setColors(colors) {
    selectedColors = colors;
    invalidate();
  }

  async function createReport() {
    if (phase || !liveSync || !report) return;
    phase = 'report';
    stopping = false;
    progress = {};
    created = null;
    error = '';
    try {
      created = await onreport();
    } catch (err) {
      // A report write does not consume the preview or its checked cells.
      error = err?.message || String(err);
    } finally {
      phase = '';
    }
  }

  async function run(operation) {
    if (phase || !canScan || (operation === 'apply' && !canApply)) return;
    phase = operation;
    stopping = false;
    progress = {};
    expanded = null;
    followed = null;
    message = error = jumpError = '';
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
        const next = await onscan({scope, columns: [...columns], mode, tabColors:selectedColors, ...options});
        if (stopping || next.cancelled) {
          message = mode === 'clear' ? 'Đã dừng quét. Chưa bỏ nền ô nào.' : 'Đã dừng quét. Chưa tô ô nào.';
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

  async function clearBackgrounds() {
    if (phase || !canScan) return;
    phase = 'apply'; stopping = false; progress = {}; message = error = '';
    try {
      const result = await onclear({scope, tabColors:selectedColors,
        onProgress:value => { progress = value; }, isCancelled:() => stopping});
      message = result.message;
    } catch (err) { error = err?.message || String(err); }
    finally { phase = ''; stopping = false; }
  }

  function close() {
    if (phase === 'report') return;
    if (phase) { stopping = true; return; }
    dialog.close();
    onclose();
  }
</script>

{#if docked && reviewRow}
  <aside class="review" aria-label="Kết quả kiểm tra lỗi hồ sơ">
    <div class="review-tools">
      <strong>Kiểm tra lỗi</strong>
      <SelectMenu value={expanded} disabled={jumping} size="sm" width="100%" ariaLabel="Tab có lỗi"
        options={issueRows.map(row => ({ value: row.id, label: `${row.name} · ${fmt(row.issues.length)} lỗi` }))}
        onchange={id => reviewPage(issueRows.find(row => row.id === id), 0)} />
      {#if reviewRow.issues.length > pageSize}
        <button type="button" aria-label="Trang lỗi trước" disabled={jumping || !offset}
          on:click={() => reviewPage(reviewRow, offset - pageSize)}>‹</button>
        <span>{fmt(offset + 1)}–{fmt(Math.min(offset + pageSize, reviewRow.issues.length))}</span>
        <button type="button" aria-label="Trang lỗi sau" disabled={jumping || offset + pageSize >= reviewRow.issues.length}
          on:click={() => reviewPage(reviewRow, offset + pageSize)}>›</button>
      {/if}
      <button type="button" disabled={jumping} on:click={onexpand}>Mở rộng</button>
      <button type="button" aria-label="Đóng kết quả kiểm tra" disabled={jumping} on:click={close}>×</button>
    </div>
    {#if jumpError}<div class="jump-error" role="alert">{jumpError}</div>{/if}
    <div class="review-list" bind:this={reviewList}>
      {#each reviewRow.issues.slice(offset, offset + pageSize) as issue}
        <button type="button" aria-current={followed === issue ? 'true' : undefined}
          title={'Đi tới ' + reviewRow.name + ' · ' + issue.address}
          on:click={() => jump(reviewRow, issue)}>
          <b>{issue.address}</b>
          <span title={issue.sample}>{issue.sample}</span>
          <span>{issue.reason}</span>
        </button>
      {/each}
    </div>
  </aside>
{/if}

<dialog class="catalog-batch" bind:this={dialog} aria-label="Kiểm tra lỗi hồ sơ" on:cancel|preventDefault={close}>
  <header>
    <h2>Kiểm tra lỗi hồ sơ</h2>
    <span class="source" class:live={liveSync}>{liveSync ? 'Google Sheets' : 'Excel cục bộ'}</span>
    <span class="file" title={fileName}>{fileName}</span>
    <button type="button" class="close" aria-label="Đóng hộp thoại" disabled={busy} on:click={close}>×</button>
  </header>

  <section class="rules" aria-label="Phạm vi và quy tắc">
    <label>Thao tác
      <SelectMenu bind:value={mode} options={MODES} disabled={busy} ariaLabel="Thao tác" width="min(308px, 64vw)" onchange={invalidate} />
      <span>{mode === 'clear' ? 'Bỏ tất cả màu nền trên toàn bộ tab được chọn, kể cả màu tô thủ công.' : 'Quét lỗi trước khi chọn ô cần tô.'}</span>
    </label>
    <label>
      Phạm vi
      <SelectMenu bind:value={scope} disabled={busy} ariaLabel="Phạm vi" width="min(308px, 64vw)" onchange={invalidate} options={[
        { value: 'all', label: 'Tất cả tab hiển thị có tên bắt đầu bằng số' },
        { value: 'current', label: `Tab hiện tại · ${activeSheetName}`, disabled: mode !== 'clear' && !/^\d/.test(activeSheetName) },
      ]} />
      <span>{mode === 'clear' ? 'Áp dụng cho toàn bộ ô trong tab.' : 'Kiểm tra từng tab từ dòng 5.'}</span>
    </label>
    <div class="tab-colors" role="group" aria-label="Màu tab cần quét">
      <div class="color-heading">
        <div>
          <b>Màu tab cần quét</b>
          <span>{selectedColors === null || selectedColors.length === colorChoices.length ? 'Tất cả màu' : 'Đã chọn ' + fmt(selectedColors.length) + '/' + fmt(colorChoices.length) + ' màu'}</span>
        </div>
        <button type="button" aria-expanded={colorsExpanded} on:click={() => colorsExpanded = !colorsExpanded}>
          {colorsExpanded ? 'Thu gọn' : 'Lọc theo màu tab'}
        </button>
      </div>
      {#if colorsExpanded}
        <div class="color-actions">
          <button type="button" disabled={busy || selectedColors === null || selectedColors.length === colorChoices.length}
            on:click={() => setColors(null)}>Chọn tất cả</button>
          <button type="button" disabled={busy || selectedColors?.length === 0}
            on:click={() => setColors([])}>Bỏ chọn</button>
        </div>
      <div class="color-list">
        {#each colorChoices as color (color)}
          <div class="color-choice" class:selected={selectedColors === null || selectedColors.includes(color)}>
            <label>
              <input type="checkbox" checked={selectedColors === null || selectedColors.includes(color)} disabled={busy}
                on:change={e => toggleColor(color, e.currentTarget.checked)} />
              <i class="color-swatch" style:background={color || '#FFFFFF'} aria-hidden="true"></i>
              <span>{tabColorLabel(color)} <small>({fmt(colorCounts.get(color))} tab)</small></span>
            </label>
            <button type="button" disabled={busy || (selectedColors?.length === 1 && selectedColors[0] === color)}
              aria-label={'Chỉ chọn ' + tabColorLabel(color)} on:click={() => setColors([color])}>Chỉ màu này</button>
          </div>
        {/each}
      </div>
      <span class="color-hint">Trắng gồm cả tab không đặt màu. Mỗi sắc màu được chọn riêng.</span>
      {/if}
    </div>
    {#if mode !== 'clear'}
    {#each Object.entries(rules) as [key, [title, hint]] (key)}
      <label>
        <input type="checkbox" value={key} bind:group={columns} disabled={busy} on:change={invalidate} />
        <b>{key} · {title}</b>
        <span>{hint}</span>
      </label>
    {/each}
    {/if}
  </section>

  {#if busy}
    <div class="progress" role="status">
      <strong>{phase === 'report' ? 'Đang tạo và kiểm tra tab Report…' : stopping ? 'Đang dừng…' : phase === 'apply' ? (mode === 'clear' ? 'Đang bỏ màu nền toàn tab…' : 'Đang tô nền đỏ…') : (mode === 'clear' ? 'Đang tìm ô nền đỏ…' : 'Đang quét lỗi…')}</strong>
      {#if progress.total > 0}
        <progress value={progress.current || 0} max={progress.total}></progress>
        <span>{fmt(progress.current || 0)}/{fmt(progress.total)} tab {progress.name ? ' · ' + progress.name : ''}</span>
      {:else}
        <progress></progress>
      {/if}
      {#if phase === 'apply' && stopping}<span>Các thay đổi đã thực hiện vẫn được giữ.</span>{/if}
    </div>
  {:else}
    {#if error}<p class="notice error" role="alert">{error}</p>{/if}
    {#if jumpError}<p class="notice error" role="alert">{jumpError}</p>{/if}
    {#if message}<p class="notice" role="status">{message}</p>{/if}
    {#if created}
      <div class="notice created" role="status">
        <span>Đã tạo tab <strong>{created.name}</strong> trên Google Sheets.</span>
        <button type="button" on:click={() => onopenreport(created.id)}>Mở tab Report</button>
      </div>
    {/if}
    {#if report}
      <div class="summary" role="status">
        <strong>{mode === 'clear' ? 'Tìm thấy ' + fmt(detected.count) + ' ô nền đỏ · ' + (completed ? 'Đã bỏ nền' : 'Có thể bỏ nền') : 'Phát hiện ' + fmt(detected.count) + ' lỗi · ' + (completed ? 'Đã tô đỏ' : 'Có thể tô')} {affected}</strong>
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
          {#if mode !== 'clear'}<label title="Chọn các ô trống có thể tô và bỏ chọn các ô có nội dung">
            <input type="checkbox" checked={onlyBlank} on:change={e => toggleBlank(e.currentTarget.checked)} />
            Chỉ tô ô trống ({fmt(detected.blanks)})
          </label>{/if}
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
                  {count ? fmt(count) + (mode === 'clear' ? ' ô đỏ' : ' lỗi') : labels[row.status] || row.status}
                </b>
                <span class="reason">
                  {#if active}
                    {completed ? (mode === 'clear' ? 'Đã bỏ nền ' : 'Đã tô ') + fmt(toFill) : 'Đã chọn ' + fmt(chosen?.size || 0) + '/' + fmt(toFill)} ô{row.reason ? ' · ' : ''}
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
                      <button type="button" aria-current={followed === issue ? 'true' : undefined}
                        title={'Đi tới ' + row.name + ' · ' + issue.address} on:click={() => jump(row, issue)}>
                        <b>{issue.address}</b>
                        <span class="sample" title={value}>{value.trim() ? value : '(trống)'}</span>
                        <span>{issue.reason}</span>
                        <span class:warn={issue.blocked && issue.blocked !== 'red'}>
                          {blocked[issue.blocked] || (!checked ? 'Giữ nguyên' : active ? completed ? (mode === 'clear' ? 'Đã bỏ nền' : 'Đã tô đỏ') : (mode === 'clear' ? 'Sẽ bỏ nền' : 'Sẽ tô đỏ') : labels[row.status])}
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
      <p class="notice" role="status">{mode === 'clear' ? (liveSync ? 'Chọn phạm vi và màu tab, sau đó bấm Bỏ màu nền.' : 'Bỏ nền toàn tab hiện chỉ hỗ trợ Google Sheets.') : (canScan ? 'Chọn cột rồi bấm Quét lỗi. Khi quét, ứng dụng chỉ đọc dữ liệu.' : 'Chọn ít nhất một cột và một màu tab để quét.')}</p>
    {/if}
  {/if}

  <footer>
    {#if detected.count && !busy}<p class="navigation-hint">Bấm tên tab để xem lỗi. Chọn một lỗi để đi tới ô và giữ danh sách lỗi bên dưới bảng.</p>{/if}
    {#if !completed && cellCount}
      <p>Chọn tất cả áp dụng cho mọi tab và mọi trang đã quét. {mode === 'clear' ? 'Bỏ nền tác động các ô đỏ đã chọn, kể cả ô vẫn có lỗi; không khôi phục được màu nền trước khi tô đỏ.' : 'Bôi đỏ chỉ đổi màu nền các ô đã chọn'}{liveSync ? ' trên Google Sheets' : ''}.</p>
      {#if overLimit}<p class="warn">Mỗi tab Google Sheets chỉ được chọn tối đa {fmt(MAX_WRITE)} ô một lượt.</p>{/if}
    {/if}
    {#if liveSync && report && mode !== 'clear'}
      <p>Report ghi toàn bộ lỗi của lần quét vào một tab mới trên Google Sheets, kể cả các ô chưa chọn.</p>
    {:else if !liveSync && cellCount}
      <p>Ctrl+Z để hoàn tác, Ctrl+S để lưu tệp Excel.</p>
    {/if}
    <div class="buttons">
      {#if busy}
        {#if phase !== 'report'}
          <button type="button" class="stop" disabled={stopping} on:click={() => stopping = true}>
            {stopping ? 'Đang dừng…' : 'Dừng'}
          </button>
        {/if}
      {:else}
        {#if mode === 'clear'}
          <button type="button" class="primary" disabled={!canScan} on:click={clearBackgrounds}>Bỏ màu nền</button>
        {:else}
        <button type="button" class:primary={!cellCount || completed} disabled={!canScan} on:click={() => run('scan')}>{mode === 'clear' ? 'Tìm ô đỏ' : 'Quét lỗi'}</button>
        <button type="button" class="report" disabled={!liveSync || !report || mode === 'clear'}
          title={!liveSync ? 'Chỉ dùng khi mở Google Sheet trực tiếp' : !report ? 'Quét lỗi trước khi tạo báo cáo' : 'Tạo một tab mới cho toàn bộ kết quả quét'}
          on:click={createReport}>Tạo tab Report</button>
        {/if}
        <span class="spacer"></span>
        <button type="button" on:click={close}>Đóng</button>
        {#if !completed && cellCount}
          <button type="button" class="apply" disabled={!canApply} on:click={() => run('apply')}>{mode === 'clear' ? 'Bỏ nền đỏ' : 'Bôi đỏ'} {describe(selectedCount, selection.size)}</button>
        {/if}
      {/if}
    </div>
  </footer>
</dialog>

<style>
  .catalog-batch .created { display: flex; flex: none; align-items: center; justify-content: space-between; gap: 8px; background: #edf8f3; color: #146347; }
  .report:enabled, .created button { color: #146347; border-color: #86bba5; font-weight: 600; }
  .review {
    display: flex; flex-direction: column; flex: none; max-height: min(32%, 230px);
    border-top: 2px solid #76a6c6; background: white; font-size: 12px;
  }
  .review-tools { display: flex; align-items: center; gap: 5px; padding: 5px 7px; background: #edf5fb; }
  .review-tools strong { color: #183e59; white-space: nowrap; }
  .review-tools button { padding: 3px 7px; }
  .review-list { overflow: auto; overscroll-behavior: contain; }
  .review-list button {
    display: grid; grid-template-columns: 54px minmax(48px, 21%) 1fr; gap: 6px;
    width: 100%; border: 0; border-radius: 0; border-top: 1px solid #e6edf2;
    padding: 6px 8px; white-space: normal; overflow-wrap: anywhere; text-align: left;
  }
  .review-list button:focus-visible { outline-offset: -2px; }
  .review-list b { color: #165e88; }
  .review-list span:first-of-type { overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }
  .review-list button[aria-current], .details button[aria-current] {
    background: #dcedfb; box-shadow: inset 3px 0 #246896;
  }
  .jump-error { color: #a12626; padding: 4px 8px; overflow: auto; }
  @container (max-width: 450px) {
    .review-tools strong { display: none; }
    .review-tools { gap: 3px; padding: 4px; }
    .review-tools button { padding-inline: 5px; }
  }
  .rules label:first-child { flex-wrap: wrap; }
  .rules label + label { cursor: pointer; margin-top: 5px; }
  .tab-colors { margin-top: 10px; padding: 10px; border: 1px solid #d7e3eb; border-radius: 6px; background: #f7fafc; }
  .color-heading, .color-heading > div, .color-actions { display: flex; align-items: center; flex-wrap: wrap; gap: 6px 10px; }
  .color-heading { justify-content: space-between; }
  .color-actions { margin: 8px 0; }
  .color-heading span, .color-hint { color: #52697b; font-size: 12px; }
  .color-actions button, .color-choice button { padding: 3px 8px; font-size: 12px; }
  .color-list { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 255px), 1fr)); gap: 6px; }
  .color-choice { display: flex; align-items: center; justify-content: space-between; gap: 8px; min-width: 0; padding: 7px 8px; border: 1px solid #d7e3eb; border-radius: 5px; background: white; }
  .color-choice.selected { border-color: #89b3cf; background: #edf6fc; }
  .rules .color-choice label { display: flex; align-items: center; gap: 7px; min-width: 0; margin: 0; cursor: pointer; }
  .color-choice label span { overflow-wrap: anywhere; }
  .color-choice small { color: #52697b; white-space: nowrap; }
  .color-choice button { flex: none; }
  .color-hint { display: block; margin-top: 7px; }
  .color-swatch { display: inline-block; flex: none; width: 18px; height: 18px; border: 1px solid #97a9b7; border-radius: 3px; }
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
  .details .head { margin-left: 26px; width: calc(100% - 26px); color: #52697b; font-weight: 600; }
  @media (max-height: 560px) {
    .catalog-batch .created, .selection { padding-block: 4px; }
    .rules label + label { margin-top: 2px; }
    .navigation-hint { display: none; }
  }
  .issue:nth-child(even) { background: #f4f8fb; }
  .issue.checked { background: #e4f1fb; }
  .details button { background: transparent; }
  .details button:hover { background: #e1f1fa; }
  .sample { overflow: hidden; text-overflow: ellipsis; white-space: pre; }
  .details b { color: #165e88; text-decoration: underline; }
  .apply { background: #b42325; border-color: #b42325; color: white; font-weight: 600; }
  .apply:hover:enabled { background: #921f21; border-color: #921f21; }
</style>

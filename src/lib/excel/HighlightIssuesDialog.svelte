<script>
  import { onDestroy, tick } from 'svelte';
  import '../ui/tool-dialog.css';
  import SelectMenu from '../ui/SelectMenu.svelte';
  import { isCatalogTab, MAX_WRITE, tabsInRange } from '../catalog-batch.js';
  import { eligibleTabs, toggleTab } from '../catalog-format.js';
  import { tabColorKey, tabColorLabel } from '../tab-color-filter.js';
  import {
    BLOCKED, KINDS, auditSignature, countSelected, fillable, filterIssues, issueText, kindCounts,
    mergeSelection, problemRows, selectAll, setSelected, stepIssue
  } from '../audit-review.js';

  export let fileName = '';
  export let liveSync = false;
  export let activeSheetName = '';
  export let currentSheetId = '';
  export let sheets = [];
  /** Sheet đang mở và cờ còn thao tác chưa ghi xong: dùng để tự kiểm tra lại sau khi sửa. */
  export let model = null;
  export let syncing = false;
  export let docked = false;
  export let onscan, onapply, onclear, onrefresh, onreport, onopenreport, onjump, onexpand, onclose;

  const STEPS = [['select', 'Chọn sheet'], ['review', 'Xem lỗi'], ['done', 'Kết quả']];
  const FILTERS = [['all', 'Tất cả'], ...Object.entries(KINDS).map(([id, [name]]) => [id, name]), ['blank', 'Ô trống']];
  const PAGE = 40, STORE = 'doi-chieu.audit.v1';
  const fmt = new Intl.NumberFormat('vi-VN').format;

  let dialog, heading, panelList;
  let step = 'select', phase = '', stopping = false, progress = {}, message = '', error = '';
  // Bước 1
  let scope = 'current', columns = Object.keys(KINDS), chosen = new Set(), anchor = '', query = '', color = 'all';
  let fromId, toId, selectedColors = null;
  let confirmClear = false;
  // Bước 2–3. mode: 'check' tìm lỗi · 'clear' tìm ô đang nền đỏ
  let mode = 'check', report = null, selection = new Map(), kind = 'all', find = '';
  let opened = new Set(), limits = {}, created = null, copied = false;
  // Bảng sửa lỗi
  let followed = null, jumping = false, jumpError = '', refreshing = false, solved = 0;
  let painted = new Map(); // ô đã đổi màu ở lượt ghi vừa xong, theo sheet
  let watched = null, timer = 0, alive = true;
  const dirty = new Set();

  try {
    const saved = JSON.parse(localStorage.getItem(STORE) || '{}');
    if (saved.scope === 'all') scope = 'all';
    const kept = Object.keys(KINDS).filter(k => saved.columns?.includes?.(k));
    if (kept.length) columns = kept;
  } catch { /* dùng mặc định */ }
  function remember() {
    try { localStorage.setItem(STORE, JSON.stringify({ scope: scope === 'all' ? 'all' : 'current', columns })); } catch { /* không bắt buộc */ }
  }

  $: busy = !!phase;
  $: numbered = sheets.filter(isCatalogTab);
  $: tabOptions = numbered.map(t => ({ value: t.id, label: t.name, dot: t.color }));
  $: colorTabs = scope === 'range' ? tabsInRange(numbered, fromId, toId) : numbered;
  $: currentOk = /^\d/.test(activeSheetName);
  $: colorCounts = colorTabs.reduce((map, t) => {
    const key = tabColorKey(t.color);
    return map.set(key, (map.get(key) || 0) + 1);
  }, new Map());
  $: colorChoices = [...colorCounts.keys()].sort();
  $: tabColors = selectedColors === null ? null : colorChoices.filter(key => selectedColors.includes(key));
  $: allColors = tabColors === null || tabColors.length === colorChoices.length;
  $: matchingCount = allColors ? colorTabs.length : tabColors.reduce((sum, key) => sum + colorCounts.get(key), 0);
  $: colorOptions = [{ value: 'all', label: 'Mọi màu' }, ...[...colorCounts].map(([key, n]) => ({ value: key, label: `${tabColorLabel(key)} (${n})`, dot: key || '#FFFFFF' }))];
  $: visible = eligibleTabs(numbered, { query }).filter(t => color === 'all' || tabColorKey(t.color) === color);
  $: allVisibleChosen = visible.length > 0 && visible.every(t => chosen.has(t.id));
  $: picked = numbered.filter(t => chosen.has(t.id));
  $: scopes = [
    ['current', 'Sheet đang mở', activeSheetName],
    ['all', 'Tất cả sheet', fmt(numbered.length) + ' sheet bắt đầu bằng số'],
    ['range', 'Từ tab… đến tab…', 'Theo thứ tự trong bảng'],
    ['tabs', 'Chọn từng sheet', picked.length ? 'Đã chọn ' + fmt(picked.length) : 'Theo tên hoặc màu tab']
  ];
  $: targetCount = scope === 'current' ? Number(currentOk) : scope === 'tabs' ? picked.length : matchingCount;
  $: clearCount = scope === 'current' ? 1 : targetCount;

  $: rows = report?.rows || [];
  $: counts = kindCounts(rows);
  $: if (kind !== 'all' && !counts[kind]) kind = 'all';
  $: groups = filterIssues(rows, { kind, query: find });
  $: filtering = kind !== 'all' || !!find.trim();
  $: shown = countSelected(selection, groups);
  $: whole = countSelected(selection, rows.map(row => ({ row, issues: row.issues || [] })));
  $: selectedTabs = selection.size;
  $: overLimit = liveSync && [...selection.values()].some(s => s.size > MAX_WRITE);
  $: problems = problemRows(rows);
  $: issueTabs = rows.filter(r => r.issues?.length).length;
  $: appliedCells = [...painted.values()].reduce((sum, cells) => sum + cells.size, 0);
  $: noun = mode === 'clear' ? 'ô nền đỏ' : 'lỗi';

  // Bảng sửa lỗi đi theo sheet của lỗi đang chọn.
  $: panelRow = rows.find(r => r.id === followed?.id);
  $: panelIssues = panelRow?.issues || [];
  $: panelTabs = rows.filter(r => r.issues?.length || r.id === followed?.id)
    .map(r => ({ value: r.id, label: `${r.name} · ${r.issues?.length ? fmt(r.issues.length) + ' ' + noun : 'đã hết lỗi'}` }));
  $: position = panelIssues.findIndex(i => i.address === followed?.address);
  $: nextIssue = stepIssue(rows, followed, 1);
  $: prevIssue = stepIssue(rows, followed, -1);

  $: if (dialog) {
    if (docked && dialog.open) dialog.close();
    else if (!docked && !dialog.open) dialog.showModal();
  }
  $: watchEdits(docked, model, currentSheetId, syncing || refreshing || busy, report);

  /** Chờ người dùng sửa xong và dữ liệu đã ghi, rồi mới đọc lại đúng các sheet đã sửa. */
  function watchEdits(active, data, id, wait) {
    clearTimeout(timer);
    if (!report || !data || (!active && !watched)) return;
    if (watched?.id !== id) {
      // Sửa xong rồi sang sheet khác ngay: sheet cũ vẫn phải được kiểm tra lại.
      if (watched && auditSignature(watched.data) !== watched.text) dirty.add(watched.id);
      watched = { id, data, text: auditSignature(data) };
    } else watched.data = data;
    if (!wait) timer = setTimeout(recheck, 500);
  }

  function recheck() {
    const text = auditSignature(watched.data);
    if (text !== watched.text) { watched.text = text; dirty.add(watched.id); }
    const ids = [...dirty].filter(id => rows.some(r => r.id === id));
    dirty.clear();
    if (ids.length) refresh(ids);
  }

  async function refresh(ids) {
    const base = report;
    refreshing = true; jumpError = '';
    try {
      const next = await onrefresh(base, ids);
      if (!alive || report !== base) return;
      for (const id of ids) {
        const before = base.rows.find(r => r.id === id), after = next.rows.find(r => r.id === id);
        const left = new Set((after.issues || []).map(i => i.address));
        solved += (before.issues || []).filter(i => !left.has(i.address)).length;
        if (step === 'review') selection = mergeSelection(selection, before, after);
      }
      report = next;
    } catch (e) {
      jumpError = 'Chưa kiểm tra lại được: ' + (e?.message || e);
    } finally { refreshing = false; }
  }
  onDestroy(() => { alive = false; clearTimeout(timer); });

  function changeScope(id) {
    if (id === 'range' && fromId == null && numbered.length) {
      fromId = numbered.find(t => t.id === currentSheetId)?.id ?? numbered[0].id;
      toId = numbered.at(-1).id;
    }
    scope = id;
    confirmClear = false;
  }
  function setColors(colors) {
    selectedColors = colors;
    confirmClear = false;
  }
  function toggleColor(key, checked) {
    const next = new Set(selectedColors ?? colorChoices);
    if (checked) next.add(key);
    else next.delete(key);
    setColors([...next]);
  }
  function toggleSheet(e, tab) {
    confirmClear = false;
    chosen = toggleTab(chosen, visible, tab.id, e.currentTarget.checked, { shift: e.shiftKey, anchor });
    anchor = tab.id;
  }
  function toggleVisible() {
    confirmClear = false;
    const next = new Set(chosen);
    for (const t of visible) if (allVisibleChosen) next.delete(t.id); else next.add(t.id);
    chosen = next;
  }
  function target() {
    if (scope === 'tabs') return { scope, tabIds: picked.map(t => t.id) };
    if (scope === 'range') return { scope, fromId, toId, tabColors };
    if (scope === 'all') return { scope, tabColors };
    return { scope };
  }

  async function goTo(next) {
    step = next;
    await tick();
    heading?.focus();
  }
  function clearResults() {
    report = null; selection = new Map(); kind = 'all'; find = ''; opened = new Set(); limits = {};
    created = null; copied = false; followed = null; solved = 0; watched = null; dirty.clear(); painted = new Map();
    message = error = jumpError = '';
  }
  function back() { clearResults(); confirmClear = false; goTo('select'); }

  async function work(name, fn) {
    if (phase) return;
    phase = name; stopping = false; progress = {}; message = error = jumpError = '';
    try { await fn({ onProgress: v => { progress = v; }, isCancelled: () => stopping }); }
    catch (e) { error = e?.message || String(e); }
    finally { phase = ''; stopping = false; }
  }

  const scan = nextMode => work('scan', async options => {
    clearResults(); confirmClear = false; mode = nextMode; remember();
    const next = await onscan({ ...target(), columns: nextMode === 'clear' ? Object.keys(KINDS) : [...columns], mode: nextMode, ...options });
    if (stopping || next.cancelled) { message = 'Đã dừng quét. Chưa sửa gì.'; step = 'select'; return; }
    report = next;
    selection = selectAll(next.rows);
    const found = next.rows.filter(r => r.issues?.length);
    // Ít lỗi thì mở hết; nhiều thì chỉ mở sheet đầu cho dễ nhìn.
    opened = new Set((kindCounts(next.rows).all <= 60 ? found : found.slice(0, 1)).map(r => r.id));
    await goTo('review');
  });

  const apply = () => work('apply', async options => {
    const list = report;
    try {
      report = await onapply(list, { ...options, selection });
      painted = new Map(report.rows.filter(r => r.status === 'applied').map(r => [r.id, new Set(r.changes.map(i => i.address))]));
      watched = null; dirty.clear(); // việc tô màu không phải là một lần sửa
      message = report.message || (report.cancelled ? 'Đã dừng. Các ô đã đổi màu vẫn được giữ.' : '');
      await goTo('done');
    } catch (e) {
      clearResults(); step = 'select';
      throw Error((e?.message || e) + ' Hãy quét lại trước khi tiếp tục.');
    }
  });

  const clearAll = () => work('apply', async options => {
    mode = 'clearAll'; confirmClear = false;
    message = (await onclear({ ...target(), ...options })).message;
  });

  const makeReport = () => work('report', async () => { created = null; created = await onreport(); });

  async function copy() {
    try { await navigator.clipboard.writeText(issueText(groups)); copied = true; setTimeout(() => (copied = false), 2000); }
    catch { error = 'Không sao chép được danh sách.'; }
  }

  async function jump(row, issue) {
    if (jumping || busy) return;
    jumping = true; jumpError = '';
    try {
      const moved = await onjump({ sheetId: row.id, sheetName: row.name, r: issue.r, c: issue.c, address: issue.address, message: issue.reason });
      if (moved === false) return;
      followed = { id: row.id, address: issue.address, r: issue.r, c: issue.c };
      await tick();
      panelList?.querySelector('[aria-current="true"]')?.scrollIntoView({ block: 'nearest' });
    } catch (e) {
      jumpError = e?.message || String(e);
    } finally { jumping = false; }
  }
  function openPanelTab(id) {
    const row = rows.find(r => r.id === id);
    if (row?.issues?.length) jump(row, row.issues[0]);
  }
  function toggleOpen(id) {
    const next = new Set(opened);
    if (!next.delete(id)) next.add(id);
    opened = next;
  }
  function close() {
    if (phase) return;
    dialog.close();
    onclose();
  }
</script>

{#if docked && panelRow}
  <aside class="fix" aria-label="Sửa lỗi hồ sơ">
    <div class="fix-bar">
      <SelectMenu value={panelRow.id} options={panelTabs} disabled={jumping} size="sm" width="100%" ariaLabel="Sheet có lỗi" onchange={openPanelTab} />
      <button type="button" disabled={jumping || !prevIssue} title="Về lỗi trước" aria-label="Lỗi trước" on:click={() => jump(prevIssue.row, prevIssue.issue)}>‹</button>
      <span class="count">{position >= 0 ? position + 1 : '–'}/{fmt(panelIssues.length)}</span>
      <button type="button" class="next" disabled={jumping || !nextIssue} title="Tới lỗi tiếp theo, tự sang sheet khác" on:click={() => jump(nextIssue.row, nextIssue.issue)}>Lỗi tiếp ›</button>
      <button type="button" disabled={jumping} title="Mở lại danh sách đầy đủ để lọc, tô đỏ" on:click={onexpand}>Danh sách</button>
      <button type="button" class="x" aria-label="Đóng bảng sửa lỗi" title="Đóng" disabled={jumping} on:click={close}>×</button>
    </div>
    <div class="fix-state" class:bad={!!jumpError} role="status">
      {#if jumpError}{jumpError}
      {:else if refreshing}Đang kiểm tra lại {panelRow.name}…
      {:else}{solved ? `Đã sửa ${fmt(solved)} · ` : ''}Còn {fmt(counts.all)} {noun} trên {fmt(issueTabs)} sheet. Sửa ngay trong bảng, danh sách tự cập nhật.{/if}
    </div>
    <div class="fix-list" bind:this={panelList}>
      {#each panelIssues as issue (issue.address)}
        <button type="button" aria-current={followed.address === issue.address ? 'true' : undefined} on:click={() => jump(panelRow, issue)}>
          <b>{issue.address}</b><span class="val" title={issue.sample}>{issue.sample}</span><span>{issue.reason}</span>
        </button>
      {:else}<p>Sheet này đã hết lỗi.{nextIssue ? ' Bấm “Lỗi tiếp” để sang sheet khác.' : ''}</p>{/each}
    </div>
  </aside>
{/if}

<dialog bind:this={dialog} class="tool-dialog audit" aria-labelledby="audit-title" on:cancel|preventDefault={close}>
  <div class="head">
    <h2 id="audit-title" tabindex="-1" bind:this={heading}>Kiểm tra lỗi hồ sơ</h2>
    <ol class="steps">
      {#each STEPS as [id, label], i}
        <li class:on={step === id} aria-current={step === id ? 'step' : undefined}><b>{i + 1}</b>{label}</li>
      {/each}
    </ol>
    <small class="file" title={fileName}>{fileName}</small>
    <button type="button" class="x" aria-label="Đóng" title={busy ? 'Hãy chờ hoặc bấm Dừng trước khi đóng' : 'Đóng'} on:click={close} disabled={busy}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" /></svg>
    </button>
  </div>

  <div class="body">
    {#if busy}
      <div class="run" role="status">
        <b>{stopping ? 'Đang dừng…' : phase === 'report' ? 'Đang tạo tab Report…' : phase === 'scan' ? 'Đang quét…' : mode === 'check' ? 'Đang tô đỏ…' : 'Đang bỏ màu nền…'}</b>
        {#if progress.total}<span>{fmt(progress.current || 0)}/{fmt(progress.total)} sheet{progress.name ? ' · ' + progress.name : ''}</span>{/if}
        <progress value={progress.total ? progress.current || 0 : undefined} max={progress.total || 1} aria-label="Tiến độ"></progress>
      </div>
    {/if}
    {#if error}<div class="note error" role="alert">{error}</div>{/if}
    {#if jumpError && !docked}<div class="note error" role="alert">{jumpError}</div>{/if}
    {#if message}<div class="note" role="status">{message}</div>{/if}

    {#if step === 'select'}
      <p class="lead">Chọn sheet và nội dung cần kiểm tra. Quét chỉ đọc dữ liệu từ dòng 5, chưa sửa gì.</p>
      <div class="scopes" role="group" aria-label="Phạm vi quét">
        {#each scopes as [id, label, hint]}
          <button type="button" class:on={scope === id} aria-pressed={scope === id}
            disabled={busy || (id === 'range' && !numbered.length)} on:click={() => changeScope(id)}>
            <b>{label}</b><small title={hint}>{hint}</small>
          </button>
        {/each}
      </div>
      {#if scope === 'current' && !currentOk}
        <div class="note warn">Chỉ kiểm tra được sheet có tên bắt đầu bằng số. Hãy chọn sheet khác.</div>
      {/if}
      {#if scope === 'range'}
        <div class="tab-range">
          <label>Từ tab
            <SelectMenu bind:value={fromId} options={tabOptions} ariaLabel="Từ tab" width="100%" disabled={busy} onchange={() => (confirmClear = false)} />
          </label>
          <label>Đến tab
            <SelectMenu bind:value={toId} options={tabOptions} ariaLabel="Đến tab" width="100%" disabled={busy} onchange={() => (confirmClear = false)} />
          </label>
          <b role="status">
            {#if !colorTabs.length}Chọn lại hai tab.
            {:else if allColors}{fmt(matchingCount)} sheet
            {:else}{fmt(matchingCount)}/{fmt(colorTabs.length)} sheet khớp màu{/if}
          </b>
        </div>
      {/if}
      {#if (scope === 'all' || scope === 'range') && colorChoices.length}
        <details class="colors">
          <summary>Lọc theo màu tab · {allColors ? 'Tất cả màu' : fmt(tabColors.length) + '/' + fmt(colorChoices.length) + ' màu'}</summary>
          <div class="bar small">
            <button type="button" disabled={busy || allColors} on:click={() => setColors(null)}>Chọn tất cả</button>
            <button type="button" disabled={busy || !matchingCount} on:click={() => setColors([])}>Bỏ chọn</button>
          </div>
          <div class="color-list small" role="group" aria-label="Màu tab cần quét">
            {#each colorChoices as key (key)}
              <div class="color-choice">
                <label>
                  <input type="checkbox" checked={tabColors === null || tabColors.includes(key)}
                    disabled={busy} on:change={e => toggleColor(key, e.currentTarget.checked)} />
                  <i class="dot" style:background={key || '#FFFFFF'}></i>
                  <span>{tabColorLabel(key)} <small>({fmt(colorCounts.get(key))} sheet)</small></span>
                </label>
                <button type="button" disabled={busy || (tabColors?.length === 1 && tabColors[0] === key)}
                  aria-label={'Chỉ chọn ' + tabColorLabel(key)} on:click={() => setColors([key])}>Chỉ màu này</button>
              </div>
            {/each}
          </div>
        </details>
      {/if}
      {#if scope === 'tabs'}
        <div class="bar">
          <input type="search" bind:value={query} placeholder="Tìm tên sheet…" aria-label="Tìm tên sheet" />
          <SelectMenu bind:value={color} options={colorOptions} ariaLabel="Lọc theo màu tab" width="190px" />
          <button type="button" on:click={toggleVisible} disabled={!visible.length || busy}>{allVisibleChosen ? 'Bỏ chọn' : 'Chọn'} tất cả ({visible.length})</button>
        </div>
        <div class="list pick" role="group" aria-label="Danh sách sheet">
          {#each visible as t (t.id)}
            <label class="tab" class:sel={chosen.has(t.id)}>
              <input type="checkbox" checked={chosen.has(t.id)} disabled={busy} on:click={e => toggleSheet(e, t)} />
              <i class="dot" style:background={t.color || 'transparent'}></i>
              <span class="name" title={t.name}>{t.name}</span>
              {#if t.id === currentSheetId}<small>đang mở</small>{/if}
            </label>
          {:else}<div class="none">Không có sheet nào khớp.</div>{/each}
        </div>
        <div class="bar small"><span class="tip">Giữ Shift khi bấm để chọn cả dãy.</span></div>
      {/if}

      <fieldset class="opts checks">
        <legend>Nội dung kiểm tra</legend>
        {#each Object.entries(KINDS) as [id, [name, hint]]}
          <label><input type="checkbox" value={id} bind:group={columns} disabled={busy} /><span><b>{name}</b> · cột {id}<small>{hint}</small></span></label>
        {/each}
      </fieldset>

      <details class="tools">
        <summary>Bỏ màu nền đã tô</summary>
        <p>Áp dụng cho {scope === 'current' ? 'sheet ' + activeSheetName : fmt(clearCount) + ' sheet đã chọn ở trên'}.</p>
        <div class="bar">
          <button type="button" disabled={busy || !targetCount} on:click={() => scan('clear')}>Tìm ô nền đỏ để bỏ màu…</button>
          {#if liveSync}<button type="button" disabled={busy || !clearCount} on:click={() => (confirmClear = true)}>Bỏ mọi màu nền…</button>{/if}
        </div>
        <small>Nền đỏ là màu do bước “Tô đỏ” ở đây tạo ra, thuộc các cột A, B, C, F.</small>
        {#if confirmClear}
          <div class="note warn" role="alert">
            Xóa mọi màu nền trên {fmt(clearCount)} sheet, kể cả màu tô thủ công và màu tiêu đề. Không hoàn tác được bằng Ctrl+Z.
            <div class="bar"><button type="button" class="danger" disabled={busy || !clearCount} on:click={clearAll}>Xóa màu nền {fmt(clearCount)} sheet</button><button type="button" on:click={() => (confirmClear = false)}>Không xóa</button></div>
          </div>
        {/if}
      </details>
    {:else}
      <p class="lead" role="status">
        {#if step === 'done'}
          {mode === 'clear' ? 'Đã bỏ nền đỏ' : 'Đã tô đỏ'} <b>{fmt(appliedCells)}</b> ô trên <b>{fmt(painted.size)}</b> sheet.{!liveSync && appliedCells ? ' Nhấn Ctrl+S để lưu, Ctrl+Z để hoàn tác.' : ''}
        {:else if counts.all}
          Tìm thấy <b>{fmt(counts.all)}</b> {noun} ở <b>{fmt(issueTabs)}/{fmt(rows.length)}</b> sheet.{solved ? ` Đã sửa ${fmt(solved)}.` : ''} Bấm vào một dòng để tới ô đó{mode === 'clear' ? '' : ' và sửa'}.
        {:else if problems.length}Không tìm thấy {noun} ở các sheet đã đọc được.
        {:else}Không tìm thấy {noun} nào trong {fmt(rows.length)} sheet.{/if}
      </p>
      {#if created}
        <div class="note created" role="status"><span>Đã tạo tab <b>{created.name}</b> trên Google Sheets.</span><button type="button" on:click={() => onopenreport(created.id)}>Mở tab Report</button></div>
      {/if}
      {#if problems.length}
        <details class="note warn" open={step === 'done' || problems.length <= 3}>
          <summary>{fmt(problems.length)} sheet cần xem lại</summary>
          <ul>{#each problems as row}<li><b>{row.name}</b>: {row.reason || 'Chưa thực hiện.'}</li>{/each}</ul>
        </details>
      {/if}

      {#if counts.all}
        <div class="bar">
          <div class="filters" role="group" aria-label="Lọc theo loại lỗi">
            {#each FILTERS as [id, label]}
              {#if id === 'all' || counts[id]}<button type="button" class:on={kind === id} aria-pressed={kind === id} on:click={() => (kind = id)}>{label} {fmt(counts[id])}</button>{/if}
            {/each}
          </div>
          <input type="search" bind:value={find} placeholder="Tìm sheet, ô, nội dung…" aria-label="Tìm trong danh sách lỗi" />
        </div>
        {#if step === 'review'}
          <div class="bar small">
            <label><input type="checkbox" checked={shown.total > 0 && shown.chosen === shown.total} indeterminate={shown.chosen > 0 && shown.chosen < shown.total}
              disabled={busy || !shown.total} on:change={e => (selection = setSelected(selection, groups, e.currentTarget.checked))} /> Chọn tất cả{filtering ? ' đang lọc' : ''} ({fmt(shown.chosen)}/{fmt(shown.total)})</label>
            {#if filtering && whole.chosen > shown.chosen}<button type="button" class="link" on:click={() => (selection = setSelected(new Map(), groups, true))}>Chỉ giữ mục đang lọc</button>{/if}
            <span class="tip">Ô không tích sẽ giữ nguyên màu.</span>
          </div>
        {/if}

        <div class="list" aria-label="Danh sách lỗi">
          {#each groups as { row, issues } (row.id)}
            {@const isOpen = opened.has(row.id) || !!find.trim()}
            {@const allowed = new Set(fillable(row).map(i => i.address))}
            {@const tally = countSelected(selection, [{ row, issues }])}
            {@const limit = limits[row.id] || PAGE}
            <div class="sheet">
              {#if step === 'review'}<input type="checkbox" aria-label={'Chọn mọi lỗi của sheet ' + row.name} checked={tally.total > 0 && tally.chosen === tally.total}
                indeterminate={tally.chosen > 0 && tally.chosen < tally.total} disabled={busy || !tally.total}
                on:change={e => (selection = setSelected(selection, [{ row, issues }], e.currentTarget.checked))} />{/if}
              <button type="button" aria-expanded={isOpen} on:click={() => toggleOpen(row.id)}><span aria-hidden="true">{isOpen ? '▾' : '▸'}</span> <b>{row.name}</b> <small>{fmt(issues.length)} {noun}</small></button>
            </div>
            {#if isOpen}
              {#each issues.slice(0, limit) as issue (issue.address)}
                <div class="issue" class:off={step === 'review' && allowed.has(issue.address) && !selection.get(row.id)?.has(issue.address)}>
                  {#if step === 'review'}<input type="checkbox" aria-label={'Chọn ô ' + issue.address} checked={!!selection.get(row.id)?.has(issue.address)} disabled={busy || !allowed.has(issue.address)}
                    on:change={e => (selection = setSelected(selection, [{ row, issues: [issue] }], e.currentTarget.checked))} />{/if}
                  <button type="button" title={'Tới ô ' + issue.address + ' của sheet ' + row.name} disabled={busy} aria-current={followed?.id === row.id && followed.address === issue.address ? 'true' : undefined} on:click={() => jump(row, issue)}>
                    <b>{issue.address}</b>
                    <span class="val" title={issue.sample}>{issue.sample}</span>
                    <span class="why">{issue.reason}</span>
                    {#if painted.get(row.id)?.has(issue.address)}<span class="chip done">{mode === 'clear' ? 'Đã bỏ nền' : 'Đã tô đỏ'}</span>
                    {:else if issue.blocked}<span class="chip">{BLOCKED[issue.blocked]}</span>{/if}
                  </button>
                </div>
              {/each}
              {#if issues.length > limit}<button type="button" class="more" on:click={() => (limits = { ...limits, [row.id]: limit + 200 })}>Xem thêm {fmt(Math.min(200, issues.length - limit))} trong {fmt(issues.length - limit)} mục còn lại</button>{/if}
            {/if}
          {:else}<div class="none">Không có mục nào khớp bộ lọc.</div>{/each}
        </div>
      {/if}
      {#if step === 'review' && mode === 'clear' && counts.all}<div class="note warn">Ô còn lỗi cũng sẽ mất nền đỏ nếu được tích. Màu nền có trước khi tô đỏ không khôi phục được.</div>{/if}
      {#if overLimit}<div class="note warn">Mỗi sheet Google chỉ đổi màu tối đa {fmt(MAX_WRITE)} ô một lượt. Hãy bỏ bớt lựa chọn.</div>{/if}
    {/if}
  </div>

  <div class="foot">
    {#if busy}
      <span class="grow">{phase === 'apply' ? 'Dừng sẽ giữ các thay đổi đã ghi.' : ''}</span>
      {#if phase !== 'report'}<button type="button" class="stop" disabled={stopping} on:click={() => (stopping = true)}>{stopping ? 'Đang dừng…' : 'Dừng'}</button>{/if}
    {:else if step === 'select'}
      <span class="grow" role="status">{!columns.length ? 'Chọn ít nhất một nội dung kiểm tra' : !targetCount ? 'Chưa chọn sheet nào' : ''}</span>
      <button type="button" on:click={close}>Đóng</button>
      <button type="button" class="main" disabled={!targetCount || !columns.length} on:click={() => scan('check')}>Quét {fmt(targetCount)} sheet</button>
    {:else}
      <button type="button" on:click={back}>{step === 'done' ? 'Quét lại' : 'Quay lại'}</button>
      {#if counts.all && mode === 'check'}
        <button type="button" title="Chép các lỗi đang hiện để dán vào Excel hoặc tin nhắn" disabled={!groups.length} on:click={copy}>{copied ? 'Đã chép' : 'Chép danh sách'}</button>
        {#if liveSync}<button type="button" title="Ghi mọi lỗi của lần quét vào một tab mới trên Google Sheets" on:click={makeReport}>Tạo tab Report</button>{/if}
      {/if}
      <span class="grow"></span>
      {#if groups.length && mode === 'check'}<button type="button" title="Mở lỗi đầu tiên và sửa lần lượt ngay trong bảng" on:click={() => jump(groups[0].row, groups[0].issues[0])}>Sửa lần lượt</button>{/if}
      {#if step === 'review' && whole.total}
        <button type="button" class="main red" disabled={!whole.chosen || overLimit} on:click={apply}>{mode === 'clear' ? 'Bỏ nền đỏ' : 'Tô đỏ'} {fmt(whole.chosen)} ô{selectedTabs > 1 ? ` trên ${fmt(selectedTabs)} sheet` : ''}</button>
      {:else}<button type="button" class="main" on:click={close}>Xong</button>{/if}
    {/if}
  </div>
</dialog>

<style>
  .audit .file { max-width: 200px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .scopes { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 8px; }
  .scopes button { display: grid; grid-template-columns: minmax(0, 1fr); align-content: start; gap: 2px; height: auto; padding: 9px 12px; border-radius: 8px; text-align: left; white-space: normal; }
  .scopes button.on { border-color: #188038; background: #e6f4ea; box-shadow: inset 0 0 0 1px #188038; }
  .scopes small { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .tab-range { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)) auto; align-items: center; gap: 8px 16px; }
  .tab-range label { display: grid; grid-template-columns: 52px minmax(0, 1fr); align-items: center; gap: 6px; }
  .colors .bar { margin: 8px 0; gap: 8px; }
  .color-list { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 290px), 1fr)); gap: 8px; }
  .color-choice { display: flex; align-items: center; gap: 6px; padding: 5px 8px; border: 1px solid #d5dce2; border-radius: 6px; }
  .color-choice label { flex: 1; cursor: pointer; }
  .color-choice .dot { width: 14px; height: 14px; border-radius: 3px; }
  .color-choice button { padding: 4px 8px; font-size: 12px; }
  .audit .checks { grid-template-columns: 1fr 1fr; }
  .tools p { margin: 8px 0; }
  .tools .note { margin-top: 8px; }
  .tools .note .bar { margin-top: 8px; }
  .tools small { display: block; margin-top: 6px; }
  .danger { border-color: #b3261e; background: #b3261e; color: #fff; }
  .danger:hover:enabled { background: #8c1d18; }
  .audit .run span { margin-left: 8px; color: #4a5b6b; }
  .created { display: flex; align-items: center; justify-content: space-between; gap: 8px; }
  .audit .bar .filters { flex: 1 1 auto; }
  .audit .foot .main.red { border-color: #b3261e; background: #b3261e; }
  .audit .foot .main.red:hover:enabled { background: #8c1d18; }
  .sheet { position: sticky; top: 0; z-index: 1; display: flex; align-items: center; gap: 8px; padding: 0 10px; border-bottom: 1px solid #dde4ea; background: #f1f5f9; }
  .sheet button { flex: 1; height: 32px; padding: 0; border: 0; background: transparent; text-align: left; }
  .sheet input, .issue input { flex: none; margin: 0; accent-color: #b3261e; }
  .issue { display: flex; align-items: center; gap: 8px; padding-left: 10px; border-bottom: 1px solid #eef1f4; }
  .issue button { display: grid; flex: 1; grid-template-columns: 48px minmax(60px, 24%) 1fr auto; align-items: center; gap: 10px; min-width: 0; height: auto; padding: 6px 10px 6px 0; border: 0; border-radius: 0; background: transparent; color: #1e293b; text-align: left; white-space: normal; }
  .issue button:hover:enabled { background: #f1f7fb; }
  .issue button[aria-current], .fix-list button[aria-current] { background: #dcedfb; }
  .issue b, .fix-list b { color: #165e88; }
  .issue.off .val, .issue.off .why { color: #8391a0; }
  .val { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-weight: 600; }
  .why { overflow-wrap: anywhere; }
  .more { width: 100%; height: 32px; border: 0; background: transparent; color: #225e85; }

  .fix { display: flex; flex: none; flex-direction: column; max-height: min(36%, 260px); border-top: 2px solid #76a6c6; background: #fff; font-size: 12px; }
  .fix-bar { display: flex; align-items: center; gap: 5px; padding: 5px 7px; background: #edf5fb; }
  .fix-bar button { flex: none; height: 26px; padding: 0 9px; font-size: 12px; }
  .fix-bar .next { border-color: #225e85; background: #225e85; color: #fff; font-weight: 600; }
  .fix-bar .next:disabled { opacity: .5; }
  .fix-bar .x { padding: 0 7px; font-size: 15px; }
  .count { flex: none; min-width: 42px; text-align: center; font-variant-numeric: tabular-nums; }
  .fix-state { padding: 3px 9px; background: #edf5fb; color: #3c5568; }
  .fix-state.bad { background: #fce8e6; color: #8c1d18; }
  .fix-list { overflow: auto; overscroll-behavior: contain; }
  .fix-list button { display: grid; grid-template-columns: 48px minmax(60px, 24%) 1fr; gap: 8px; width: 100%; height: auto; padding: 6px 9px; border: 0; border-top: 1px solid #e6edf2; border-radius: 0; background: transparent; color: #1e293b; text-align: left; white-space: normal; overflow-wrap: anywhere; }
  .fix-list button:hover { background: #f1f7fb; }
  .fix-list button:focus-visible { outline-offset: -2px; }
  .fix-list p { margin: 0; padding: 14px; color: #137333; font-weight: 600; }
  @media (max-width: 720px) {
    .scopes { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    .audit .file { display: none; }
  }
  @media (max-width: 640px) {
    .audit .checks, .tab-range { grid-template-columns: minmax(0, 1fr); }
    .tab-range b { padding-left: 58px; }
  }
</style>

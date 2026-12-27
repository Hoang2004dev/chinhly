<script>
  import { onDestroy, onMount, tick } from 'svelte';
  import '../ui/tool-dialog.css';
  import SelectMenu from '../ui/SelectMenu.svelte';
  import { isCatalogTab, MAX_WRITE, tabsInRange } from '../catalog-batch.js';
  import { allowedColumns, DOC_TYPES } from '../catalog-highlights.js';
  import { eligibleTabs, toggleTab } from '../catalog-format.js';
  import { tabColorKey, tabColorLabel } from '../tab-color-filter.js';
  import {
    BLOCKED, DETAIL_HINTS, KINDS, reviewRows, auditSignature, countSelected, fillable, filterIssues, issueText, kindCounts,
    mergeSelection, problemRows, selectAll, setSelected, stepIssue
  } from '../audit-review.js';

  export let quickStart = false;
  export let fileName = '';
  export let liveSync = false;
  export let readOnly = false;
  export let activeSheetName = '';
  export let currentSheetId = '';
  export let sheets = [];
  /** Sheet đang mở và cờ còn thao tác chưa ghi xong: dùng để tự kiểm tra lại sau khi sửa. */
  export let model = null;
  export let syncing = false;
  export let docked = false;
  export let onscan, onapply, onclear, onrefresh, onreport, onopenreport, onjump, onexpand, onclose;

  const STEPS = [['select', 'Chọn sheet'], ['review', 'Xem lỗi'], ['done', 'Kết quả']];
  const FILTERS = [['all', 'Tất cả'], ...Object.entries(KINDS).map(([id, [name]]) => [id, name]), ['blank', 'Ô trống'], ['review', 'Cần đối chiếu']];
  const PAGE = 40, STORE = 'doi-chieu.audit.v1';
  const fmt = new Intl.NumberFormat('vi-VN').format;

  let dialog, heading, panelList;
  let step = 'select', phase = '', stopping = false, progress = {}, message = '', error = '';
  // Bước 1
  let docType = 'van_ban_di';
  let detailed = false;
  const scopeColumns = (type, full) => [...allowedColumns(type, full)];
  let scope = 'current', columns = scopeColumns(docType, false), chosen = new Set(), anchor = '', query = '', color = 'all';
  let fromId, toId, selectedColors = null;
  let confirmClear = false;
  // Bước 2–3. mode: 'check' tìm lỗi · 'clear' tìm ô đang nền đỏ
  let mode = 'check', report = null, selection = new Map(), kind = 'all', find = '';
  let opened = new Set(), limits = {}, created = null, copied = false;
  // Bảng sửa lỗi
  let followed = null, jumping = false, jumpError = '', solved = 0;
  let refreshing = false, refreshError = '';
  let painted = new Map(); // ô đã đổi màu ở lượt ghi vừa xong, theo sheet
  let watched = null, timer = 0, alive = true;
  const dirty = new Set();

  try {
    const saved = JSON.parse(localStorage.getItem(STORE) || '{}');
    if (saved.docType === 'van_ban_di' || saved.docType === 'tu_phap_ho_tich') docType = saved.docType;
    if (!quickStart) {
      if (saved.scope === 'all') scope = 'all';
      detailed = saved.detailed === true;
    }
    columns = scopeColumns(docType, detailed);
    if (!quickStart) {
      const kept = columns.filter(k => saved.columns?.includes?.(k));
      if (kept.length) columns = kept;
    }
  } catch { /* dùng mặc định */ }
  function remember() {
    try { localStorage.setItem(STORE, JSON.stringify({ scope: scope === 'all' ? 'all' : 'current', docType, detailed, columns })); } catch { /* không bắt buộc */ }
  }

  function chooseDocType(nextType) {
    if (docType === nextType) return;
    const prevAllowed = scopeColumns(docType, detailed);
    const nextAllowed = scopeColumns(nextType, detailed);
    const hadAll = prevAllowed.every(k => columns.includes(k));
    docType = nextType;
    confirmClear = false;
    if (hadAll) {
      columns = nextAllowed;
    } else {
      const kept = nextAllowed.filter(k => columns.includes(k) || (nextType === 'tu_phap_ho_tich' && k === 'H'));
      columns = kept.length ? kept : nextAllowed;
    }
  }

  function chooseMode(full) {
    if (detailed === full) return;
    detailed = full;
    columns = scopeColumns(docType, full);
  }

  $: busy = !!phase || refreshing;
  $: viewOnly = readOnly || report?.readOnly;
  $: isCivil = docType === 'tu_phap_ho_tich';
  $: activeDocLabel = DOC_TYPES[report?.docType || docType] || DOC_TYPES.van_ban_di;
  $: availableColumns = scopeColumns(docType, detailed);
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
  $: panelRows = reviewRows(rows, groups);
  $: remaining = groups.reduce((total, group) => total + group.issues.length, 0);
  $: panelRow = panelRows.find(r => r.id === followed?.id);
  $: panelIssues = panelRow?.issues || [];
  $: panelTabs = panelRows.filter(r => r.issues?.length || r.id === followed?.id)
    .map(r => ({ value: r.id, label: `${r.name} · ${r.issues?.length ? fmt(r.issues.length) + ' ' + noun : 'hết mục đang lọc'}` }));
  $: position = panelIssues.findIndex(i => i.address === followed?.address);
  $: nextIssue = stepIssue(panelRows, followed, 1);
  $: prevIssue = stepIssue(panelRows, followed, -1);

  $: if (dialog) {
    if (docked && dialog.open) dialog.close();
    else if (!docked && !dialog.open) dialog.showModal();
  }
  $: watchEdits(docked, model, currentSheetId, syncing || busy || !!refreshError, report);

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
    if (!watched || !report || busy || syncing) return;
    const text = auditSignature(watched.data);
    if (text !== watched.text) { watched.text = text; dirty.add(watched.id); }
    const ids = [...dirty].filter(id => rows.some(r => r.id === id));
    dirty.clear();
    if (ids.length) return refresh(ids);
  }

  async function refresh(ids) {
    const base = report;
    refreshing = true;
    refreshError = '';
    created = null;
    try {
      const next = await onrefresh(base, ids);
      if (!alive || report !== base) return;
      for (const id of ids) {
        const before = base.rows.find(r => r.id === id), after = next.rows.find(r => r.id === id);
        if (!problemRows([after]).length) {
          const left = new Set((after.issues || []).map(i => i.address));
          solved += (before.issues || []).filter(i => !left.has(i.address)).length;
        }
        if (step === 'review') selection = mergeSelection(selection, before, after);
      }
      report = next;
    } catch (e) {
      if (!alive || report !== base) return;
      for (const id of ids) dirty.add(id);
      refreshError = 'Chưa kiểm tra lại được. ' + (e?.message || e);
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
    clearTimeout(timer);
    report = null; selection = new Map(); kind = 'all'; find = ''; opened = new Set(); limits = {};
    created = null; copied = false; followed = null; solved = 0; watched = null; dirty.clear(); painted = new Map();
    message = error = jumpError = refreshError = '';
  }
  function back() { clearResults(); confirmClear = false; goTo('select'); }

  async function work(name, fn) {
    if (busy || jumping) return;
    if (report && watched) {
      if (syncing) { error = 'Hãy chờ đồng bộ xong rồi thử lại.'; return; }
      const before = report;
      await recheck();
      if (refreshError || !alive) return;
      if (name === 'apply' && before !== report) {
        message = 'Kết quả vừa cập nhật. Hãy xem lại các ô đã chọn trước khi tiếp tục.';
        return;
      }
    }
    phase = name; stopping = false; progress = {}; message = error = jumpError = '';
    try { await fn({ onProgress: v => { progress = v; }, isCancelled: () => stopping }); }
    catch (e) { error = e?.message || String(e); }
    finally { phase = ''; stopping = false; }
  }

  const scan = (nextMode, saveOptions = true) => work('scan', async options => {
    clearResults(); confirmClear = false; mode = nextMode;
    if (saveOptions) remember();
    const next = await onscan({ ...target(), docType, columns: nextMode === 'clear' ? scopeColumns(docType, false) : [...columns], detailed: nextMode === 'check' && detailed, mode: nextMode, ...options });
    if (stopping || next.cancelled) { message = 'Đã dừng quét. Chưa sửa gì.'; step = 'select'; return; }
    report = next;
    selection = selectAll(next.rows);
    const found = next.rows.filter(r => r.issues?.length);
    // Ít lỗi thì mở hết; nhiều thì chỉ mở sheet đầu cho dễ nhìn.
    opened = new Set((kindCounts(next.rows).all <= 60 ? found : found.slice(0, 1)).map(r => r.id));
    await goTo('review');
  });

  onMount(() => {
    if (quickStart && currentOk) scan('check', false);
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

  let copiedSuggestion = '', resetCopy;
  async function copySuggestion(issue) {
    try {
      await navigator.clipboard.writeText(issue.suggestion);
      copiedSuggestion = issue.suggestion;
      clearTimeout(resetCopy);
      resetCopy = setTimeout(() => copiedSuggestion = '', 1800);
    } catch {
      jumpError = 'Không chép được gợi ý. ' + issue.suggestion;
    }
  }
  onDestroy(() => clearTimeout(resetCopy));

  async function jump(row, issue) {
    if (jumping || busy) return;
    jumping = true; jumpError = '';
    // Hiện bảng lỗi trước khi Excel tính chiều cao còn lại để cuộn đến ô.
    const previous = followed;
    followed = { id: row.id, address: issue.address, r: issue.r, c: issue.c };
    try {
      const moved = await onjump({ sheetId: row.id, sheetName: row.name, r: issue.r, c: issue.c, address: issue.address, message: issue.reason });
      if (moved === false) {
        followed = previous;
        return;
      }
      await tick();
      panelList?.querySelector('[aria-current="true"]')?.scrollIntoView({ block: 'nearest' });
    } catch (e) {
      followed = previous;
      jumpError = e?.message || String(e);
    } finally { jumping = false; }
  }
  function openPanelTab(id) {
    const row = panelRows.find(r => r.id === id);
    if (row?.issues?.length) jump(row, row.issues[0]);
  }
  function toggleOpen(id) {
    const next = new Set(opened);
    if (!next.delete(id)) next.add(id);
    opened = next;
  }
  function close() {
    if (busy || jumping) return;
    dialog.close();
    onclose();
  }
</script>

{#if docked && panelRow}
  <aside class="fix" aria-label="Sửa lỗi hồ sơ">
    <div class="fix-bar">
      <SelectMenu value={panelRow.id} options={panelTabs} disabled={jumping || busy} size="sm" width="100%" ariaLabel="Sheet có lỗi" onchange={openPanelTab} />
      <button type="button" disabled={jumping || busy || !prevIssue} title="Về lỗi trước" aria-label="Lỗi trước" on:click={() => jump(prevIssue.row, prevIssue.issue)}>‹</button>
      <span class="count">{position >= 0 ? position + 1 : '–'}/{fmt(panelIssues.length)}</span>
      <button type="button" class="next" disabled={jumping || busy || !nextIssue} title="Tới lỗi tiếp theo, tự sang sheet khác" on:click={() => jump(nextIssue.row, nextIssue.issue)}>Lỗi tiếp ›</button>
      <button type="button" disabled={jumping || busy} title="Mở lại danh sách đầy đủ để lọc, tô đỏ" on:click={onexpand}>Danh sách</button>
      <button type="button" class="x" aria-label="Đóng bảng sửa lỗi" title="Đóng" disabled={jumping || busy} on:click={close}>×</button>
    </div>
    <div class="fix-state" class:bad={!!(refreshError || jumpError)} role="status">
      {#if refreshError}
        <button type="button" disabled={busy || syncing || jumping} on:click={recheck}>Thử lại</button>
        {refreshError}
      {:else if jumpError}{jumpError}
      {:else if refreshing}Đang kiểm tra lại {panelRow.name}…
      {:else}{solved ? `Đã sửa ${fmt(solved)} · ` : ''}Còn {fmt(remaining)} {noun}{filtering ? ' khớp bộ lọc' : ''} trên {fmt(groups.length)} sheet.{viewOnly ? ' Chỉ đọc.' : ' Danh sách tự cập nhật khi sửa.'}{/if}
    </div>
    <div class="fix-list" bind:this={panelList}>
      {#each panelIssues as issue (issue.address)}
        <div class="fix-item">
        <button type="button" class="destination" disabled={busy || jumping} aria-current={followed.address === issue.address ? 'true' : undefined} on:click={() => jump(panelRow, issue)}>
          <b>{issue.address}</b><span class="val" title={issue.sample}>{issue.sample}</span><span>{issue.reason}</span>
        </button>
        {#if issue.suggestion}
          <button type="button" class="suggest" title={issue.suggestion} on:click={() => copySuggestion(issue)}>{copiedSuggestion === issue.suggestion ? 'Đã chép' : 'Chép gợi ý'}</button>
        {/if}
        </div>
      {:else}<p>{filtering ? 'Sheet này đã hết mục khớp bộ lọc.' : 'Sheet này đã hết lỗi.'}{nextIssue ? ' Bấm “Lỗi tiếp” để sang sheet khác.' : ''}</p>{/each}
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
        <b>{refreshing ? 'Đang kiểm tra lại…' : stopping ? 'Đang dừng…' : phase === 'report' ? 'Đang tạo tab Report…' : phase === 'scan' ? 'Đang quét…' : mode === 'check' ? 'Đang tô đỏ…' : 'Đang bỏ màu nền…'}</b>
        {#if !refreshing && progress.total}<span>{fmt(progress.current || 0)}/{fmt(progress.total)} sheet{progress.name ? ' · ' + progress.name : ''}</span>{/if}
        <progress value={progress.total ? progress.current || 0 : undefined} max={progress.total || 1} aria-label="Tiến độ"></progress>
      </div>
    {/if}
    {#if error}<div class="note error" role="alert">{error}</div>{/if}
    {#if refreshError && !docked}
      <div class="note error" role="alert">{refreshError}
        <button type="button" disabled={busy || syncing || jumping} on:click={recheck}>Thử lại</button>
      </div>
    {/if}
    {#if jumpError && !docked}<div class="note error" role="alert">{jumpError}</div>{/if}
    {#if message}<div class="note" role="status">{message}</div>{/if}

    {#if step === 'select'}
      <p class="lead">{viewOnly ? 'Bảng đang ở chế độ chỉ đọc. Bạn có thể quét và chép danh sách.' : 'Chọn phạm vi và cột cần rà soát. Quét chỉ đọc dữ liệu.'}</p>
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

      <div class="doc-types" role="group" aria-label="Loại hồ sơ kiểm tra">
        <button type="button" class:on={!isCivil} aria-pressed={!isCivil} disabled={busy} on:click={() => chooseDocType('van_ban_di')}>
          <b>Văn bản đi</b>
          <small>Không có cột H · Quét A, B, C, F hoặc chuyên sâu A–G</small>
        </button>
        <button type="button" class:on={isCivil} aria-pressed={isCivil} disabled={busy} on:click={() => chooseDocType('tu_phap_ho_tich')}>
          <b>Tư pháp hộ tịch</b>
          <small>Có thêm cột H · Hồ sơ kèm theo (1, 2, 3, GSK, Tờ khai…)</small>
        </button>
      </div>

      <div class="modes" role="group" aria-label="Chế độ kiểm tra">
        <button type="button" aria-pressed={!detailed} disabled={busy} on:click={() => chooseMode(false)}>
          {isCivil ? 'Quét nhanh · A, B, C, F, H' : 'Quét nhanh · A, B, C, F'}
        </button>
        <button type="button" aria-pressed={detailed} disabled={busy} on:click={() => chooseMode(true)}>
          {isCivil ? 'Kiểm tra chuyên sâu A–H' : 'Kiểm tra chuyên sâu A–G'}
        </button>
      </div>
      <fieldset class="opts checks">
        <legend>Nội dung kiểm tra · {DOC_TYPES[docType]}</legend>
        {#each availableColumns as id (id)}
          {@const [name, hint] = KINDS[id]}
          {@const desc = id === 'D' && !isCivil ? 'Loại văn bản, chính tả, họ tên và trích yếu trùng.' : (detailed ? DETAIL_HINTS[id] || hint : hint)}
          <label><input type="checkbox" value={id} bind:group={columns} disabled={busy} /><span><b>{id} · {name}</b><small>{desc}</small></span></label>
        {/each}
      </fieldset>

      {#if detailed}
        <small>
          {#if isCivil}
            Đọc năm ở A3, tiêu đề H4 và hồ sơ từ dòng 5. Đối chiếu gợi ý với PDF trước khi sửa. Có thể tô đỏ các lỗi ở A, B, C, F, H.
          {:else}
            Đọc năm ở A3 và hồ sơ từ dòng 5. Đối chiếu gợi ý với PDF trước khi sửa. Chỉ tô được các lỗi ở A, B, C, F.
          {/if}
        </small>
      {/if}
      {#if !viewOnly}
      <details class="tools">
        <summary>Bỏ màu nền đã tô</summary>
        <p>Áp dụng cho {scope === 'current' ? 'sheet ' + activeSheetName : fmt(clearCount) + ' sheet đã chọn ở trên'}.</p>
        <div class="bar">
          <button type="button" disabled={busy || !targetCount} on:click={() => scan('clear')}>Tìm ô nền đỏ để bỏ màu…</button>
          {#if liveSync}<button type="button" disabled={busy || !clearCount} on:click={() => (confirmClear = true)}>Bỏ mọi màu nền…</button>{/if}
        </div>
        <small>Nền đỏ là màu do bước “Tô đỏ” ở đây tạo ra, thuộc các cột {isCivil ? 'A, B, C, F, H' : 'A, B, C, F'}.</small>
        {#if confirmClear}
          <div class="note warn" role="alert">
            Xóa mọi màu nền trên {fmt(clearCount)} sheet, kể cả màu tô thủ công và màu tiêu đề. Không hoàn tác được bằng Ctrl+Z.
            <div class="bar"><button type="button" class="danger" disabled={busy || !clearCount} on:click={clearAll}>Xóa màu nền {fmt(clearCount)} sheet</button><button type="button" on:click={() => (confirmClear = false)}>Không xóa</button></div>
          </div>
        {/if}
      </details>
      {/if}
    {:else}
      <p class="lead" role="status">
        <span class="doc-badge">{activeDocLabel}</span>
        {#if step === 'done'}
          {mode === 'clear' ? 'Đã bỏ nền đỏ' : 'Đã tô đỏ'} <b>{fmt(appliedCells)}</b> ô trên <b>{fmt(painted.size)}</b> sheet.{!liveSync && appliedCells ? ' Nhấn Ctrl+S để lưu, Ctrl+Z để hoàn tác.' : ''}
        {:else if counts.all}
          Tìm thấy <b>{fmt(counts.all)}</b> {noun} ở <b>{fmt(issueTabs)}/{fmt(rows.length)}</b> sheet.{solved ? ` Đã sửa ${fmt(solved)}.` : ''} Bấm vào một dòng để tới ô đó{mode === 'clear' || viewOnly ? '' : ' và sửa'}.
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
              {#if id === 'all' || kind === id || counts[id]}<button type="button" data-kind={id} class:on={kind === id} aria-pressed={kind === id} on:click={() => (kind = id)}>{label} <span>{fmt(counts[id] || 0)}</span></button>{/if}
            {/each}
          </div>
          <input type="search" bind:value={find} placeholder="Tìm sheet, ô, nội dung…" aria-label="Tìm trong danh sách lỗi" />
        </div>
        {#if step === 'review' && whole.total}
          <div class="bar small">
            <label><input type="checkbox" checked={shown.total > 0 && shown.chosen === shown.total} indeterminate={shown.chosen > 0 && shown.chosen < shown.total}
              disabled={busy || !shown.total} on:change={e => (selection = setSelected(selection, groups, e.currentTarget.checked))} /> Chọn tất cả{filtering ? ' đang lọc' : ''} ({fmt(shown.chosen)}/{fmt(shown.total)})</label>
            {#if filtering && whole.chosen > shown.chosen}<button type="button" class="link" on:click={() => (selection = setSelected(new Map(), groups, true))}>Chỉ giữ mục đang lọc</button>{/if}
            <span class="tip">Ô không tích sẽ giữ nguyên màu.</span>
          </div>
        {/if}

        <div class="list" aria-label="Danh sách lỗi">
          <div class="columns" class:selecting={step === 'review' && whole.total}><span>Ô</span><span>Nội dung</span><span>Nhận xét</span></div>
          {#each groups as { row, issues } (row.id)}
            {@const isOpen = opened.has(row.id) || !!find.trim()}
            {@const allowed = new Set(fillable(row).map(i => i.address))}
            {@const tally = countSelected(selection, [{ row, issues }])}
            {@const limit = limits[row.id] || PAGE}
            <div class="sheet">
              {#if step === 'review' && whole.total}<input type="checkbox" aria-label={'Chọn mọi lỗi của sheet ' + row.name} checked={tally.total > 0 && tally.chosen === tally.total}
                indeterminate={tally.chosen > 0 && tally.chosen < tally.total} disabled={busy || !tally.total}
                on:change={e => (selection = setSelected(selection, [{ row, issues }], e.currentTarget.checked))} />{/if}
              <button type="button" aria-expanded={isOpen} on:click={() => toggleOpen(row.id)}><span aria-hidden="true">{isOpen ? '▾' : '▸'}</span> <b>{row.name}</b> <small>{fmt(issues.length)} {noun}</small></button>
            </div>
            {#if isOpen}
              {#each issues.slice(0, limit) as issue (issue.address)}
                <div class="issue" class:off={step === 'review' && allowed.has(issue.address) && !selection.get(row.id)?.has(issue.address)}>
                  {#if step === 'review' && whole.total}<input type="checkbox" aria-label={'Chọn ô ' + issue.address} checked={!!selection.get(row.id)?.has(issue.address)} disabled={busy || !allowed.has(issue.address)}
                    on:change={e => (selection = setSelected(selection, [{ row, issues: [issue] }], e.currentTarget.checked))} />{/if}
                  <button type="button" class="destination" title={'Tới ô ' + issue.address + ' của sheet ' + row.name} disabled={busy} aria-current={followed?.id === row.id && followed.address === issue.address ? 'true' : undefined} on:click={() => jump(row, issue)}>
                    <b>{issue.address}</b>
                    <span class="val" title={issue.fullValue ?? issue.sample}>{issue.sample}</span>
                    <span class="why">{issue.reason}</span>
                    {#if painted.get(row.id)?.has(issue.address)}<span class="chip done">{mode === 'clear' ? 'Đã bỏ nền' : 'Đã tô đỏ'}</span>
                    {:else if issue.blocked}<span class="chip">{BLOCKED[issue.blocked]}</span>{/if}
                  </button>
                  {#if issue.suggestion}
                    <button type="button" class="suggest" title={issue.suggestion} on:click={() => copySuggestion(issue)}>{copiedSuggestion === issue.suggestion ? 'Đã chép' : 'Chép gợi ý'}</button>
                  {/if}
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
      {#if !refreshing && phase !== 'report'}<button type="button" class="stop" disabled={stopping} on:click={() => (stopping = true)}>{stopping ? 'Đang dừng…' : 'Dừng'}</button>{/if}
    {:else if step === 'select'}
      <span class="grow" role="status">{!columns.length ? 'Chọn ít nhất một nội dung kiểm tra' : !targetCount ? 'Chưa chọn sheet nào' : ''}</span>
      <button type="button" on:click={close}>Đóng</button>
      <button type="button" class="main" disabled={!targetCount || !columns.length} on:click={() => scan('check')}>Quét {fmt(targetCount)} sheet</button>
    {:else}
      <button type="button" on:click={back}>{step === 'done' ? 'Quét lại' : 'Quay lại'}</button>
      {#if counts.all && mode === 'check'}
        <button type="button" title="Chép các lỗi đang hiện để dán vào Excel hoặc tin nhắn" disabled={!groups.length} on:click={copy}>{copied ? 'Đã chép' : 'Chép danh sách'}</button>
        {#if liveSync && !viewOnly}<button type="button" title="Ghi mọi lỗi của lần quét vào một tab mới trên Google Sheets" disabled={!!refreshError} on:click={makeReport}>Tạo tab Report</button>{/if}
      {/if}
      <span class="grow"></span>
      {#if groups.length && mode === 'check'}<button type="button" title="Mở lỗi đầu tiên và sửa lần lượt ngay trong bảng" on:click={() => jump(groups[0].row, groups[0].issues[0])}>{viewOnly ? 'Xem lần lượt' : 'Sửa lần lượt'}</button>{/if}
      {#if step === 'review' && whole.total}
        <button type="button" class="main red" disabled={!!refreshError || !whole.chosen || overLimit} on:click={apply}>{mode === 'clear' ? 'Bỏ nền đỏ' : 'Tô đỏ'} {fmt(whole.chosen)} ô{selectedTabs > 1 ? ` trên ${fmt(selectedTabs)} sheet` : ''}</button>
      {:else}<button type="button" class="main" on:click={close}>Xong</button>{/if}
    {/if}
  </div>
</dialog>

<style>
  .tool-dialog.audit {
    width: min(960px, 96vw);
  }
  .audit .body { padding: 15px 17px; gap: 14px; }
  .audit .lead, .audit .small { color: var(--ui-muted); }
  .audit .lead b { color: var(--ui-text); }
  .audit .checks { gap: 0; border: 1px solid var(--ui-border); border-radius: 7px; }
  .audit .checks legend { padding: 0 6px; margin-left: 8px; }
  .audit .checks label { padding: 8px 12px; }
  .audit .checks label:hover { background: var(--ui-ribbon); }
  .audit .checks b { font-weight: 550; }
  .modes { display: flex; gap: 8px; flex-wrap: wrap; }
  .modes button, .audit .filters button { border-radius: 20px; padding: 4px 12px; border-color: var(--ui-border); }
  .modes button[aria-pressed="true"], .audit .filters button.on, .audit .filters button.on:hover {
    background: var(--ui-accent-soft); border-color: var(--ui-accent-line); color: var(--ui-accent-hover);
  }
  .filters button::before { content: ''; display: inline-block; width: 7px; height: 7px; margin-right: 6px; border-radius: 50%; background: var(--ui-accent); }
  .filters button[data-kind="blank"]::before { background: var(--ui-danger); }
  .filters button[data-kind="review"]::before { background: var(--ui-warm); }
  .filters button span { color: var(--ui-muted); margin-left: 3px; }
  .audit .columns { display: grid; grid-template-columns: 48px min(20vw, 190px) 1fr; gap: 10px; padding: 8px 0 8px 34px; font-size: var(--fs-small); text-transform: uppercase; letter-spacing: .07em; font-weight: 600; color: var(--ui-muted); }
  .audit .chip { color: var(--ui-warm); font-size: var(--fs-small); font-weight: 500; background: var(--ui-warm-soft); }
  .audit .chip.done { color: var(--ui-success); background: var(--ui-success-soft); }
  .audit .file { max-width: 200px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .scopes { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 8px; }
  .doc-types { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 8px; }
  .scopes button, .doc-types button { display: grid; grid-template-columns: minmax(0, 1fr); align-content: start; gap: 2px; height: auto; padding: 9px 12px; border-radius: 8px; text-align: left; white-space: normal; }
  .scopes button.on, .doc-types button.on { border-color: var(--ui-accent-line); background: var(--ui-accent-soft); box-shadow: inset 0 0 0 1px var(--ui-accent-line); }
  .doc-types button.on b { color: var(--ui-accent-hover); }
  .scopes small, .doc-types small { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .doc-badge { display: inline-block; margin-right: 6px; padding: 1px 8px; border-radius: 999px; border: 1px solid var(--ui-accent-line); background: var(--ui-accent-soft); color: var(--ui-accent-hover); font-size: var(--fs-small); font-weight: 600; vertical-align: baseline; }
  .tab-range { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)) auto; align-items: center; gap: 8px 16px; }
  .tab-range label { display: grid; grid-template-columns: 52px minmax(0, 1fr); align-items: center; gap: 6px; }
  .colors .bar { margin: 8px 0; gap: 8px; }
  .color-list { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 290px), 1fr)); gap: 8px; }
  .color-choice { display: flex; align-items: center; gap: 6px; padding: 5px 8px; border: 1px solid var(--ui-border); border-radius: 6px; }
  .color-choice label { flex: 1; cursor: pointer; }
  .color-choice .dot { width: 14px; height: 14px; border-radius: 3px; }
  .color-choice button { padding: 4px 8px; font-size: var(--fs); }
  .audit .checks { grid-template-columns: 1fr 1fr; }
  .tools p { margin: 8px 0; }
  .tools .note { margin-top: 8px; }
  .tools .note .bar { margin-top: 8px; }
  .tools small { display: block; margin-top: 6px; }
  .danger { border-color: var(--ui-danger-action); background: var(--ui-danger-action); color: #fff; }
  .danger:hover:enabled { background: var(--ui-danger-action-hover); }
  .audit .run span { margin-left: 8px; color: var(--ui-muted); }
  .created { display: flex; align-items: center; justify-content: space-between; gap: 8px; }
  .audit .bar .filters { flex: 1 1 auto; }
  .audit .foot .main.red { border-color: var(--ui-danger-action); background: var(--ui-danger-action); }
  .audit .foot .main.red:hover:enabled { background: var(--ui-danger-action-hover); }
  .sheet { position: sticky; top: 0; z-index: 1; display: flex; align-items: center; gap: 8px; padding: 0 10px; border-bottom: 1px solid var(--ui-border); background: var(--ui-surface); }
  .sheet button { flex: 1; height: 32px; padding: 0; border: 0; background: transparent; text-align: left; }
  .sheet input, .issue input { flex: none; margin: 0; accent-color: var(--ui-accent); }
  .columns.selecting { padding-left: 55px; }
  .issue { display: flex; align-items: center; gap: 8px; padding: 0 8px 0 34px; border-bottom: 1px solid var(--ui-border); }
  .issue .destination { display: grid; flex: 1; grid-template-columns: 48px min(20vw, 190px) minmax(0, 1fr) auto; align-items: center; gap: 10px; min-width: 0; height: auto; padding: 6px 10px 6px 0; border: 0; border-radius: 0; background: transparent; color: var(--ui-text); text-align: left; white-space: normal; }
  .issue button:hover:enabled { background: var(--ui-hover); }
  .issue button[aria-current], .fix-list button[aria-current] { background: var(--ui-accent-soft); }
  .issue b, .fix-list b { color: var(--ui-accent); font-family: var(--mono-font); font-size: var(--fs-mono); }
  .issue.off .val, .issue.off .why { color: var(--ui-muted); }
  .val { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-weight: 600; }
  .why { overflow-wrap: anywhere; }
  .more { width: 100%; height: 32px; border: 0; background: transparent; color: var(--ui-accent); }

  .fix { display: flex; flex: none; flex-direction: column; max-height: min(36%, 260px); border-top: 2px solid var(--ui-accent-line); background: var(--ui-surface); font-size: var(--fs); }
  .fix-bar { display: flex; align-items: center; gap: 5px; padding: 5px 7px; background: var(--ui-ribbon); }
  .fix-bar button { flex: none; height: 26px; padding: 0 9px; font-size: var(--fs); }
  .fix-bar .next { border-color: var(--ui-action); background: var(--ui-action); color: #fff; font-weight: 600; }
  .fix-bar .next:hover:enabled { background: var(--ui-action-hover); border-color: var(--ui-action-hover); }
  .fix-bar .x { padding: 0 7px; font-size: var(--fs-head); }
  .count { font-family: var(--mono-font); font-size: var(--fs-mono); flex: none; min-width: 42px; text-align: center; font-variant-numeric: tabular-nums; }
  .fix-state { padding: 3px 9px; background: var(--ui-ribbon); color: var(--ui-muted); }
  .fix-state.bad { background: var(--ui-danger-soft); color: var(--ui-danger); }
  .fix-list { overflow: auto; overscroll-behavior: contain; }
  .fix-item { display: flex; align-items: center; gap: 4px; padding-right: 5px; border-top: 1px solid var(--ui-border); }
  .suggest { padding: 3px 7px; color: var(--ui-accent); font-size: var(--fs-small); }
  .fix-list .destination { display: grid; flex: 1; min-width: 0; grid-template-columns: 48px minmax(60px, 24%) 1fr; gap: 8px; width: 100%; height: auto; padding: 6px 9px; border: 0; border-radius: 0; background: transparent; color: var(--ui-text); text-align: left; white-space: normal; overflow-wrap: anywhere; }
  .fix-list button:hover { background: var(--ui-hover); }
  .fix-list button:focus-visible { outline-offset: -2px; }
  .fix-list p { margin: 0; padding: 14px; color: var(--ui-success); font-weight: 600; }
  @container (width < 460px) {
    .fix-bar { flex-wrap: wrap; }
    .fix-list .destination { grid-template-columns: 42px 1fr; }
    .fix-list .destination span:last-child { grid-column: 1/-1; }
    @media (max-height: 600px) {
      .fix-bar { padding-block: 3px; gap: 3px; }
      .fix-list .destination { gap: 3px; padding-block: 4px; }
      .fix-list .val { display: none; }
      .fix-list .destination span:last-child { grid-column: 2; }
    }
  }
  @media (max-width: 720px) {
    .audit .columns { display: none; }
    .issue { padding-left: 12px; }
    .issue .destination { grid-template-columns: 44px minmax(0,1fr); gap: 3px; }
    .issue .why, .issue .chip { grid-column: 1/-1; justify-self: start; }
    .audit .head { gap: 8px; }
    .scopes { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    .audit .file { display: none; }
  }
  @media (max-width: 640px) {
    .audit .checks, .tab-range, .doc-types { grid-template-columns: minmax(0, 1fr); }
    .tab-range b { padding-left: 58px; }
  }
</style>

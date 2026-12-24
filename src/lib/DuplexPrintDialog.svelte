<script>
  import { tick } from 'svelte';
  import './ui/tool-dialog.css';
  import SelectMenu from './ui/SelectMenu.svelte';
  import {
    DUPLEX_FILTERS, DUPLEX_SPEED_MODES, DUPLEX_CONCURRENCY, DUPLEX_STOPPED,
    isPrintableName, printableTabs, countByColor, filterTabs, excludeColors, verifySelection,
    exportDuplexBatch, mergeDuplex, duplexFileName, duplexColorNotes, formatEta
  } from './duplex-print.js';
  import { toggleTab } from './catalog-format.js';
  import { cleanError } from './catalog-batch.js';

  export let spreadsheetId = '';
  export let liveSync = true;
  export let readOnly = false;
  /** { gsheetPrintTabs, gsheetExportPdf?, exportLocalBatch?, cancelLocalExport?, gsheetClearTabColors, savePdfFile } */
  export let api = {};
  /** Đồng bộ nội dung đang sửa lên Google trước khi xuất. */
  export let prepare = async () => {};
  /** Gọi sau khi màu tab thay đổi để khung Excel cập nhật. */
  export let onchanged = () => {};

  const STEPS = [['select', 'Chọn sheet'], ['run', 'Xuất PDF'], ['done', 'Kết quả']];
  const PHASES = { prepare: 'Đang chuẩn bị dữ liệu', export: 'Đang xuất PDF', merge: 'Đang ghép PDF và chèn trang trắng', save: 'Đang lưu PDF', color: 'Đang bỏ màu đỏ của sheet đã xuất' };

  let dialog, heading, listBox;
  let step = 'select', busy = ''; // busy: '' | khóa của PHASES
  let sourceKey = '';

  // Bước 1
  let rawTabs = [], bookName = '', loading = false, loadError = '';
  let filter = 'red', query = '', digitsOnly = true, chosen = new Set(), anchor = '';
  let excluded = new Set(); // nhóm màu không in
  let speed = DUPLEX_CONCURRENCY, clearRed = true;

  // Bước 2
  let queue = [], exported = new Set(), cancelled = false, throttled = false, eta = '';
  let message = '', stopped = false;
  let cache = new Map(); // PDF đã xuất trong lượt này, để thử lại không phải làm từ đầu

  // Bước 3
  let result = null; // { bytes?, fileName, red, merged } – bytes bị bỏ sau khi lưu
  let savedPath = '', notes = [], warning = '';

  $: tabs = printableTabs(rawTabs, { includeNonNumeric: !digitsOnly });
  $: skippedCount = rawTabs.filter(t => !isPrintableName(t.name)).length;
  $: counts = countByColor(tabs);
  $: allowed = excludeColors(tabs, excluded);
  $: shown = filterTabs(allowed, filter, query);
  $: target = allowed.filter(t => chosen.has(t.id));
  $: allShownChosen = shown.length > 0 && shown.every(t => chosen.has(t.id));
  $: outside = target.length - shown.filter(t => chosen.has(t.id)).length;
  $: redChosen = target.filter(t => t.colorType === 'red').length;

  export async function show() {
    if (!dialog?.open) dialog?.showModal();
    if (busy) return;
    const key = `${liveSync ? 'gsheet' : 'local'}:${spreadsheetId}`;
    if (key !== sourceKey) {
      sourceKey = key;
      rawTabs = []; bookName = ''; chosen = new Set(); excluded = new Set(); digitsOnly = true;
      discard();
    } else if (result?.bytes) {
      return; // PDF đã ghép nhưng chưa lưu: giữ nguyên để người dùng lưu hoặc bỏ.
    }
    if (result) chosen = new Set(); // Lượt trước đã lưu xong: không chọn lại sheet vừa xuất.
    discard();
    step = 'select'; query = ''; anchor = '';
    await loadTabs();
    if (!chosen.size) pickDefault();
  }

  function discard() {
    result = null; savedPath = ''; notes = []; warning = '';
    queue = []; exported = new Set(); cache = new Map(); message = ''; stopped = false;
  }

  function close() {
    if (busy) return;
    dialog?.close();
  }

  async function goTo(next) {
    step = next;
    await tick();
    heading?.focus();
  }

  async function backToSelect() {
    const finished = !!result;
    discard();
    if (finished) chosen = new Set();
    await goTo('select');
    await loadTabs();
    if (finished) pickDefault();
  }

  async function loadTabs() {
    const key = sourceKey;
    loading = true; loadError = '';
    try {
      const data = await api.gsheetPrintTabs(spreadsheetId);
      if (key !== sourceKey) return;
      bookName = data.name;
      rawTabs = data.tabs || [];
      const ids = new Set(rawTabs.map(t => t.id));
      chosen = new Set([...chosen].filter(id => ids.has(id)));
    } catch (e) {
      loadError = cleanError(e).message;
    } finally {
      loading = false;
    }
  }

  // Sheet đỏ là sheet chờ in nên được chọn sẵn; không có sheet đỏ thì để người dùng tự chọn.
  function pickDefault() {
    if (rawTabs.length && rawTabs.every(t => !isPrintableName(t.name))) digitsOnly = false;
    const red = filterTabs(excludeColors(printableTabs(rawTabs, { includeNonNumeric: !digitsOnly }), excluded), 'red');
    filter = red.length ? 'red' : 'all';
    chosen = new Set(red.map(t => t.id));
  }

  function toggle(e, tab) {
    chosen = toggleTab(chosen, shown, tab.id, e.currentTarget.checked, { shift: e.shiftKey, anchor });
    anchor = tab.id;
  }

  function toggleShown() {
    const next = new Set(chosen);
    for (const t of shown) if (allShownChosen) next.delete(t.id); else next.add(t.id);
    chosen = next;
  }

  // Màu bị loại không bao giờ được in, kể cả sheet đã chọn trước đó; bỏ loại thì lựa chọn cũ trở lại.
  function toggleExcluded(value) {
    const next = new Set(excluded);
    if (!next.delete(value)) next.add(value);
    excluded = next;
    if (next.has(filter)) filter = 'all';
  }

  function chooseRemaining() {
    filter = 'all'; query = '';
    chosen = new Set(allowed.map(t => t.id));
  }

  function dotColor(t) {
    return t.colorType === 'white' ? 'transparent' : t.color;
  }

  function stopExport() {
    cancelled = true;
    if (!liveSync) Promise.resolve(api.cancelLocalExport?.()).catch(() => {});
  }

  function checkStopped() { if (cancelled) throw Error(DUPLEX_STOPPED); }

  function markDone(id, etaMs) {
    exported.add(id); exported = exported;
    eta = formatEta(etaMs);
    tick().then(() => listBox?.querySelector(`[data-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: 'nearest' }));
  }

  async function start() {
    if (busy || !target.length) return;
    busy = 'prepare';
    cancelled = false; throttled = false; eta = ''; message = ''; stopped = false;
    queue = target; exported = new Set();
    await goTo('run');
    try {
      await prepare();
      checkStopped();
      const includeNonNumeric = !digitsOnly;
      const fresh = await api.gsheetPrintTabs(spreadsheetId);
      checkStopped();
      const freshTabs = printableTabs(fresh.tabs, { includeNonNumeric });
      const verified = new Map(verifySelection(queue, freshTabs, { includeNonNumeric }).map(t => [t.id, t]));
      // Giữ đúng thứ tự sheet hiện tại trong bảng tính.
      const selected = freshTabs.filter(t => verified.has(t.id));
      const recolored = selected.find(t => excluded.has(t.colorType));
      if (recolored) throw Error(`Sheet ${recolored.name} vừa đổi sang màu không in. Hãy quay lại để kiểm tra danh sách.`);
      queue = selected;

      busy = 'export';
      const pdfLib = import('pdf-lib');
      pdfLib.catch(() => {});
      let parts;
      if (liveSync) {
        parts = await exportDuplexBatch(selected, tab => api.gsheetExportPdf(spreadsheetId, tab.id), {
          concurrency: speed,
          cache,
          isCancelled: () => cancelled,
          onProgress: ev => {
            throttled = ev.throttled;
            if (cache.has(ev.tab.id)) markDone(ev.tab.id, ev.etaMs);
          },
        });
      } else {
        const startedAt = Date.now(), idByName = new Map(selected.map(t => [t.name, t.id]));
        parts = await api.exportLocalBatch(selected, ev => {
          if (cancelled) stopExport(); // Lệnh Dừng gửi đúng lúc Rust khởi động có thể đã bị xóa: gửi lại.
          if (idByName.has(ev.name)) markDone(idByName.get(ev.name), ((Date.now() - startedAt) / ev.done) * (ev.total - ev.done));
        }, speed, () => cancelled);
      }
      checkStopped();

      busy = 'merge'; eta = '';
      const { PDFDocument } = await pdfLib;
      const merged = await mergeDuplex(parts, PDFDocument, async () => {
        await new Promise(r => setTimeout(r));
        checkStopped();
      });
      checkStopped();
      cache = new Map();
      result = {
        bytes: merged.bytes,
        fileName: duplexFileName(fresh.name || bookName, merged.entries.length),
        red: clearRed && !readOnly ? selected.filter(t => t.colorType === 'red').map(t => ({ id: t.id, name: t.name, color: t.color })) : [],
        merged: { ...merged, bytes: null },
      };
      await goTo('done');
      busy = '';
      await save();
    } catch (e) {
      stopped = cancelled;
      message = cleanError(e).message;
    } finally {
      busy = ''; eta = '';
    }
  }

  // Màu tab chỉ đổi sau khi PDF đã được lưu thành công, và chỉ một lần.
  async function save() {
    if (!result?.bytes || busy) return;
    busy = 'save'; warning = '';
    try {
      const path = await api.savePdfFile(result.bytes, result.fileName);
      if (!path) return;
      savedPath = path;
      result = { ...result, bytes: null };
      if (!result.red.length) return;
      busy = 'color';
      try {
        notes = duplexColorNotes(await api.gsheetClearTabColors(spreadsheetId, result.red), { local: !liveSync });
      } catch (e) {
        warning = 'PDF đã lưu, nhưng chưa xác nhận được việc bỏ màu đỏ: ' + cleanError(e).message;
      }
      try { await onchanged(); } catch {}
    } catch (e) {
      warning = 'Không lưu được PDF: ' + cleanError(e).message + ' Nếu tệp cũ đang mở, hãy đóng tệp rồi lưu lại.';
    } finally {
      busy = '';
    }
  }
</script>

<dialog bind:this={dialog} class="tool-dialog" aria-labelledby="dp-title" on:cancel|preventDefault={close}>
  <div class="head">
    <h2 id="dp-title" tabindex="-1" bind:this={heading}>In 2 mặt</h2>
    <ol class="steps">
      {#each STEPS as [id, label], i}
        <li class:on={step === id} aria-current={step === id ? 'step' : undefined}><b>{i + 1}</b>{label}</li>
      {/each}
    </ol>
    <button type="button" class="x" aria-label="Đóng" title={busy ? 'Hãy đợi hoặc bấm Dừng trước khi đóng' : 'Đóng'} on:click={close} disabled={!!busy}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" /></svg>
    </button>
  </div>

  <div class="body">
    {#if step === 'select'}
      <p class="lead">Ghép các sheet đã chọn thành một PDF khổ A4. Hồ sơ lẻ trang được thêm một trang trắng để hồ sơ sau luôn bắt đầu ở mặt trước.</p>

      <div class="filters" role="group" aria-label="Lọc theo màu sheet">
        {#each DUPLEX_FILTERS as f (f.value)}
          {#if f.value === 'all' || (counts[f.value] && !excluded.has(f.value))}
            <button type="button" class:on={filter === f.value} aria-pressed={filter === f.value} on:click={() => (filter = f.value)}>
              {#if f.dot}<i class="dot" style:background={f.dot}></i>{/if}
              {f.label} {f.value === 'all' ? allowed.length : counts[f.value]}
            </button>
          {/if}
        {/each}
      </div>

      <div class="filters exclude" role="group" aria-label="Màu không in">
        <span>Không in màu:</span>
        {#each DUPLEX_FILTERS as f (f.value)}
          {#if f.value !== 'all' && counts[f.value]}
            <button type="button" class:off={excluded.has(f.value)} aria-pressed={excluded.has(f.value)} on:click={() => toggleExcluded(f.value)}>
              <i class="dot" style:background={f.dot}></i>
              {f.label} {counts[f.value]}
            </button>
          {/if}
        {/each}
        {#if allowed.length < tabs.length}
          <button type="button" class="rest" on:click={chooseRemaining} disabled={!allowed.length}>Chọn tất cả màu còn lại ({allowed.length})</button>
        {/if}
      </div>

      <div class="bar">
        <input type="search" bind:value={query} placeholder="Tìm số hộp, số hồ sơ…" aria-label="Tìm sheet" />
        <button type="button" on:click={toggleShown} disabled={!shown.length}>{allShownChosen ? 'Bỏ chọn' : 'Chọn'} tất cả ({shown.length})</button>
        {#if outside}<button type="button" on:click={() => (chosen = new Set())}>Bỏ chọn mọi màu</button>{/if}
        <button type="button" on:click={loadTabs} disabled={loading}>{loading ? 'Đang tải…' : 'Tải lại'}</button>
      </div>

      {#if loadError}<div class="note error" role="alert">Không tải được danh sách sheet: {loadError}</div>{/if}

      <div class="list pick" role="group" aria-label="Danh sách sheet">
        {#each shown as t (t.id)}
          <label class="tab" class:sel={chosen.has(t.id)}>
            <input type="checkbox" checked={chosen.has(t.id)} on:click={e => toggle(e, t)} />
            <i class="dot" style:background={dotColor(t)}></i>
            <span class="name" title={t.name}>{t.name}</span>
            {#if t.hidden}<small>ẩn</small>{/if}
          </label>
        {:else}
          <div class="none">{loading ? 'Đang tải danh sách sheet…' : query ? 'Không có sheet nào khớp từ khóa.' : filter === 'red' ? 'Không có sheet nào màu đỏ.' : 'Không có sheet nào phù hợp.'}</div>
        {/each}
      </div>
      <div class="bar small">
        <label><input type="checkbox" bind:checked={digitsOnly} /> Chỉ hiện sheet có tên bắt đầu bằng số{digitsOnly && skippedCount ? ` (đang ẩn ${skippedCount})` : ''}</label>
        <span class="tip">Giữ Shift khi bấm để chọn cả dãy.</span>
      </div>

      <fieldset class="opts two">
        <legend>Tùy chọn</legend>
        <label>
          <input type="checkbox" checked={clearRed && !readOnly} disabled={readOnly} on:change={e => (clearRed = e.currentTarget.checked)} />
          <span>Bỏ màu đỏ sau khi lưu PDF<small>{readOnly ? 'Bảng đang ở chế độ chỉ đọc nên không đổi được màu.' : 'Giúp nhận biết sheet đã xuất. Chỉ đổi khi PDF đã lưu xong.'}</small></span>
        </label>
        <div>
          <label class="speed">Tốc độ
            <SelectMenu bind:value={speed} options={DUPLEX_SPEED_MODES} ariaLabel="Tốc độ xuất PDF" width="120px" />
          </label>
          <small>{DUPLEX_SPEED_MODES.find(m => m.value === speed)?.hint}.</small>
        </div>
      </fieldset>
    {:else if step === 'run'}
      {#if busy}
        <div class="run" role="status">
          <div><b>{PHASES[busy]}{busy === 'export' ? ` ${exported.size}/${queue.length} sheet` : '…'}</b>{eta ? ` · còn ${eta}` : ''}</div>
          {#if busy === 'export'}
            <progress value={exported.size} max={queue.length || 1} aria-label="Tiến độ"></progress>
          {:else}
            <progress aria-label="Tiến độ"></progress>
          {/if}
          {#if throttled && busy === 'export'}<div class="wait">Google đang giới hạn tốc độ. App tự giảm tốc và chạy tiếp.</div>{/if}
          {#if busy === 'export' && !liveSync && !exported.size}<div>Đang mở Excel chạy ngầm, sheet đầu tiên có thể mất ít phút.</div>{/if}
        </div>
      {:else if message}
        <div class="note" class:error={!stopped} role="alert">
          <b>{stopped ? 'Đã dừng xuất PDF.' : 'Chưa xuất được PDF.'}</b> {stopped ? '' : message}
          Chưa có tệp nào được lưu và màu sheet giữ nguyên.
          {#if cache.size}{' '}{cache.size} sheet đã xuất xong sẽ không phải xuất lại.{/if}
        </div>
      {/if}
      <div class="list" bind:this={listBox}>
        {#each queue as t (t.id)}
          <div class="row" data-id={t.id}>
            <i class="dot" style:background={dotColor(t)}></i>
            <span class="name grow" title={t.name}>{t.name}{#if t.hidden}<small>ẩn</small>{/if}</span>
            <span class="chip" class:done={exported.has(t.id)}>{exported.has(t.id) ? 'Đã xuất' : busy ? 'Đang chờ' : 'Chưa xuất'}</span>
          </div>
        {/each}
      </div>
    {:else if result}
      {#if busy}
        <div class="note" role="status">{PHASES[busy]}…</div>
      {:else if savedPath}
        <div class="note ok" role="status"><b>Đã lưu PDF</b><div class="path">{savedPath}</div></div>
      {:else}
        <div class="note warn" role="status"><b>PDF đã ghép xong nhưng chưa lưu.</b> Bấm “Lưu PDF” để chọn nơi lưu. Màu sheet chưa thay đổi.</div>
      {/if}
      {#if warning}<div class="note error" role="alert">{warning}</div>{/if}

      <dl class="stats">
        <div><dt>Hồ sơ</dt><dd>{result.merged.entries.length}</dd></div>
        <div><dt>Tờ giấy cần in</dt><dd>{result.merged.sheets}</dd></div>
        <div><dt>Trang PDF</dt><dd>{result.merged.totalPages}</dd></div>
        <div><dt>Trang trắng đã thêm</dt><dd>{result.merged.blankPages}</dd></div>
      </dl>

      {#each notes as n}<p class="lead">{n}</p>{/each}
      {#if savedPath}<div class="note">Khi in, chọn khổ <b>A4</b>, <b>in 2 mặt</b> và <b>lật theo cạnh dài</b> (Flip on long edge).</div>{/if}

      <div class="list">
        {#each result.merged.entries as e}
          <div class="row">
            <span class="name" title={e.name}>{e.name}</span>
            <span class="what">{e.pages} trang</span>
            {#if e.blank}<span class="chip">Thêm 1 trang trắng</span>{/if}
          </div>
        {/each}
      </div>
    {/if}
  </div>

  <div class="foot">
    {#if step === 'select'}
      <span class="grow" role="status">
        {#if target.length}
          Đã chọn {target.length} sheet{redChosen && redChosen < target.length ? `, trong đó ${redChosen} sheet đỏ` : ''}{outside ? ` · ${outside} sheet không hiện trong bộ lọc` : ''}
        {:else}Chưa chọn sheet nào{/if}
      </span>
      <button type="button" on:click={close}>Hủy</button>
      <button type="button" class="main" on:click={start} disabled={!target.length || loading}>Xuất PDF {target.length || ''} sheet</button>
    {:else if step === 'run'}
      {#if busy}
        <span class="grow">{cancelled ? 'Đang dừng, vui lòng đợi…' : ''}</span>
        <button type="button" class="stop" on:click={stopExport} disabled={cancelled}>{cancelled ? 'Đang dừng…' : 'Dừng'}</button>
      {:else}
        <button type="button" on:click={backToSelect}>Quay lại</button>
        <span class="grow"></span>
        <button type="button" class="main" on:click={start}>{cache.size ? `Xuất tiếp ${queue.length - cache.size} sheet` : 'Thử lại'}</button>
      {/if}
    {:else}
      <button type="button" on:click={backToSelect} disabled={!!busy}>{result?.bytes ? 'Bỏ PDF này' : 'Xuất sheet khác'}</button>
      <span class="grow"></span>
      {#if result?.bytes}
        <button type="button" class="main" on:click={save} disabled={!!busy}>Lưu PDF</button>
      {:else}
        <button type="button" class="main" on:click={close} disabled={!!busy}>Xong</button>
      {/if}
    {/if}
  </div>
</dialog>

<style>
  .filters button{display:inline-flex;align-items:center;gap:6px}
  .exclude{align-items:center}
  .exclude .off,.exclude .off:hover{background:var(--ui-danger-soft);border-color:var(--ui-border-strong);color:var(--ui-danger);text-decoration:line-through}
  .exclude .rest{border-color:var(--ui-success);color:var(--ui-success);font-weight:600}
  .two{grid-template-columns:repeat(2,1fr)}
  .speed{align-items:center!important}
  .row .grow{width:auto}
  .path{margin-top:2px;overflow-wrap:anywhere;user-select:text}
  .note.ok{background:var(--ui-success-soft);color:var(--ui-success)}
  .stats{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin:0}
  .stats div{padding:9px 12px;border:1px solid var(--ui-border);border-radius:8px}
  .stats dt{font-size:var(--fs);font-weight:400;color:var(--ui-muted)}
  .stats dd{font-size:var(--fs-title);font-weight:700}
  @media (max-width:640px){.two{grid-template-columns:1fr}.stats{grid-template-columns:repeat(2,1fr)}}
</style>

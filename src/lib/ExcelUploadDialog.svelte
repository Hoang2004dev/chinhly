<script>
  import { tick } from 'svelte';
  import './ui/tool-dialog.css';
  import SelectMenu from './ui/SelectMenu.svelte';
  import { cleanError, formatDuration } from './catalog-batch.js';
  import { classifyFiles, filesInRange, normalizeTabList, uploadExcelFiles } from './excel-upload.js';
  import { readExcelBatchFile, selectExcelBatch } from './files.js';
  import { gsheetTabNames, gsheetUploadExcel } from './gsheet-api.js';
  import { WorkbookClient } from './workbook-client.js';

  /** Google Sheet đang mở; file luôn được đẩy vào đây. */
  export let currentId = '';
  export let currentName = '';
  /** Mở hộp thoại đăng nhập Google. */
  export let onlogin = () => {};
  /** Tải lại Google Sheet đang mở để hiện các tab mới. */
  export let onrefresh = async () => {};
  export let onstatus = () => {};

  const STEPS = [['select', 'Chọn file'], ['done', 'Kết quả']];
  const FILTERS = [['all', 'Tất cả'], ['new', 'Đẩy được'], ['dup', 'Trùng tên'], ['invalid', 'Không đẩy được']];
  const LABELS = { new: 'Đẩy được', exists: 'Đã có tab', repeat: 'Trùng tên', invalid: 'Không đẩy được', unknown: 'Chưa kiểm tra' };
  const CHIPS = { new: 'ready', exists: 'skipped', repeat: 'skipped', invalid: 'error' };
  const isDuplicate = f => f.status === 'exists' || f.status === 'repeat';

  let dialog, heading, listBox;
  let step = 'select';
  let dest = null, tabs = null, loading = false, loadError = '', needLogin = false, loadSerial = 0;
  let checking = null, skipped = 0;
  let files = [], chosen = new Set(), fromId = '', toId = '', filter = 'all', pickError = '';
  let starting = false, busy = false, cancelled = false, batch = [], results = new Map(), current = '', waitNote = '', message = '';
  let progress = { done: 0, total: 0 }, eta = '';

  $: list = classifyFiles(files, tabs);
  $: counts = {
    all: list.length, new: list.filter(f => f.status === 'new').length,
    dup: list.filter(isDuplicate).length, invalid: list.filter(f => f.status === 'invalid').length,
  };
  $: rows = filter === 'all' ? list : list.filter(f => filter === 'dup' ? isDuplicate(f) : f.status === filter);
  $: target = list.filter(f => f.status === 'new' && chosen.has(f.id));
  // Chưa đọc được tên tab thì vẫn cho bấm Đẩy; tên được kiểm tra ngay lúc đó.
  $: ready = tabs ? target : list.filter(f => f.status === 'unknown' && chosen.has(f.id));
  $: selectable = list.filter(f => f.status === 'new' || f.status === 'unknown');
  $: allChosen = selectable.length > 0 && selectable.every(f => chosen.has(f.id));
  $: fileOptions = files.map(f => ({ value: f.id, label: f.name }));
  $: range = filesInRange(list, fromId, toId);
  $: rangeNew = range.filter(f => f.status === 'new').length;
  $: rangeDup = range.filter(isDuplicate);
  $: done = [...results.values()].filter(r => r.status === 'ok').length;

  export async function open() {
    if (dialog.open || !currentId) return;
    // Giữ danh sách file nếu mở lại, nhưng luôn đọc lại tab vì chúng có thể đã đổi.
    step = 'select'; results = new Map(); message = ''; pickError = ''; filter = 'all';
    dialog.showModal();
    await loadTabs();
  }

  function close() { if (!busy) dialog.close(); }
  function clearDest() { checking = null; loadSerial++; dest = null; tabs = null; loading = false; loadError = ''; needLogin = false; }

  /** Chỉ đọc tên tab nếu chưa đọc; dùng chung lượt đang chạy. */
  function checkNames() { return tabs ? Promise.resolve() : checking || loadTabs(); }
  function loadTabs() {
    if (busy) return Promise.resolve();
    clearDest();
    return checking = readTabs();
  }

  async function readTabs() {
    const serial = loadSerial, id = currentId, name = currentName;
    loading = true;
    try {
      // Chỉ lấy tên và trạng thái ẩn (gồm cả tab ẩn, vì tên của chúng cũng không dùng lại được).
      const found = await gsheetTabNames(id);
      if (serial !== loadSerial) return;
      dest = { id, name }; tabs = normalizeTabList(found) || [];
    } catch (e) {
      if (serial !== loadSerial) return;
      const { code, message: text } = cleanError(e);
      loadError = text; needLogin = code === 'AUTH';
    } finally {
      if (serial === loadSerial) { loading = false; checking = null; }
    }
  }

  async function pick(folder) {
    pickError = '';
    try {
      const picked = await selectExcelBatch(folder);
      if (!picked) return;
      if (!picked.length) { pickError = 'Thư mục này không có file Excel nào. Ứng dụng không tìm trong thư mục con.'; return; }
      files = picked;
      chosen = new Set(picked.map(f => f.id));
      fromId = picked[0].id; toId = picked.at(-1).id; filter = 'all';
    } catch (e) { pickError = cleanError(e).message; }
  }

  function toggle(id) {
    const next = new Set(chosen);
    if (!next.delete(id)) next.add(id);
    chosen = next;
  }
  function toggleAll() { chosen = allChosen ? new Set() : new Set(selectable.map(f => f.id)); }

  // Đọc Excel trong luồng riêng và giải phóng ngay sau từng file.
  async function convert(bytes, tabName) {
    const book = new WorkbookClient();
    try {
      await book.open(bytes);
      return await book.readUpload(tabName);
    } finally { book.close(); }
  }

  async function upload() {
    if (!ready.length || starting || busy) return;
    const wanted = ready.length;
    starting = true;
    try { await checkNames(); await tick(); } finally { starting = false; }
    // Đọc tên lỗi thì lỗi đã hiện; trùng hết thì danh sách báo từng file.
    if (!dialog.open || !target.length || !dest) return;
    skipped = Math.max(0, wanted - target.length);
    busy = true; cancelled = false; message = ''; waitNote = ''; current = '';
    batch = target; results = new Map(); step = 'done';
    progress = { done: 0, total: batch.length };
    eta = formatDuration(batch.length * 3);
    const startedAt = Date.now(), { id, name } = dest;
    await tick();
    heading?.focus();
    try {
      const out = await uploadExcelFiles({
        files: batch, read: readExcelBatchFile, convert,
        send: data => gsheetUploadExcel(id, data),
        isCancelled: () => cancelled,
        onProgress: ev => {
          current = ev.tab?.id || '';
          if (ev.phase === 'wait') { waitNote = `Google đang bận – tự chờ ${Math.round(ev.waitMs / 1000)} giây rồi chạy tiếp.`; return; }
          waitNote = '';
          if (ev.phase === 'run') { tick().then(() => listBox?.querySelector('.running')?.scrollIntoView({ block: 'nearest' })); return; }
          results = results.set(ev.result.tab.id, ev.result);
          current = '';
          const count = ev.index + 1;
          progress = { done: count, total: ev.total };
          eta = formatDuration(((Date.now() - startedAt) / 1000 / count) * (ev.total - count));
        },
      });
      results = new Map(out.map(r => [r.tab.id, r]));
      const ok = out.filter(r => r.status === 'ok').length;
      onstatus(`Đã đẩy ${ok}/${out.length} file Excel lên ${name}.`);
      if (id === currentId && ok) {
        try { await onrefresh(); }
        catch (e) { message = 'Đã đẩy xong nhưng chưa hiện được tab mới. Hãy nhấn F5 để tải lại Google Sheet. ' + cleanError(e).message; }
      }
    } catch (e) {
      message = cleanError(e).message;
    } finally { busy = false; current = ''; waitNote = ''; }
  }

  // Đọc lại tab để những file vừa đẩy hiện là đã có.
  async function back() { step = 'select'; filter = 'all'; message = ''; await loadTabs(); }

  function chipOf(file, r) {
    if (current === file.id) return ['running', 'Đang đẩy…'];
    if (!r) return ['', 'Đang chờ'];
    if (r.status === 'ok') return ['done', 'Đã đẩy'];
    if (r.status === 'cancelled') return ['', 'Chưa chạy'];
    if (r.code === 'DUPLICATE') return ['skipped', 'Đã có tab'];
    return r.code === 'OUTCOME_UNKNOWN' ? ['warn', 'Cần kiểm tra'] : ['error', 'Lỗi'];
  }
</script>

<dialog bind:this={dialog} class="tool-dialog upload" aria-labelledby="eu-title" on:cancel|preventDefault={close}>
  <div class="head">
    <h2 id="eu-title" tabindex="-1" bind:this={heading}>Đẩy Excel lên Google Sheet</h2>
    <ol class="steps">
      {#each STEPS as [id, label], i}
        <li class:on={step === id} aria-current={step === id ? 'step' : undefined}><b>{i + 1}</b>{label}</li>
      {/each}
    </ol>
    <button type="button" class="x" aria-label="Đóng" title={busy ? 'Hãy bấm Dừng trước khi đóng' : 'Đóng'} on:click={close} disabled={busy}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" /></svg>
    </button>
  </div>

  <div class="body">
    {#if step === 'select'}
      <p class="lead">Mỗi file Excel thành một tab mới ở cuối Google Sheet đang mở, tên tab là tên file. File trùng tên tab đã có sẽ không được đẩy lại.</p>

      {#if loadError}
        <div class="note error" role="alert">{loadError}
          <button type="button" on:click={loadTabs} disabled={starting}>Thử lại</button>
          {#if needLogin}<button type="button" on:click={() => { dialog.close(); onlogin(); }}>Đăng nhập Google…</button>{/if}
        </div>
      {:else}
        <div class="small-note" role="status">
          Đẩy vào: <b>{currentName}</b>{#if loading} · đang kiểm tra tên tab…{:else if tabs} · {tabs.length} tab{/if}
        </div>
      {/if}

      <div class="bar">
        <button type="button" on:click={() => pick(true)}>Chọn thư mục…</button>
        <button type="button" on:click={() => pick(false)}>Chọn từng file…</button>
        {#if files.length}<button type="button" on:click={toggleAll} disabled={!selectable.length}>{allChosen ? 'Bỏ chọn tất cả' : `Chọn tất cả (${selectable.length})`}</button>{/if}
      </div>
      {#if pickError}<div class="note error" role="alert">{pickError}</div>{/if}

      {#if files.length}
        <div class="bar range">
          <label>Từ file <SelectMenu bind:value={fromId} options={fileOptions} ariaLabel="Từ file" placeholder="File đầu…" width="190px" /></label>
          <label>đến file <SelectMenu bind:value={toId} options={fileOptions} ariaLabel="Đến file" placeholder="File cuối…" width="190px" /></label>
          <button type="button" on:click={() => (chosen = new Set(range.map(f => f.id)))} disabled={!range.length}>Chọn dãy này ({range.length})</button>
          {#if tabs && rangeDup.length}<span class="dup">{rangeDup.length} file trùng tên, đẩy được {rangeNew}</span>{/if}
        </div>

        {#if counts.dup}
          <div class="note warn" role="alert"><b>{counts.dup} file bị trùng tên nên sẽ không được đẩy lên.</b> Muốn đẩy lại, hãy đổi tên file, hoặc đổi tên hay xóa tab cũ trên Google Sheet rồi mở lại hộp thoại này.</div>
        {/if}

        <div class="filters" role="group" aria-label="Lọc danh sách file">
          {#each FILTERS as [id, label]}
            {#if id === 'all' || counts[id]}
              <button type="button" class:on={filter === id} aria-pressed={filter === id} on:click={() => (filter = id)}>{label} {counts[id]}</button>
            {/if}
          {/each}
        </div>
      {/if}

      <div class="list">
        {#each rows as f (f.id)}
          {@const blocked = f.status !== 'new' && f.status !== 'unknown'}
          <label class="row" class:blocked>
            <input type="checkbox" checked={!blocked && chosen.has(f.id)} disabled={blocked} on:change={() => toggle(f.id)} />
            <span class="name" title={f.name}>{f.name}</span>
            <span class="what">{f.reason || 'Tab “' + f.tabName + '”'}</span>
            <span class="chip {CHIPS[f.status] || ''}">{LABELS[f.status]}</span>
          </label>
        {:else}
          <div class="none">{files.length ? 'Không có file nào trong nhóm này.' : 'Chọn một thư mục hoặc nhiều file Excel (.xlsx, .xlsm) để bắt đầu.'}</div>
        {/each}
      </div>
    {:else}
      {#if busy}
        <div class="run" role="status">
          <div><b>Đang đẩy {progress.done}/{progress.total} file</b> · còn khoảng {eta}</div>
          <progress value={progress.done} max={progress.total || 1} aria-label="Tiến độ"></progress>
          {#if waitNote}<div class="wait">{waitNote}</div>{/if}
        </div>
      {:else}
        <p class="lead" role="status">Đã đẩy <b>{done}/{batch.length}</b> file lên <b>{dest?.name}</b>.</p>
      {/if}
      {#if skipped}<div class="note warn" role="status">Đã bỏ qua {skipped} file vì trùng tên tab.</div>{/if}
      {#if message}<div class="note error" role="alert">{message}</div>{/if}
      <div class="list" bind:this={listBox}>
        {#each batch as f (f.id)}
          {@const r = results.get(f.id)}
          {@const [kind, label] = chipOf(f, r)}
          <div class="row" class:running={current === f.id}>
            <span class="name" title={f.name}>{f.name}</span>
            <span class="what">{r?.status === 'ok' ? r.report.warnings.join(' ') || 'Tab “' + r.report.name + '”' : r?.message || ''}</span>
            <span class="chip {kind}">{label}</span>
          </div>
        {/each}
      </div>
    {/if}
  </div>

  <div class="foot">
    {#if busy}
      <span class="grow">Dừng sẽ có hiệu lực sau file đang chạy.</span>
      <button type="button" class="stop" on:click={() => (cancelled = true)} disabled={cancelled}>{cancelled ? 'Đang dừng…' : 'Dừng'}</button>
    {:else if step === 'select'}
      <span class="grow" role="status">{!files.length ? '' : ready.length ? `Sẽ đẩy ${ready.length} file` : 'Chưa chọn file nào đẩy được'}</span>
      <button type="button" on:click={close}>Hủy</button>
      <button type="button" class="main" on:click={upload} disabled={!ready.length || starting}>{starting ? 'Đang kiểm tra tên…' : `Đẩy ${ready.length || ''} file lên`}</button>
    {:else}
      <button type="button" on:click={back}>Đẩy file khác</button>
      <span class="grow"></span>
      <button type="button" class="main" on:click={close}>Xong</button>
    {/if}
  </div>
</dialog>

<style>
  .small-note { color: var(--ui-muted); font-size: var(--fs); }
  .dup { color: var(--ui-warm); font-weight: 600; font-size: var(--fs); }
  .row .name { width: 210px; }
  label.row { cursor: pointer; }
  label.row.blocked { cursor: default; background: var(--ui-ribbon); }
  .row.blocked .name { color: var(--ui-muted); }
</style>

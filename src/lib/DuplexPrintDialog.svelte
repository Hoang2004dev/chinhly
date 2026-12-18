<script>
  import {
    DUPLEX_FILTERS, DUPLEX_SPEED_MODES, DUPLEX_CONCURRENCY,
    printableTabs, countByColor, filterTabs, verifySelection,
    exportDuplexBatch, mergeDuplex, duplexLogLine, duplexFileName, duplexSummary, formatEta
  } from './duplex-print.js';

  export let spreadsheetId = '';
  export let liveSync = true;
  export let readOnly = false;
  /** { gsheetPrintTabs, gsheetExportPdf?, exportLocalBatch?, cancelLocalExport?, gsheetClearTabColors, savePdfFile } */
  export let api = {};
  /** Đồng bộ nội dung đang sửa lên Google trước khi xuất. */
  export let prepare = async () => {};
  /** Gọi sau khi màu tab thay đổi để khung Excel cập nhật. */
  export let onchanged = () => {};

  let dialog, tabs = [], bookName = '', filter = 'red', query = '', chosen = new Set();
  let speed = DUPLEX_CONCURRENCY;
  let running = false, loading = false, cancelled = false, progress = 0;
  let status = '', statusError = false, statusSuccess = false;
  let etaText = '', throttled = false;
  let log = [], logBox, showLog = false;
  let pending = null; // { bytes, fileName, red, selected, merged } chờ lưu
  let savedPath = '';
  let lastClickedIdx = -1;

  $: counts = countByColor(tabs);
  $: shown = filterTabs(tabs, filter, query);
  $: chosenCount = chosen.size;
  $: allShownChosen = shown.length > 0 && shown.every(t => chosen.has(t.id));

  export async function show() {
    if (!dialog?.open) dialog?.showModal();
    if (!running) await reload();
  }

  function close() {
    if (running) return;
    dialog?.close();
  }

  function setStatus(text, { error = false, success = false } = {}) {
    status = text;
    statusError = error;
    statusSuccess = success;
  }

  function addLog(line) {
    log = [...log, line];
    queueMicrotask(() => { if (logBox) logBox.scrollTop = logBox.scrollHeight; });
  }

  async function reload() {
    loading = true;
    try {
      const data = await api.gsheetPrintTabs(spreadsheetId);
      bookName = data.name;
      tabs = printableTabs(data.tabs);
      const ids = new Set(tabs.map(t => t.id));
      chosen = new Set([...chosen].filter(id => ids.has(id)));
      lastClickedIdx = -1;
      if (!statusSuccess) setStatus('Chọn bộ lọc màu và các sheet cần xuất PDF in hai mặt.');
    } catch (e) {
      setStatus('Lỗi tải danh sách: ' + (e?.message || e), { error: true });
    } finally {
      loading = false;
    }
  }

  function selectFilter(nextFilter) {
    if (running || filter === nextFilter) return;
    filter = nextFilter;
    chosen = new Set();
    query = '';
    lastClickedIdx = -1;
    setStatus('Đã đổi bộ lọc. Hãy chọn sheet cần in.');
  }

  function handleRowToggle(idx, id, checked, shiftKey) {
    const next = new Set(chosen);
    if (shiftKey && lastClickedIdx >= 0 && lastClickedIdx < shown.length) {
      const start = Math.min(lastClickedIdx, idx);
      const end = Math.max(lastClickedIdx, idx);
      for (let i = start; i <= end; i++) {
        checked ? next.add(shown[i].id) : next.delete(shown[i].id);
      }
    } else {
      checked ? next.add(id) : next.delete(id);
    }
    lastClickedIdx = idx;
    chosen = next;
  }

  function selectShown() {
    chosen = new Set([...chosen, ...shown.map(t => t.id)]);
  }

  function selectAllByColor() {
    chosen = new Set(filterTabs(tabs, filter).map(t => t.id));
  }

  function clearSelection() {
    chosen = new Set();
    lastClickedIdx = -1;
  }

  const dotColor = t => {
    if (t.colorType === 'red') return '#dc2626';
    if (t.colorType === 'green') return '#16a34a';
    if (t.colorType === 'white' || !t.color) return '#cbd5e1';
    return t.color;
  };

  function stopExport() {
    cancelled = true;
    if (!liveSync) {
      try { api.cancelLocalExport?.(); } catch {}
    }
  }

  async function start() {
    if (running || !chosen.size) return;
    running = true;
    cancelled = false;
    progress = 0;
    etaText = '';
    throttled = false;
    log = [];
    showLog = true;
    pending = null;
    savedPath = '';
    try {
      setStatus(liveSync ? 'Đang đồng bộ nội dung đang sửa…' : 'Đang chuẩn bị dữ liệu tệp Excel cục bộ…');
      await prepare();
      setStatus('Đang kiểm tra danh sách sheet…');
      const fresh = await api.gsheetPrintTabs(spreadsheetId);
      // Giữ đúng thứ tự sheet trong bảng tính.
      const ordered = printableTabs(fresh.tabs).filter(t => chosen.has(t.id));
      const wanted = tabs.filter(t => chosen.has(t.id));
      if (ordered.length !== wanted.length) throw Error('Một số sheet đã bị xóa hoặc đổi tên. Hãy tải lại danh sách.');
      const selected = verifySelection(wanted, printableTabs(fresh.tabs));
      const order = new Map(ordered.map((t, i) => [t.id, i]));
      selected.sort((a, b) => order.get(a.id) - order.get(b.id));

      // Tải trước thư viện pdf-lib song song với quá trình xuất PDF.
      const pdfLibPromise = import('pdf-lib');

      const startedAt = Date.now();
      let parts;
      if (liveSync) {
        setStatus(`Đang xuất 0/${selected.length} sheet (${speed} luồng)…`);
        parts = await exportDuplexBatch(
          selected,
          tab => api.gsheetExportPdf(spreadsheetId, tab.id),
          {
            concurrency: speed,
            isCancelled: () => cancelled,
            onProgress: ev => {
              progress = Math.round((ev.done / ev.total) * 90);
              throttled = ev.throttled;
              etaText = formatEta(ev.etaMs);
              if (ev.throttled && ev.done < ev.total) {
                setStatus(`Google đang giới hạn tốc độ – tự giảm còn 1 luồng (${ev.done}/${ev.total}): ${ev.tab.name}`);
              } else {
                setStatus(`Đang xuất ${ev.done}/${ev.total}: ${ev.tab.name}`);
              }
            },
          }
        );
      } else {
        setStatus(`Đang mở Excel cục bộ để xuất ${selected.length} sheet…`);
        parts = await api.exportLocalBatch(selected, ev => {
          progress = Math.round((ev.done / ev.total) * 90);
          const elapsed = Date.now() - startedAt;
          const etaMs = ev.done < ev.total ? (elapsed / ev.done) * (ev.total - ev.done) : 0;
          etaText = formatEta(etaMs);
          setStatus(`Đang xuất ${ev.done}/${ev.total}: ${ev.name}`);
        });
      }
      if (cancelled) throw Error('Đã dừng theo yêu cầu.');

      etaText = '';
      setStatus('Đang ghép PDF và chèn trang trắng cho hồ sơ lẻ trang…');
      const { PDFDocument } = await pdfLibPromise;
      const merged = await mergeDuplex(parts, PDFDocument, entry => addLog(duplexLogLine(entry)));
      const totalSec = ((Date.now() - startedAt) / 1000).toFixed(1);
      progress = 100;
      pending = {
        bytes: merged.bytes,
        fileName: duplexFileName(fresh.name || bookName, merged.entries.length),
        red: selected.filter(t => t.colorType === 'red').map(t => ({ id: t.id, name: t.name, color: t.color })),
        selected: selected.length,
        merged,
      };
      addLog('────────────────────────────────────────');
      addLog(`Hoàn tất xuất ${merged.entries.length} hồ sơ trong ${totalSec} giây. Mỗi hồ sơ bắt đầu ở mặt trước.`);
      running = false;
      await savePending();
    } catch (e) {
      setStatus('Lỗi xuất PDF: ' + (e?.message || e) + '\nKhông đổi màu sheet do xuất PDF chưa hoàn tất.', { error: true });
      addLog('Đã dừng xuất PDF. Không đổi màu sheet.');
    } finally {
      running = false;
      etaText = '';
    }
  }

  // Chỉ chuyển tab đỏ sang trắng sau khi PDF đã được lưu thành công (một lần).
  async function savePending() {
    if (!pending || running) return;
    running = true;
    try {
      const path = await api.savePdfFile(pending.bytes, pending.fileName);
      if (!path) {
        setStatus('PDF đã ghép xong nhưng chưa lưu. Bấm “Lưu PDF” để lưu; màu tab chưa thay đổi.');
        return;
      }
      savedPath = path;
      const job = pending;
      pending = null;
      let colors = null, warning = '';
      if (job.red.length && !( !liveSync && readOnly )) {
        try {
          setStatus('Đã lưu PDF. Đang cập nhật màu tab…');
          colors = await api.gsheetClearTabColors(spreadsheetId, job.red);
          addLog(`Đã chuyển trắng: ${colors.cleared.length} sheet.`);
          if (colors.kept.length) addLog('Giữ nguyên màu: ' + colors.kept.join('; '));
          if (colors.skipped.length) addLog('Bỏ qua: ' + colors.skipped.join('; '));
          if (!liveSync && colors.cleared.length) {
            warning = '\nNhấn Ctrl+S để lưu thay đổi màu tab vào tệp Excel cục bộ.';
          }
        } catch (e) {
          warning = '\nChưa xác nhận được kết quả đổi màu: ' + (e?.message || e);
          addLog('PDF đã lưu nhưng lỗi đổi màu: ' + (e?.message || e));
        }
      } else {
        colors = { cleared: [], kept: job.red.map(r => r.name), skipped: [] };
        if (!liveSync && readOnly && job.red.length) {
          warning = '\nTệp Excel đang ở chế độ chỉ đọc nên không đổi màu tab.';
        }
      }
      chosen = new Set();
      lastClickedIdx = -1;
      await reload();
      try { await onchanged(); } catch {}
      setStatus(
        duplexSummary({ selected: job.selected, merged: job.merged, colors, nonRed: job.selected - job.red.length, redLeft: counts.red }) + warning,
        { success: !warning, error: !!warning }
      );
    } catch (e) {
      setStatus('Lỗi lưu PDF: ' + (e?.message || e) + '\nMàu tab chưa thay đổi.', { error: true });
    } finally {
      running = false;
    }
  }
</script>

<dialog bind:this={dialog} class="duplex" aria-label="In sheet hai mặt" on:cancel|preventDefault={close}>
  <header class="dp-head">
    <div class="head-left">
      <div class="head-title-row">
        <span class="title-icon" aria-hidden="true">
          <svg width="18" height="18" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
            <path d="M4.5 5.5V2h7v3.5" />
            <rect x="2" y="5.5" width="12" height="6" rx="1.2" />
            <path d="M4.5 9.5h7V14h-7z" />
          </svg>
        </span>
        <h2>In sheet hai mặt</h2>
        <span class="source-badge" class:live={liveSync}>{liveSync ? 'Google Sheet' : 'Excel cục bộ'}</span>
        {#if bookName}
          <span class="book-badge" title={bookName}>{bookName}</span>
        {/if}
      </div>
      <p class="desc">
        Khổ A4 dọc · Vừa chiều rộng · Tự chèn 1 trang trắng sau hồ sơ lẻ trang · Chỉ xóa màu đỏ sau khi lưu PDF.
      </p>
    </div>
    <button type="button" class="close-x" title="Đóng" aria-label="Đóng" on:click={close} disabled={running}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true">
        <path d="M4 4l8 8M12 4l-8 8" />
      </svg>
    </button>
  </header>

  <div class="dp-body">
    <div class="filter-bar" role="group" aria-label="Lọc theo màu sheet">
      {#each DUPLEX_FILTERS as f (f.value)}
        <button
          type="button"
          class="filter-chip"
          class:active={filter === f.value}
          disabled={running}
          title={f.fullLabel}
          on:click={() => selectFilter(f.value)}
        >
          {#if f.dot}
            <span class="color-dot" class:white-dot={f.value === 'white'} style:background={f.dot} aria-hidden="true"></span>
          {:else}
            <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <path d="M2 5.5 8 2.5l6 3-6 3-6-3Z" />
              <path d="M2 8.5 8 11.5l6-3" />
              <path d="M2 11.5 8 14.5l6-3" />
            </svg>
          {/if}
          <span>{f.label}</span>
          <span class="chip-count">{counts[f.value]}</span>
        </button>
      {/each}
    </div>

    <div class="controls-row">
      <div class="search-wrap">
        <svg class="search-ico" width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true">
          <circle cx="7" cy="7" r="4.5" />
          <path d="M10.5 10.5 14 14" />
        </svg>
        <input
          type="text"
          placeholder="Tìm số hộp, số hồ sơ…"
          bind:value={query}
          disabled={running}
          aria-label="Tìm sheet"
        />
        {#if query && !running}
          <button type="button" class="clear-q" title="Xóa từ khóa" aria-label="Xóa từ khóa" on:click={() => (query = '')}>
            <svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true">
              <path d="M4 4l8 8M12 4l-8 8" />
            </svg>
          </button>
        {/if}
      </div>

      <div class="toolbar">
        {#if query.trim()}
          <button type="button" on:click={selectShown} disabled={running || !shown.length} title="Chọn thêm các sheet đang khớp từ khóa tìm kiếm">
            <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <path d="M3 8.5 6.2 11.5 13 4.5" />
            </svg>
            <span>Chọn kết quả ({shown.length})</span>
          </button>
        {:else}
          <button type="button" on:click={selectAllByColor} disabled={running || !shown.length || allShownChosen} title="Chọn toàn bộ sheet thuộc bộ lọc hiện tại">
            <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <rect x="2.5" y="2.5" width="11" height="11" rx="2" />
              <path d="M5.2 8.2 7.2 10.2 11 6" />
            </svg>
            <span>Chọn tất cả</span>
          </button>
        {/if}
        <button type="button" on:click={clearSelection} disabled={running || !chosenCount} title="Bỏ chọn toàn bộ">
          <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true">
            <rect x="2.5" y="2.5" width="11" height="11" rx="2" />
            <path d="M5.5 8h5" />
          </svg>
          <span>Bỏ chọn</span>
        </button>
        <button type="button" on:click={reload} disabled={running || loading} title="Tải lại danh sách sheet từ Google">
          <svg class:spin={loading} width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M13.5 8a5.5 5.5 0 1 1-1.4-3.7" />
            <path d="M13.5 2.5v2.8h-2.8" />
          </svg>
          <span>{loading ? 'Đang tải…' : 'Tải lại'}</span>
        </button>
      </div>
    </div>

    <div class="list-wrap">
      <div class="list" role="list">
        {#each shown as t, idx (t.id)}
          {@const isSelected = chosen.has(t.id)}
          <label class="row" class:selected={isSelected} role="listitem">
            <span class="row-accent" style:background={dotColor(t)} aria-hidden="true"></span>
            <input
              type="checkbox"
              checked={isSelected}
              disabled={running}
              on:click={e => {
                if (e.shiftKey) {
                  e.preventDefault();
                  handleRowToggle(idx, t.id, !isSelected, true);
                }
              }}
              on:change={e => handleRowToggle(idx, t.id, e.currentTarget.checked, false)}
            />
            <span class="name" class:red={t.colorType === 'red'} class:green={t.colorType === 'green'}>{t.name}</span>
            {#if t.hidden}
              <span class="hidden-tag" title="Sheet đang ẩn trong Google Sheets">
                <svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                  <path d="M2 8s2.2-4 6-4 6 4 6 4-2.2 4-6 4-6-4-6-4Z" />
                  <path d="M2.5 2.5l11 11" />
                </svg>
                <span>Ẩn</span>
              </span>
            {/if}
          </label>
        {:else}
          <div class="empty-state">
            <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z" />
              <path d="M14 2v6h6" />
              <path d="M9 14h6" />
            </svg>
            <span>{loading ? 'Đang tải danh sách sheet…' : 'Không có sheet nào phù hợp với bộ lọc.'}</span>
          </div>
        {/each}
      </div>

      <div class="list-foot">
        <span>Hiển thị <strong>{shown.length}</strong> sheet · Đã chọn <strong>{chosenCount}</strong> sheet</span>
        <span class="hint">Giữ Shift khi tích để chọn nhanh theo khoảng</span>
      </div>
    </div>

    {#if running || progress > 0}
      <div class="progress-block">
        <div class="progress-meta">
          <span class="progress-pct">{progress}%</span>
          {#if etaText && running}
            <span class="progress-eta">Còn {etaText}</span>
          {/if}
          {#if throttled && running}
            <span class="throttle-pill">Tự giảm tốc để tránh giới hạn Google</span>
          {/if}
        </div>
        <div class="progress-track" role="progressbar" aria-valuenow={progress} aria-valuemin="0" aria-valuemax="100">
          <div class="progress-fill" class:done={progress === 100} style:width={`${progress}%`}></div>
        </div>
      </div>
    {/if}

    {#if status}
      <div class="status-box" class:error={statusError} class:success={statusSuccess}>
        <span class="status-ico" aria-hidden="true">
          {#if statusError}
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">
              <circle cx="8" cy="8" r="6.2" />
              <path d="M8 5v3.5M8 11h.01" />
            </svg>
          {:else if statusSuccess}
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
              <circle cx="8" cy="8" r="6.2" />
              <path d="M5.2 8.2 7.2 10.2 11 6" />
            </svg>
          {:else}
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round">
              <circle cx="8" cy="8" r="6.2" />
              <path d="M8 7.2v3.6M8 5h.01" />
            </svg>
          {/if}
        </span>
        <div class="status-text">{status}</div>
      </div>
    {/if}

    {#if savedPath}
      <div class="saved-box" title={savedPath}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M9.5 2H4a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h8a1 1 0 0 0 1-1V5.5L9.5 2Z" />
          <path d="M9.5 2v3.5H13" />
          <path d="M6 10l1.5 1.5L10.5 8.5" />
        </svg>
        <span class="saved-path">{savedPath}</span>
      </div>
    {/if}

    {#if log.length > 0}
      <div class="log-section">
        <button type="button" class="log-toggle" on:click={() => (showLog = !showLog)}>
          <svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" class:rotated={showLog} aria-hidden="true">
            <path d="M6 4l4 4-4 4" />
          </svg>
          <span>Nhật ký xuất ({log.length} dòng)</span>
        </button>
        {#if showLog}
          <div class="log" bind:this={logBox}>{log.join('\n')}</div>
        {/if}
      </div>
    {/if}
  </div>

  <footer class="dp-foot">
    {#if liveSync}
      <div class="speed-group" role="group" aria-label="Tốc độ xuất PDF">
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M8.8 2 3.5 9h4.2l-.5 5 5.3-7H8.3L8.8 2Z" />
        </svg>
        <span class="speed-lbl">Tốc độ:</span>
        <div class="speed-pills">
          {#each DUPLEX_SPEED_MODES as mode (mode.value)}
            <button
              type="button"
              class:active={speed === mode.value}
              disabled={running}
              title={mode.hint}
              on:click={() => (speed = mode.value)}
            >
              {mode.label}
            </button>
          {/each}
        </div>
      </div>
    {:else}
      <div class="speed-group">
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <rect x="2" y="3" width="12" height="10" rx="1.5" />
          <path d="M5 7h6M5 10h4" />
        </svg>
        <span class="speed-lbl">Xuất trực tiếp bằng Excel cục bộ</span>
      </div>
    {/if}

    <div class="foot-actions">
      {#if running && !pending}
        <button type="button" class="btn-stop" on:click={stopExport} disabled={cancelled}>
          <svg width="13" height="13" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true">
            <rect x="3.5" y="3.5" width="9" height="9" rx="1.5" />
          </svg>
          <span>{cancelled ? 'Đang dừng…' : 'Dừng'}</span>
        </button>
      {:else}
        <button type="button" class="btn-cancel" on:click={close} disabled={running}>Đóng</button>
      {/if}

      {#if pending && !running}
        <button type="button" class="btn-primary" on:click={savePending}>
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M3 13h10M8 2.5v7.5m0 0-3-3m3 3 3-3" />
          </svg>
          <span>Lưu PDF</span>
        </button>
      {:else}
        <button type="button" class="btn-primary" on:click={start} disabled={running || !chosenCount}>
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M4.5 5.5V2h7v3.5" />
            <rect x="2" y="5.5" width="12" height="6" rx="1" />
            <path d="M4.5 9.5h7V14h-7z" />
          </svg>
          <span>{running ? 'Đang xuất PDF…' : `Xuất PDF (${chosenCount})`}</span>
        </button>
      {/if}
    </div>
  </footer>
</dialog>

<style>
  .duplex {
    width: min(740px, 95vw);
    max-height: 92vh;
    padding: 0;
    border: 1px solid #b8c7d5;
    border-radius: 12px;
    background: #fff;
    color: #1e293b;
    font: 13px/1.45 "Segoe UI", system-ui, -apple-system, sans-serif;
    box-shadow: 0 24px 60px #0f172a42;
    box-sizing: border-box;
  }

  .duplex[open] {
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }

  .duplex::backdrop {
    background: #0f172a66;
  }

  .dp-head {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 12px;
    padding: 14px 18px 12px;
    border-bottom: 1px solid #e2e8f0;
    background: #f8fafc;
  }

  .head-left {
    min-width: 0;
    flex: 1;
  }

  .head-title-row {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }

  .title-icon {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 28px;
    height: 28px;
    border-radius: 7px;
    background: #e6f4ea;
    color: #15803d;
    flex-shrink: 0;
  }

  h2 {
    margin: 0;
    font-size: 16px;
    font-weight: 700;
    color: #0f172a;
    letter-spacing: -0.01em;
  }

  .source-badge {
    font-size: 11.5px;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 99px;
    background: #e0f2fe;
    color: #0369a1;
    white-space: nowrap;
  }

  .source-badge.live {
    background: #dcfce7;
    color: #15803d;
  }

  .book-badge {
    max-width: 260px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-size: 11.5px;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 99px;
    background: #e2e8f0;
    color: #334155;
  }

  .desc {
    margin: 5px 0 0;
    color: #64748b;
    font-size: 12px;
  }

  .close-x {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 28px;
    height: 28px;
    padding: 0;
    border: 1px solid transparent;
    border-radius: 6px;
    background: transparent;
    color: #64748b;
    cursor: pointer;
    flex-shrink: 0;
  }

  .close-x:hover:enabled {
    background: #e2e8f0;
    color: #0f172a;
    border-color: transparent;
  }

  .dp-body {
    display: flex;
    flex-direction: column;
    gap: 10px;
    padding: 14px 18px;
    overflow: auto;
    flex: 1;
    min-height: 0;
  }

  .filter-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
  }

  .filter-chip {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 5px 10px;
    border: 1px solid #cbd5e1;
    border-radius: 99px;
    background: #fff;
    color: #334155;
    font-size: 12.5px;
    font-weight: 500;
    cursor: pointer;
    transition: background 0.12s, border-color 0.12s, color 0.12s;
  }

  .filter-chip:hover:enabled {
    background: #f1f5f9;
    border-color: #94a3b8;
  }

  .filter-chip.active {
    background: #ecfdf5;
    border-color: #16a34a;
    color: #166534;
    font-weight: 600;
  }

  .color-dot {
    width: 9px;
    height: 9px;
    border-radius: 50%;
    flex-shrink: 0;
  }

  .color-dot.white-dot {
    border: 1.5px solid #94a3b8;
  }

  .chip-count {
    font-size: 11.5px;
    font-weight: 600;
    padding: 0 6px;
    border-radius: 99px;
    background: #f1f5f9;
    color: #475569;
    font-variant-numeric: tabular-nums;
  }

  .filter-chip.active .chip-count {
    background: #dcfce7;
    color: #15803d;
  }

  .controls-row {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
  }

  .search-wrap {
    position: relative;
    flex: 1 1 220px;
    display: flex;
    align-items: center;
  }

  .search-ico {
    position: absolute;
    left: 10px;
    color: #64748b;
    pointer-events: none;
  }

  .search-wrap input {
    width: 100%;
    padding: 6px 28px 6px 30px;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    background: #fff;
    font-size: 13px;
    color: #0f172a;
  }

  .search-wrap input:focus {
    outline: none;
    border-color: #16a34a;
    box-shadow: 0 0 0 2px #16a34a22;
  }

  .clear-q {
    position: absolute;
    right: 6px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 20px;
    height: 20px;
    padding: 0;
    border: 0;
    border-radius: 4px;
    background: transparent;
    color: #64748b;
  }

  .clear-q:hover:enabled {
    background: #e2e8f0;
    color: #0f172a;
  }

  .toolbar {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
  }

  .toolbar button {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 6px 10px;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    background: #f8fafc;
    color: #334155;
    font-size: 12.5px;
    font-weight: 500;
    cursor: pointer;
  }

  .toolbar button:hover:enabled {
    background: #eef2f6;
    border-color: #94a3b8;
    color: #0f172a;
  }

  .spin {
    animation: dp-spin 0.8s linear infinite;
  }

  @keyframes dp-spin {
    to { transform: rotate(360deg); }
  }

  .list-wrap {
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    overflow: hidden;
    background: #fff;
  }

  .list {
    height: 230px;
    overflow: auto;
  }

  .row {
    display: flex;
    align-items: center;
    gap: 10px;
    padding: 7px 12px 7px 0;
    border-bottom: 1px solid #f1f5f9;
    cursor: pointer;
    user-select: none;
    transition: background 0.1s;
  }

  .row:last-child {
    border-bottom: 0;
  }

  .row:hover {
    background: #f8fafc;
  }

  .row.selected {
    background: #f0fdf4;
  }

  .row-accent {
    width: 4px;
    align-self: stretch;
    flex-shrink: 0;
    border-radius: 0 2px 2px 0;
  }

  .row input[type="checkbox"] {
    width: 15px;
    height: 15px;
    margin: 0;
    accent-color: #16a34a;
    cursor: pointer;
    flex-shrink: 0;
  }

  .name {
    font-weight: 600;
    color: #1e293b;
    flex: 1;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }

  .name.red {
    color: #b91c1c;
  }

  .name.green {
    color: #15803d;
  }

  .hidden-tag {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 1px 7px;
    border-radius: 99px;
    background: #f1f5f9;
    color: #64748b;
    font-size: 11px;
    font-weight: 500;
    flex-shrink: 0;
  }

  .empty-state {
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    gap: 8px;
    height: 100%;
    padding: 24px 12px;
    color: #64748b;
    text-align: center;
  }

  .list-foot {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    flex-wrap: wrap;
    padding: 6px 12px;
    border-top: 1px solid #e2e8f0;
    background: #f8fafc;
    font-size: 12px;
    color: #475569;
  }

  .list-foot strong {
    color: #0f172a;
    font-variant-numeric: tabular-nums;
  }

  .hint {
    color: #94a3b8;
    font-size: 11.5px;
  }

  .progress-block {
    display: flex;
    flex-direction: column;
    gap: 5px;
  }

  .progress-meta {
    display: flex;
    align-items: center;
    gap: 10px;
    font-size: 12px;
  }

  .progress-pct {
    font-weight: 700;
    color: #15803d;
    font-variant-numeric: tabular-nums;
  }

  .progress-eta {
    color: #475569;
    font-variant-numeric: tabular-nums;
  }

  .throttle-pill {
    margin-left: auto;
    padding: 1px 8px;
    border-radius: 99px;
    background: #fef3c7;
    color: #92400e;
    font-size: 11.5px;
    font-weight: 500;
  }

  .progress-track {
    height: 8px;
    border-radius: 99px;
    background: #e2e8f0;
    overflow: hidden;
  }

  .progress-fill {
    height: 100%;
    border-radius: 99px;
    background: #16a34a;
    transition: width 0.2s ease;
  }

  .progress-fill.done {
    background: #15803d;
  }

  .status-box {
    display: flex;
    align-items: flex-start;
    gap: 8px;
    padding: 8px 11px;
    border-radius: 7px;
    border: 1px solid #e2e8f0;
    background: #f8fafc;
    color: #334155;
    font-size: 12.5px;
    line-height: 1.5;
  }

  .status-box.error {
    background: #fef2f2;
    border-color: #fecaca;
    color: #b91c1c;
  }

  .status-box.success {
    background: #f0fdf4;
    border-color: #bbf7d0;
    color: #166534;
  }

  .status-ico {
    display: inline-flex;
    margin-top: 2px;
    flex-shrink: 0;
  }

  .status-text {
    white-space: pre-wrap;
    font-weight: 500;
    min-width: 0;
    flex: 1;
  }

  .saved-box {
    display: flex;
    align-items: center;
    gap: 7px;
    padding: 7px 10px;
    border-radius: 6px;
    background: #eff6ff;
    border: 1px solid #bfdbfe;
    color: #1d4ed8;
    font-size: 12px;
  }

  .saved-box svg {
    flex-shrink: 0;
  }

  .saved-path {
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }

  .log-section {
    display: flex;
    flex-direction: column;
    gap: 5px;
  }

  .log-toggle {
    align-self: flex-start;
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 3px 6px;
    border: 0;
    border-radius: 4px;
    background: transparent;
    color: #475569;
    font-size: 12px;
    font-weight: 600;
  }

  .log-toggle:hover:enabled {
    background: #f1f5f9;
    color: #0f172a;
  }

  .log-toggle svg {
    transition: transform 0.15s ease;
  }

  .log-toggle svg.rotated {
    transform: rotate(90deg);
  }

  .log {
    height: 92px;
    overflow: auto;
    padding: 8px 10px;
    border-radius: 6px;
    border: 1px solid #e2e8f0;
    background: #f8fafc;
    color: #334155;
    font: 12px/1.5 ui-monospace, SFMono-Regular, Consolas, monospace;
    white-space: pre-wrap;
  }

  .dp-foot {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    flex-wrap: wrap;
    padding: 12px 18px;
    border-top: 1px solid #e2e8f0;
    background: #f8fafc;
  }

  .speed-group {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    color: #475569;
    font-size: 12.5px;
  }

  .speed-lbl {
    font-weight: 600;
  }

  .speed-pills {
    display: inline-flex;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    overflow: hidden;
    background: #fff;
  }

  .speed-pills button {
    border: 0;
    border-right: 1px solid #e2e8f0;
    border-radius: 0;
    padding: 4px 9px;
    font-size: 12px;
    font-weight: 500;
    background: transparent;
    color: #475569;
  }

  .speed-pills button:last-child {
    border-right: 0;
  }

  .speed-pills button:hover:enabled {
    background: #f1f5f9;
    color: #0f172a;
  }

  .speed-pills button.active {
    background: #16a34a;
    color: #fff;
    font-weight: 600;
  }

  .foot-actions {
    display: flex;
    align-items: center;
    gap: 8px;
    margin-left: auto;
  }

  .btn-cancel {
    padding: 8px 14px;
    border: 1px solid #cbd5e1;
    border-radius: 7px;
    background: #fff;
    color: #334155;
    font-weight: 600;
  }

  .btn-cancel:hover:enabled {
    background: #f1f5f9;
    border-color: #94a3b8;
  }

  .btn-stop {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 8px 14px;
    border: 1px solid #fecaca;
    border-radius: 7px;
    background: #fef2f2;
    color: #dc2626;
    font-weight: 600;
  }

  .btn-stop:hover:enabled {
    background: #fee2e2;
    border-color: #f87171;
  }

  .btn-primary {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    padding: 8px 18px;
    border: 0;
    border-radius: 7px;
    background: #16a34a;
    color: #fff;
    font-size: 13.5px;
    font-weight: 600;
    box-shadow: 0 1px 2px #0f172a1a;
  }

  .btn-primary:hover:enabled {
    background: #15803d;
  }

  .btn-primary:active:enabled {
    background: #166534;
  }

  button:disabled {
    opacity: 0.5;
    cursor: default;
  }
</style>

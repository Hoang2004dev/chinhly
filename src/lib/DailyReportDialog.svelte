<script>
  import { tick } from 'svelte';
  import {
    REPORT_CATEGORIES,
    REPORT_SEVERITIES,
    todayKey,
    formatDateVi,
    listReportDates,
    summarizeDay,
    formatReportTabText,
    formatDailyListText,
    formatDifficultFilesMarkdown
  } from './daily-report.js';

  export let report = {};
  export let logPath = '';
  export let activeExcel = null;
  export let activePdf = null;
  export let reportKeys = {
    dailyReportOpen: 'Alt+B',
    dailyCheckRaSoat: 'Alt+R',
    dailyCheckDay: 'Alt+D'
  };
  export let oncheck = () => {};
  export let onupdate = () => {};
  export let onremove = () => {};
  export let onclearday = () => {};
  export let onselectlog = () => {};
  export let onimportlog = () => {};
  export let onscanmarked = null;
  export let onresettabmarks = null;
  export let onnotice = () => {};

  const fmtKey = (k) => String(k || '').replace('Mod', 'Ctrl');

  let dlg;
  let selectedDate = todayKey();
  let filterCat = 'all'; // 'all' | 'ra_soat' | 'day'
  let exportFormat = 'report'; // 'report' | 'list' | 'difficult'
  let onlyDifficultIssues = false;
  let manualCode = '';
  let manualVb = '';
  let expandedId = '';
  let confirmClearDate = '';
  let confirmResetTabs = false;
  let scanningMarked = false;
  let copyHint = '';

  export async function open(dateKey = todayKey()) {
    selectedDate = /^\d{4}-\d{2}-\d{2}$/.test(dateKey) ? dateKey : todayKey();
    confirmClearDate = '';
    confirmResetTabs = false;
    copyHint = '';
    if (dlg && !dlg.open) dlg.showModal();
    await tick();
  }

  async function runScanMarked() {
    if (!onscanmarked || scanningMarked) return;
    scanningMarked = true;
    try {
      await onscanmarked(selectedDate);
    } finally {
      scanningMarked = false;
    }
  }

  function close() {
    if (dlg?.open) dlg.close();
  }

  $: allDates = listReportDates(report);
  $: dayEntries = Array.isArray(report?.[selectedDate]) ? report[selectedDate] : [];
  $: summary = summarizeDay(dayEntries);
  $: visibleEntries =
    filterCat === 'all' ? dayEntries : dayEntries.filter((e) => e.category === filterCat);
  $: defaultFolderLabel =
    dayEntries.find((e) => e.folder)?.folder || activeExcel?.folder || activePdf?.folder || '';

  $: previewText = (() => {
    if (!dayEntries.length) return '';
    if (exportFormat === 'report') {
      return formatReportTabText(dayEntries, { folderLabel: defaultFolderLabel });
    }
    if (exportFormat === 'list') {
      return formatDailyListText(dayEntries, { dateKey: selectedDate, category: filterCat });
    }
    return formatDifficultFilesMarkdown(visibleEntries, {
      title: `${defaultFolderLabel ? defaultFolderLabel + ' · ' : ''}${formatDateVi(selectedDate)}`,
      onlyWithIssues: onlyDifficultIssues
    });
  })();

  function addActive(category) {
    const target = category === 'day' ? activePdf || activeExcel : activeExcel || activePdf;
    if (!target) return;
    oncheck(selectedDate, category, { ...target, category });
  }

  function addManual(category) {
    const code = manualCode.trim();
    if (!code) return;
    const vb = manualVb.trim() === '' ? null : Number(manualVb);
    oncheck(selectedDate, category, {
      code,
      fileName: code,
      folder: defaultFolderLabel,
      category,
      sourceKind: category === 'day' ? 'pdf' : 'excel',
      vbCount: Number.isFinite(vb) && vb >= 0 ? Math.round(vb) : null
    });
    manualCode = '';
    manualVb = '';
  }

  async function copyPreview() {
    if (!previewText) return;
    try {
      await navigator.clipboard.writeText(previewText);
      copyHint = 'Đã sao chép báo cáo!';
      onnotice(`Đã sao chép báo cáo ngày ${formatDateVi(selectedDate)}.`);
      setTimeout(() => (copyHint = ''), 2200);
    } catch {
      copyHint = 'Không sao chép được tự động — hãy chọn và Ctrl+C.';
    }
  }

  function downloadPreview() {
    if (!previewText) return;
    const isMd = exportFormat === 'difficult';
    const fileName = isMd
      ? `BAO-CAO-RA-SOAT-${selectedDate}.md`
      : `bao-cao-${selectedDate}.txt`;
    const blob = new Blob([previewText], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    onnotice(`Đã tải file ${fileName}.`);
  }
</script>

<dialog
  class="daily-report-dialog"
  bind:this={dlg}
  aria-label="Báo cáo các file đã check theo ngày"
  on:cancel={(e) => {
    e.preventDefault();
    close();
  }}
>
  <div class="dr-head">
    <div>
      <h2>Báo cáo đã check theo ngày</h2>
      <p class="dr-sub">
        Phím tắt: <strong>Rà soát</strong> <kbd>{fmtKey(reportKeys.dailyCheckRaSoat)}</kbd> ·
        <strong>Đẩy</strong> <kbd>{fmtKey(reportKeys.dailyCheckDay)}</kbd> ·
        <strong>Mở bảng</strong> <kbd>{fmtKey(reportKeys.dailyReportOpen)}</kbd>
      </p>
    </div>
    <button type="button" class="dr-close" on:click={close} aria-label="Đóng">✕</button>
  </div>

  <div class="dr-log-bar">
    <span class="dr-log-path" title={logPath || 'Chưa xác định file log .txt'}>
      Log .txt: <code>{logPath || 'AppData/daily-report-log.txt'}</code>
    </span>
    <div class="dr-log-actions">
      <button type="button" class="chip-btn" on:click={() => onselectlog(false)} title="Chọn một file .txt có sẵn để đọc và làm file lưu tự động">
        Mở file .txt…
      </button>
      <button type="button" class="chip-btn" on:click={() => onselectlog(true)} title="Chọn vị trí tạo file .txt mới để lưu tự động">
        Lưu vào file .txt mới…
      </button>
      <button type="button" class="chip-btn" on:click={() => onimportlog()} title="Đọc và gộp thêm dữ liệu từ một file log .txt khác">
        Nhập thêm .txt…
      </button>
    </div>
  </div>

  <div class="dr-date-bar">
    <label class="date-pick">
      <span>Ngày:</span>
      <input type="date" bind:value={selectedDate} on:change={() => (confirmClearDate = '')} />
    </label>
    <button
      type="button"
      class="chip-btn"
      class:active={selectedDate === todayKey()}
      on:click={() => {
        selectedDate = todayKey();
        confirmClearDate = '';
      }}
    >Hôm nay ({formatDateVi(todayKey())})</button>
    {#each allDates.filter((d) => d !== todayKey()).slice(0, 5) as d (d)}
      <button
        type="button"
        class="chip-btn"
        class:active={selectedDate === d}
        on:click={() => {
          selectedDate = d;
          confirmClearDate = '';
        }}
      >{formatDateVi(d)} ({report[d]?.length || 0})</button>
    {/each}
  </div>

  <div class="dr-quick-bar">
    {#if activeExcel || activePdf}
      <div class="active-checks">
        <button
          type="button"
          class="btn-rasoat"
          disabled={!activeExcel && !activePdf}
          title="Đánh check Rà soát cho file đang mở vào ngày đang chọn"
          on:click={() => addActive('ra_soat')}
        >+ Rà soát: {(activeExcel || activePdf).code}</button>
        <button
          type="button"
          class="btn-day"
          disabled={!activePdf && !activeExcel}
          title="Đánh check Đẩy (tạo xlsx từ pdf) cho file đang mở vào ngày đang chọn"
          on:click={() => addActive('day')}
        >+ Đẩy: {(activePdf || activeExcel).code}</button>
        {#if activeExcel && onscanmarked}
          <button
            type="button"
            class="chip-btn"
            disabled={scanningMarked}
            title="Đếm số văn bản từ hàng 5 trở đi của tất cả các tab sheet có tô màu trong bảng đang mở và ghi vào ngày đang chọn"
            on:click={runScanMarked}
          >{scanningMarked ? 'Đang quét…' : 'Quét tab sheet có màu (hàng 5+)'}</button>
        {/if}
      </div>
    {/if}
    <form class="manual-add" on:submit|preventDefault={() => addManual('ra_soat')}>
      <input
        type="text"
        placeholder="Thêm mã nhanh (vd 101-376)"
        aria-label="Mã hồ sơ"
        bind:value={manualCode}
      />
      <input
        type="number"
        min="0"
        step="1"
        class="vb-input"
        placeholder="Số VB"
        aria-label="Số văn bản"
        bind:value={manualVb}
      />
      <button type="submit" class="btn-rasoat" disabled={!manualCode.trim()}>+ Rà soát</button>
      <button type="button" class="btn-day" disabled={!manualCode.trim()} on:click={() => addManual('day')}>+ Đẩy</button>
    </form>
  </div>

  <div class="dr-filter-bar">
    <div class="filter-pills" role="group" aria-label="Lọc theo loại công việc">
      <button type="button" class:active={filterCat === 'all'} on:click={() => (filterCat = 'all')}>
        Tất cả ({summary.total})
      </button>
      <button type="button" class:active={filterCat === 'ra_soat'} on:click={() => (filterCat = 'ra_soat')}>
        Rà soát ({summary.raSoatCount})
      </button>
      <button type="button" class:active={filterCat === 'day'} on:click={() => (filterCat = 'day')}>
        Đẩy ({summary.dayCount})
      </button>
    </div>
    <div class="dr-summary">
      {#if summary.totalVb > 0}
        <span>Tổng: <strong>{summary.totalVb} VB</strong></span>
      {/if}
      {#if summary.issueCount > 0}
        <span>Hồ sơ khó/ghi chú: <strong>{summary.issueCount}</strong></span>
      {/if}
      {#if onresettabmarks}
        {#if confirmResetTabs}
          <button
            type="button"
            class="danger-btn"
            on:click={() => {
              onresettabmarks();
              confirmResetTabs = false;
            }}
          >Xác nhận xóa dấu check tab</button>
        {:else}
          <button
            type="button"
            class="ghost-danger"
            title="Xóa toàn bộ dấu ✓ / màu trên thanh tab thư mục Excel & PDF (vẫn giữ nguyên log báo cáo các ngày)"
            on:click={() => (confirmResetTabs = true)}
          >Reset dấu check tab</button>
        {/if}
      {/if}
      {#if dayEntries.length > 0}
        {#if confirmClearDate === selectedDate}
          <button
            type="button"
            class="danger-btn"
            on:click={() => {
              onclearday(selectedDate);
              confirmClearDate = '';
            }}
          >Xác nhận xóa ngày {formatDateVi(selectedDate)}</button>
        {:else}
          <button type="button" class="ghost-danger" on:click={() => (confirmClearDate = selectedDate)}>
            Xóa ngày này
          </button>
        {/if}
      {/if}
    </div>
  </div>

  <div class="dr-list">
    {#each visibleEntries as entry (entry.id)}
      <div class="dr-row" class:has-issue={!!entry.severity || !!entry.symptoms}>
        <div class="dr-row-main">
          <button
            type="button"
            class="cat-badge"
            class:is-day={entry.category === 'day'}
            title="Nhấp để đổi giữa Rà soát và Đẩy"
            on:click={() =>
              onupdate(selectedDate, entry.id, {
                category: entry.category === 'day' ? 'ra_soat' : 'day'
              })}
          >{REPORT_CATEGORIES[entry.category]?.label || 'Rà soát'}</button>
          <div class="dr-code-col">
            <strong title={entry.fileName}>{entry.code}</strong>
            <small>
              {entry.folder ? `${entry.folder} · ` : ''}{entry.checkedAt}
            </small>
          </div>
          <label class="vb-edit" title="Số văn bản / bản ghi (tùy chọn)">
            <span>VB:</span>
            <input
              type="number"
              min="0"
              step="1"
              value={entry.vbCount ?? ''}
              placeholder="—"
              on:change={(e) => {
                const raw = e.currentTarget.value.trim();
                onupdate(selectedDate, entry.id, { vbCount: raw === '' ? null : Number(raw) });
              }}
            />
          </label>
          <select
            class="sev-select"
            aria-label="Mức độ hồ sơ khó"
            value={entry.severity}
            on:change={(e) => onupdate(selectedDate, entry.id, { severity: e.currentTarget.value })}
          >
            {#each REPORT_SEVERITIES as sev}
              <option value={sev}>{sev || 'Mức độ: —'}</option>
            {/each}
          </select>
          <button
            type="button"
            class="note-toggle"
            class:active={expandedId === entry.id || !!entry.symptoms || !!entry.reviewPages || !!entry.docType}
            on:click={() => (expandedId = expandedId === entry.id ? '' : entry.id)}
          >Ghi chú</button>
          <button
            type="button"
            class="del-btn"
            aria-label={'Xóa ' + entry.code}
            title="Xóa khỏi báo cáo ngày này"
            on:click={() => onremove(selectedDate, entry.id)}
          >×</button>
        </div>
        {#if expandedId === entry.id}
          <div class="dr-row-extra">
            <input
              type="text"
              placeholder="Loại hồ sơ (vd: Giấy khai sinh, Công văn đi…)"
              value={entry.docType}
              on:change={(e) => onupdate(selectedDate, entry.id, { docType: e.currentTarget.value })}
            />
            <input
              type="text"
              placeholder="Dấu hiệu cần rà soát (viết tay, scan mờ, nhảy số…)"
              value={entry.symptoms}
              on:change={(e) => onupdate(selectedDate, entry.id, { symptoms: e.currentTarget.value })}
            />
            <input
              type="text"
              placeholder="Vị trí cần xem lại (vd: Trang PDF 5, 12…)"
              value={entry.reviewPages}
              on:change={(e) => onupdate(selectedDate, entry.id, { reviewPages: e.currentTarget.value })}
            />
          </div>
        {/if}
      </div>
    {:else}
      <p class="dr-empty">
        Chưa có file nào được đánh check cho ngày {formatDateVi(selectedDate)}.<br />
        Nhấn <strong>{fmtKey(reportKeys.dailyCheckRaSoat)}</strong> (Rà soát), <strong>{fmtKey(reportKeys.dailyCheckDay)}</strong> (Đẩy), hoặc đánh dấu ✓ trên tab file để ghi nhận tự động.
      </p>
    {/each}
  </div>

  <div class="dr-export">
    <div class="dr-export-head">
      <div class="export-tabs" role="group" aria-label="Định dạng xuất báo cáo">
        <button type="button" class:active={exportFormat === 'report'} on:click={() => (exportFormat = 'report')}>
          Tab Report (nhóm mã)
        </button>
        <button type="button" class:active={exportFormat === 'list'} on:click={() => (exportFormat = 'list')}>
          Danh sách chi tiết (VB)
        </button>
        <button type="button" class:active={exportFormat === 'difficult'} on:click={() => (exportFormat = 'difficult')}>
          Hồ sơ khó (BAO-CAO-RA-SOAT.md)
        </button>
      </div>
      {#if exportFormat === 'difficult'}
        <label class="only-issues">
          <input type="checkbox" bind:checked={onlyDifficultIssues} />
          <span>Chỉ dòng có mức độ/ghi chú</span>
        </label>
      {/if}
    </div>
    <textarea
      readonly
      rows="6"
      value={previewText}
      placeholder="Nội dung báo cáo sẽ hiển thị ở đây để bạn sao chép hoặc tải file…"
    ></textarea>
    <div class="dr-actions">
      {#if copyHint}<span class="copy-hint">{copyHint}</span>{/if}
      <button type="button" disabled={!previewText} on:click={downloadPreview}>
        Tải file ({exportFormat === 'difficult' ? '.md' : '.txt'})
      </button>
      <button type="button" class="primary" disabled={!previewText} on:click={copyPreview}>
        Sao chép báo cáo
      </button>
      <button type="button" on:click={close}>Đóng</button>
    </div>
  </div>
</dialog>

<style>
  .daily-report-dialog {
    width: min(820px, calc(100vw - 28px));
    max-height: 88dvh;
    padding: 16px;
    border: 1px solid #c3d0db;
    border-radius: 10px;
    box-shadow: 0 14px 36px #1c283e33;
    display: flex;
    flex-direction: column;
    gap: 10px;
    font: 13px "Segoe UI", system-ui, sans-serif;
    color: #1f3346;
  }
  .daily-report-dialog:not([open]) {
    display: none;
  }
  .dr-head {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 12px;
  }
  .dr-head h2 {
    margin: 0;
    font-size: 16px;
    color: #16496e;
  }
  .dr-log-bar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    flex-wrap: wrap;
    padding: 6px 8px;
    border: 1px solid #dfe7ee;
    border-radius: 6px;
    background: #f3f7fa;
    font-size: 12px;
  }
  .dr-log-path {
    flex: 1 1 220px;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    color: #3d566b;
  }
  .dr-log-path code {
    font-family: Consolas, "Cascadia Mono", monospace;
    font-size: 11.5px;
    color: #17496d;
  }
  .dr-log-actions {
    display: flex;
    gap: 5px;
    flex-wrap: wrap;
  }
  .dr-sub {
    margin: 3px 0 0;
    font-size: 12px;
    color: #556b7d;
  }
  .dr-sub kbd {
    background: #eef3f7;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 11px;
  }
  .dr-close {
    width: 28px;
    height: 28px;
    border: 1px solid #cbd5de;
    border-radius: 6px;
    background: #fff;
    cursor: pointer;
  }
  .dr-date-bar,
  .dr-quick-bar,
  .dr-filter-bar,
  .dr-export-head {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
  }
  .date-pick {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-weight: 600;
  }
  .date-pick input {
    height: 28px;
    border: 1px solid #cbd5de;
    border-radius: 5px;
    padding: 0 7px;
  }
  .chip-btn,
  .filter-pills button,
  .export-tabs button {
    height: 27px;
    padding: 0 9px;
    border: 1px solid #cbd5de;
    border-radius: 5px;
    background: #fff;
    color: #365268;
    cursor: pointer;
    font-size: 12px;
  }
  .chip-btn.active,
  .filter-pills button.active,
  .export-tabs button.active {
    background: #e2effa;
    border-color: #84b4d8;
    color: #165685;
    font-weight: 600;
  }
  .dr-quick-bar {
    padding: 8px;
    border: 1px solid #dfe7ee;
    border-radius: 7px;
    background: #f7fafc;
    justify-content: space-between;
  }
  .active-checks,
  .manual-add {
    display: flex;
    align-items: center;
    gap: 5px;
    flex-wrap: wrap;
  }
  .manual-add input {
    height: 27px;
    border: 1px solid #cbd5de;
    border-radius: 5px;
    padding: 0 8px;
    width: 170px;
  }
  .manual-add .vb-input {
    width: 74px;
  }
  .btn-rasoat,
  .btn-day {
    height: 27px;
    padding: 0 10px;
    border-radius: 5px;
    border: 1px solid transparent;
    font-weight: 600;
    font-size: 12px;
    cursor: pointer;
  }
  .btn-rasoat {
    background: #dff3e8;
    border-color: #80c29e;
    color: #155c3b;
  }
  .btn-day {
    background: #e2effa;
    border-color: #8ab7dc;
    color: #165685;
  }
  button:disabled {
    opacity: 0.45;
    cursor: default;
  }
  .dr-filter-bar {
    justify-content: space-between;
  }
  .filter-pills,
  .export-tabs {
    display: flex;
    gap: 4px;
    flex-wrap: wrap;
  }
  .dr-summary {
    display: flex;
    align-items: center;
    gap: 10px;
    font-size: 12px;
    color: #4b6173;
  }
  .ghost-danger,
  .danger-btn {
    height: 25px;
    padding: 0 8px;
    border-radius: 5px;
    font-size: 11.5px;
    cursor: pointer;
  }
  .ghost-danger {
    border: 1px solid #e5b7b5;
    background: #fff;
    color: #a6261b;
  }
  .danger-btn {
    border: 1px solid #c53030;
    background: #c53030;
    color: #fff;
    font-weight: 600;
  }
  .dr-list {
    flex: 1 1 auto;
    min-height: 150px;
    max-height: 280px;
    overflow: auto;
    border: 1px solid #dce4ec;
    border-radius: 7px;
    padding: 6px;
    background: #fbfcfd;
    display: flex;
    flex-direction: column;
    gap: 5px;
  }
  .dr-row {
    border: 1px solid #e3eaf0;
    border-radius: 6px;
    background: #fff;
    padding: 5px 8px;
  }
  .dr-row.has-issue {
    border-color: #eab308;
    background: #fffdf5;
  }
  .dr-row-main {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }
  .cat-badge {
    min-width: 62px;
    height: 23px;
    padding: 0 7px;
    border-radius: 4px;
    border: 1px solid #80c29e;
    background: #e6f6ee;
    color: #155c3b;
    font-size: 11.5px;
    font-weight: 700;
    cursor: pointer;
  }
  .cat-badge.is-day {
    border-color: #8ab7dc;
    background: #e6effe;
    color: #1e40af;
  }
  .dr-code-col {
    flex: 1 1 150px;
    min-width: 0;
    display: flex;
    flex-direction: column;
  }
  .dr-code-col strong {
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .dr-code-col small {
    font-size: 11px;
    color: #627788;
  }
  .vb-edit {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    font-size: 11.5px;
    color: #4f6475;
  }
  .vb-edit input {
    width: 62px;
    height: 24px;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    padding: 0 5px;
  }
  .sev-select {
    height: 24px;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    background: #fff;
    font-size: 11.5px;
    padding: 0 5px;
  }
  .note-toggle {
    height: 24px;
    padding: 0 8px;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    background: #fff;
    font-size: 11.5px;
    cursor: pointer;
  }
  .note-toggle.active {
    background: #fef5d8;
    border-color: #d97706;
    color: #7c4408;
    font-weight: 600;
  }
  .del-btn {
    width: 24px;
    height: 24px;
    border: 1px solid transparent;
    border-radius: 4px;
    background: transparent;
    color: #8b9dac;
    font-size: 15px;
    cursor: pointer;
  }
  .del-btn:hover {
    background: #fde8e8;
    color: #b42318;
  }
  .dr-row-extra {
    margin-top: 6px;
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 6px;
  }
  .dr-row-extra input {
    height: 26px;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    padding: 0 7px;
    font-size: 12px;
  }
  .dr-empty {
    margin: 18px auto;
    text-align: center;
    color: #607486;
    line-height: 1.5;
  }
  .dr-export {
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .dr-export-head {
    justify-content: space-between;
  }
  .only-issues {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-size: 12px;
    color: #466070;
  }
  .dr-export textarea {
    width: 100%;
    box-sizing: border-box;
    border: 1px solid #cbd5de;
    border-radius: 6px;
    padding: 8px 10px;
    font: 12px/1.45 Consolas, "Cascadia Mono", monospace;
    background: #f8fafc;
    resize: vertical;
  }
  .dr-actions {
    display: flex;
    align-items: center;
    justify-content: flex-end;
    gap: 8px;
  }
  .copy-hint {
    margin-right: auto;
    font-size: 12px;
    font-weight: 600;
    color: #15623f;
  }
  .dr-actions button {
    height: 30px;
    padding: 0 12px;
    border: 1px solid #cbd5de;
    border-radius: 5px;
    background: #fff;
    cursor: pointer;
  }
  .dr-actions button.primary {
    background: #1f74b0;
    border-color: #1f74b0;
    color: #fff;
    font-weight: 600;
  }
</style>

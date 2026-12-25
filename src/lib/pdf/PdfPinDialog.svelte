<script>
  import { tick } from 'svelte';
  import { effectivePinStart, resolvePinSegment } from './pdf-pins.js';

  export let pdfName = '';
  export let currentPage = 1;
  export let totalPages = 0;
  export let currentFirstRow = 5;
  export let pins = [];
  export let enabled = true;
  export let ontoggleenabled = () => {};
  export let onsavepin = () => {};
  export let ondeletepin = () => {};
  export let onclearpins = () => {};
  export let onjump = () => {};

  let dlg;
  let pageInput;
  let pinPage = 1;
  let mode = 'from'; // 'from' (>= page) | 'after' (> page)
  let beforeFirstRow = 5;
  let afterFirstRow = 4;
  let note = '';
  let editingId = '';
  let issue = '';

  function initFormForPage(targetPage, existing = null) {
    issue = '';
    if (existing) {
      editingId = existing.id;
      pinPage = existing.page;
      mode = existing.mode;
      beforeFirstRow = existing.beforeFirstRow;
      afterFirstRow = existing.afterFirstRow;
      note = existing.note || '';
      return;
    }
    editingId = '';
    pinPage = Math.max(1, targetPage || 1);
    mode = 'from';
    const prevPage = Math.max(1, pinPage - 1);
    const prevFirstRow = pins.length
      ? resolvePinSegment(pins, prevPage, currentFirstRow).firstRow
      : currentFirstRow;
    beforeFirstRow = prevFirstRow;
    afterFirstRow = prevFirstRow - 1;
    note = '';
  }

  export async function open(targetPage = currentPage) {
    const existing = pins.find((p) => p.page === targetPage) || null;
    initFormForPage(targetPage, existing);
    if (dlg && !dlg.open) dlg.showModal();
    await tick();
    pageInput?.focus();
    pageInput?.select?.();
  }

  function close() {
    if (dlg?.open) dlg.close();
  }

  function submit() {
    issue = '';
    const p = Math.round(Number(pinPage));
    if (!Number.isInteger(p) || p < 1 || (totalPages > 0 && p > totalPages)) {
      issue = `Số trang phải từ 1${totalPages > 0 ? ` đến ${totalPages}` : ''}.`;
      return;
    }
    const before = Math.round(Number(beforeFirstRow));
    const after = Math.round(Number(afterFirstRow));
    if (!Number.isFinite(before) || !Number.isFinite(after)) {
      issue = 'Giá trị Từ hàng không hợp lệ.';
      return;
    }
    try {
      onsavepin({
        id: editingId || `pin:${p}:${mode}:${Date.now()}`,
        page: p,
        mode,
        beforeFirstRow: before,
        afterFirstRow: after,
        note: note.trim()
      });
      editingId = '';
      close();
    } catch (e) {
      issue = String(e?.message || e);
    }
  }

  $: safePage = Math.max(1, Math.round(Number(pinPage) || 1));
  $: safeBefore = Math.round(Number(beforeFirstRow) || 0);
  $: safeAfter = Math.round(Number(afterFirstRow) || 0);
  $: effStart = mode === 'after' ? safePage + 1 : safePage;
  $: previewRows = [safePage - 1, safePage, safePage + 1]
    .filter((p) => p >= 1 && (!totalPages || p <= totalPages))
    .map((p) => {
      const fr = p < effStart ? safeBefore : safeAfter;
      return { page: p, firstRow: fr, excelRow: fr + p - 1 };
    });
</script>

<dialog
  class="pdf-pin-dialog"
  bind:this={dlg}
  aria-label="Ghim trang PDF bị trùng"
  on:cancel={(e) => {
    e.preventDefault();
    close();
  }}
>
  <div class="pin-head">
    <div>
      <h2>Ghim trang PDF bị trùng</h2>
      <p class="pin-sub">
        {#if pdfName}<strong>{pdfName}</strong> · {/if}
        Trang đang xem: <strong>{currentPage || 1}{totalPages ? ` / ${totalPages}` : ''}</strong>
      </p>
    </div>
    <button type="button" class="pin-close" aria-label="Đóng" on:click={close}>✕</button>
  </div>

  <p class="pin-help">
    Khi scan hoặc đẩy trùng tờ, ghim trang mốc để ứng dụng tự nhảy <strong>Từ hàng</strong> khi xem trước hoặc từ/sau trang đó (và giữ nguyên cho file PDF này khi mở lại).
  </p>
  <label class="pin-help"><input type="checkbox" checked={enabled} on:change={e=>ontoggleenabled(e.currentTarget.checked)} /> Bật áp dụng các trang đã ghim</label>

  <form class="pin-form" on:submit|preventDefault={submit}>
    <div class="pin-grid">
      <label class="pin-field">
        <span>Trang PDF ghim</span>
        <input
          bind:this={pageInput}
          type="number"
          min="1"
          max={totalPages || 100000}
          bind:value={pinPage}
          required
        />
      </label>

      <label class="pin-field">
        <span>Thời điểm nhảy Từ hàng</span>
        <select bind:value={mode}>
          <option value="from">Từ trang {safePage} trở đi (≥ {safePage})</option>
          <option value="after">Sau trang {safePage} (&gt; {safePage})</option>
        </select>
      </label>

      <label class="pin-field">
        <span>Trước trang {effStart} — Từ hàng</span>
        <input type="number" min="-100000" max="100000" bind:value={beforeFirstRow} required />
      </label>

      <div class="pin-field">
        <label for="pin-after-row">
          <span>{mode === 'after' ? `Sau trang ${safePage}` : `Từ trang ${safePage} trở đi`} — Từ hàng</span>
        </label>
        <div class="pin-after-wrap">
          <input id="pin-after-row" type="number" min="-100000" max="100000" bind:value={afterFirstRow} required />
          <button
            type="button"
            class="mini-step"
            title="Giảm 1 (scan trùng 1 tờ)"
            on:click={() => (afterFirstRow = safeBefore - 1)}
          >Trùng 1 tờ (-1)</button>
          <button
            type="button"
            class="mini-step"
            title="Tăng 1 (thiếu 1 tờ)"
            on:click={() => (afterFirstRow = safeBefore + 1)}
          >+1</button>
        </div>
      </div>
    </div>

    <label class="pin-note-field">
      <span>Ghi chú (tùy chọn)</span>
      <input
        type="text"
        maxlength="100"
        bind:value={note}
        placeholder="Ví dụ: Scan trùng tờ 9, đẩy lặp 1 trang…"
      />
    </label>

    <div class="pin-preview" aria-label="Xem trước ánh xạ trang sang hàng Excel">
      <span>Xem trước:</span>
      {#each previewRows as item (item.page)}
        <span class="preview-pill" class:is-pinned={item.page === safePage}>
          Trang {item.page} → Hàng {item.excelRow}
          <small>(Từ hàng {item.firstRow})</small>
        </span>
      {/each}
    </div>

    {#if issue}<p class="pin-error" role="alert">{issue}</p>{/if}

    <div class="pin-form-actions">
      {#if editingId}
        <button type="button" on:click={() => initFormForPage(currentPage, null)}>Hủy sửa</button>
      {/if}
      <button type="submit" class="primary">{editingId ? 'Cập nhật mốc ghim' : 'Lưu mốc ghim'}</button>
    </div>
  </form>

  <div class="pin-list-wrap">
    <div class="pin-list-head">
      <strong>Các trang đã ghim ({pins.length})</strong>
      {#if pins.length > 1}
        <button type="button" class="danger-link" on:click={onclearpins}>Xóa tất cả</button>
      {/if}
    </div>
    {#if pins.length}
      <div class="pin-list">
        {#each pins as item (item.id)}
          <div class="pin-item" class:active={item.page === currentPage}>
            <div class="pin-item-info">
              <div class="pin-item-title">
                <span class="pin-badge">Trang {item.page}</span>
                <span class="pin-rule">
                  Trước tr.{effectivePinStart(item)}: <b>Từ hàng {item.beforeFirstRow}</b> →
                  {item.mode === 'after' ? `Sau tr.${item.page}` : `Từ tr.${item.page}`}: <b>Từ hàng {item.afterFirstRow}</b>
                </span>
              </div>
              {#if item.note}<small class="pin-item-note">{item.note}</small>{/if}
            </div>
            <div class="pin-item-actions">
              <button type="button" on:click={() => { onjump(item.page); close(); }}>Đến trang</button>
              <button type="button" on:click={() => initFormForPage(item.page, item)}>Sửa</button>
              <button type="button" class="del" aria-label={'Xóa ghim trang ' + item.page} on:click={() => ondeletepin(item.id)}>×</button>
            </div>
          </div>
        {/each}
      </div>
    {:else}
      <p class="pin-empty">Chưa có trang nào được ghim cho file PDF này.</p>
    {/if}
  </div>

  <div class="pin-foot">
    <button type="button" on:click={close}>Đóng</button>
  </div>
</dialog>

<style>
  .pdf-pin-dialog {
    width: min(620px, calc(100vw - 28px));
    max-height: 88dvh;
    overflow: auto;
    padding: 16px 18px;
    border: 1px solid #c3d0db;
    border-radius: 10px;
    box-shadow: 0 14px 36px #1c283e33;
    font: 13px "Segoe UI", system-ui, sans-serif;
    color: #1f3346;
  }
  .pin-head {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 10px;
  }
  .pin-head h2 {
    margin: 0;
    font-size: 16px;
    color: #16496e;
  }
  .pin-sub {
    margin: 3px 0 0;
    font-size: 12px;
    color: #556b7d;
  }
  .pin-close {
    width: 28px;
    height: 28px;
    padding: 0;
  }
  .pin-help {
    margin: 8px 0 12px;
    font-size: 12px;
    color: #4b6173;
    line-height: 1.45;
  }
  .pin-form {
    display: flex;
    flex-direction: column;
    gap: 10px;
    padding: 12px;
    border: 1px solid #dce5ed;
    border-radius: 8px;
    background: #f7fafc;
  }
  .pin-grid {
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 10px;
  }
  .pin-field,
  .pin-note-field {
    display: flex;
    flex-direction: column;
    gap: 4px;
    font-size: 12px;
  }
  .pin-field span,
  .pin-note-field span {
    font-weight: 600;
    color: #365064;
  }
  .pin-field input,
  .pin-field select,
  .pin-note-field input {
    height: 30px;
    padding: 0 8px;
    box-sizing: border-box;
    min-width: 0;
  }
  .pin-after-wrap {
    display: flex;
    gap: 4px;
    align-items: center;
  }
  .pin-after-wrap input {
    width: 72px;
    flex: 0 0 72px;
  }
  .mini-step {
    height: 30px;
    padding: 0 7px;
    font-size: 11.5px;
    white-space: nowrap;
  }
  .pin-preview {
    display: flex;
    align-items: center;
    flex-wrap: wrap;
    gap: 6px;
    font-size: 12px;
    color: #475f72;
  }
  .preview-pill {
    padding: 3px 8px;
    border-radius: 999px;
    background: #e9f1f7;
    color: #214e70;
    font-weight: 600;
  }
  .preview-pill.is-pinned {
    background: #fef3c7;
    color: #92400e;
    border: 1px solid #f59e0b;
  }
  .preview-pill small {
    font-weight: 400;
    opacity: 0.85;
  }
  .pin-error {
    margin: 0;
    color: #b42318;
    font-size: 12px;
    font-weight: 600;
  }
  .pin-form-actions {
    display: flex;
    justify-content: flex-end;
    gap: 8px;
  }
  .pin-list-wrap {
    margin-top: 14px;
  }
  .pin-list-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 6px;
    font-size: 12.5px;
  }
  .danger-link {
    border: 0;
    background: transparent;
    color: #b42318;
    font-size: 12px;
    padding: 2px 6px;
  }
  .pin-list {
    display: flex;
    flex-direction: column;
    gap: 6px;
    max-height: 220px;
    overflow: auto;
  }
  .pin-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 8px 10px;
    border: 1px solid #dce5ed;
    border-radius: 7px;
    background: #fff;
  }
  .pin-item.active {
    border-color: #f59e0b;
    background: #fffbeb;
  }
  .pin-item-info {
    min-width: 0;
    flex: 1;
  }
  .pin-item-title {
    display: flex;
    align-items: center;
    flex-wrap: wrap;
    gap: 6px;
    font-size: 12.5px;
  }
  .pin-badge {
    padding: 1px 7px;
    border-radius: 999px;
    background: #e2effa;
    color: #165685;
    font-weight: 700;
    font-size: 11.5px;
  }
  .pin-item-note {
    display: block;
    margin-top: 3px;
    color: #5c7080;
    font-size: 11.5px;
  }
  .pin-item-actions {
    display: flex;
    align-items: center;
    gap: 4px;
    flex: none;
  }
  .pin-item-actions button {
    height: 25px;
    padding: 0 8px;
    font-size: 11.5px;
  }
  .pin-item-actions button.del {
    width: 25px;
    padding: 0;
    color: #b42318;
  }
  .pin-empty {
    margin: 8px 0;
    color: #64798a;
    font-size: 12px;
  }
  .pin-foot {
    display: flex;
    justify-content: flex-end;
    margin-top: 12px;
  }
  @media (max-width: 540px) {
    .pin-grid {
      grid-template-columns: 1fr;
    }
  }
</style>

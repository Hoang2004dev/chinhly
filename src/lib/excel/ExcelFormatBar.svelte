<script>
  import ColorMenu from '../ColorMenu.svelte';
  import ZoomCombo from '../ui/ZoomCombo.svelte';
  import { shouldAlignRight } from '../ui/popover.js';

  export let disabled = true;
  export let editDisabled = false;
  export let selectedStyle = {};
  export let fontChoice = 'Calibri';
  export let fontSize = '11';
  export let currentWrapMode = 'clip';
  export let exactMerged = false;
  export let canMerge = false;
  export let canUnmerge = false;
  export let canUndo = false;
  export let canRedo = false;
  export let axisMenuKind = '';
  export let hasNote = false;
  export let openCommentCount = 0;
  export let scale = 1;
  export let zoomPresets = [25, 50, 75, 90, 100, 125, 200, 500];

  export let onformat = () => {};
  export let onwrapmode = () => {};
  export let onmerge = () => {};
  export let onfilldown = () => {};
  export let onresizedim = () => {};
  export let onfitrows = () => {};
  export let onundo = () => {};
  export let onredo = () => {};
  export let onaxismenu = () => {};
  export let oncomment = () => {};
  export let onnote = () => {};
  export let onzoompercent = () => {};
  export let onfocusgrid = () => {};

  let colorMenu = '';
  let colorMenuRight = false;
  let wrapMenu = false;
  let wrapMenuRight = false;
  let zoomOpen = false;
  let formatMoreOpen = false;
  let moreMenuRight = true;
  let colorWrapEl;
  let wrapPickerEl;

  $: readonly = disabled || editDisabled;
  $: fontOptions = [...new Set(['Times New Roman', 'Calibri', 'Arial', 'Cambria', 'Aptos', 'Tahoma', ...(fontChoice ? [fontChoice] : [])])];

  $: if (readonly) {
    colorMenu = '';
    wrapMenu = false;
    formatMoreOpen = false;
  }
  $: if (disabled) {
    zoomOpen = false;
  }

  $: activeMenuColor = (
    colorMenu === 'color'
      ? selectedStyle?.color || '#000000'
      : selectedStyle?.fill || ''
  ).toUpperCase();

  export function closePopups() {
    colorMenu = '';
    wrapMenu = false;
    zoomOpen = false;
    formatMoreOpen = false;
  }

  function toggleColorMenu(kind, e) {
    if (readonly) return;
    if (colorMenu === kind) {
      colorMenu = '';
      return;
    }
    wrapMenu = false;
    zoomOpen = false;
    formatMoreOpen = false;
    colorMenuRight = shouldAlignRight(e.currentTarget, '.excel-pane', 216);
    colorMenu = kind;
  }

  function pickCellColor(kind, hex) {
    colorMenu = '';
    onformat({ [kind]: hex });
    onfocusgrid();
  }

  function applySizeInput() {
    const n = Number(fontSize);
    if (Number.isFinite(n) && n >= 1 && n <= 409) {
      onformat({ size: n });
    } else {
      fontSize = String(selectedStyle?.size || 11);
    }
  }

  function toggleWrapMenu(e) {
    if (readonly) return;
    if (wrapMenu) {
      wrapMenu = false;
      return;
    }
    colorMenu = '';
    zoomOpen = false;
    formatMoreOpen = false;
    wrapMenuRight = shouldAlignRight(e.currentTarget, '.excel-pane', 180);
    wrapMenu = true;
  }

  function toggleMoreMenu(e) {
    if (readonly) return;
    if (formatMoreOpen) {
      formatMoreOpen = false;
      return;
    }
    colorMenu = '';
    wrapMenu = false;
    zoomOpen = false;
    moreMenuRight = shouldAlignRight(e.currentTarget, '.excel-pane', 310);
    formatMoreOpen = true;
  }

  function chooseWrap(mode) {
    wrapMenu = false;
    onwrapmode(mode);
  }
</script>

<svelte:window
  on:pointerdown={(e) => {
    if (colorMenu && colorWrapEl && !colorWrapEl.contains(e.target)) colorMenu = '';
    if (wrapMenu && wrapPickerEl && !wrapPickerEl.contains(e.target)) wrapMenu = false;
    if (formatMoreOpen && !e.target.closest('.format-more')) formatMoreOpen = false;
  }}
  on:keydown={(e) => {
    if (e.key === 'Escape' && (colorMenu || wrapMenu || formatMoreOpen)) {
      colorMenu = '';
      wrapMenu = false;
      formatMoreOpen = false;
      e.stopPropagation();
    }
  }}
  on:blur={() => {
    colorMenu = '';
    wrapMenu = false;
  }}
/>

<div class="formatbar" aria-label="Định dạng Excel">
  <select
    class="fontname"
    aria-label="Phông chữ"
    title="Phông chữ"
    bind:value={fontChoice}
    on:change={() => {
      if (fontChoice) {
        onformat({ font: fontChoice });
        onfocusgrid();
      }
    }}
    disabled={readonly}
  >
    {#each fontOptions as name (name)}
      <option value={name}>{name}</option>
    {/each}
  </select>
  <input
    class="size"
    aria-label="Cỡ chữ"
    title="Cỡ chữ"
    type="number"
    min="4"
    max="96"
    bind:value={fontSize}
    on:change={applySizeInput}
    on:keydown={(e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        applySizeInput();
        onfocusgrid();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        fontSize = String(selectedStyle?.size || 11);
        onfocusgrid();
      }
    }}
    disabled={readonly}
  />

  <div class="group">
    {#each [['B', 'bold', 'Đậm'], ['I', 'italic', 'Nghiêng'], ['U', 'underline', 'Gạch chân']] as item}
      <button
        type="button"
        title={item[2]}
        class:pressed={selectedStyle?.[item[1]]}
        on:click={() => {
          onformat({ [item[1]]: !selectedStyle?.[item[1]] });
          onfocusgrid();
        }}
        disabled={readonly}
      >
        <span class={item[1]}>{item[0]}</span>
      </button>
    {/each}
  </div>

  <div class="group aligns">
    {#each [
      ['left', 'Căn trái', [[2, 14], [2, 10], [2, 14], [2, 9]]],
      ['center', 'Căn giữa', [[2, 14], [4, 12], [2, 14], [4.5, 11.5]]],
      ['right', 'Căn phải', [[2, 14], [6, 14], [2, 14], [7, 14]]]
    ] as [align, label, lines]}
      <button
        type="button"
        title={label}
        aria-label={label}
        class:pressed={selectedStyle?.align === align}
        on:click={() => {
          onformat({ align });
          onfocusgrid();
        }}
        disabled={readonly}
      >
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true">
          {#each lines as [x1, x2], i}
            <line {x1} {x2} y1={3 + i * 3.3} y2={3 + i * 3.3} />
          {/each}
        </svg>
      </button>
    {/each}
  </div>

  <div class="group icon-group color-picker-wrap" bind:this={colorWrapEl}>
    <button
      type="button"
      class="color-tool"
      class:pressed={colorMenu === 'color'}
      title="Màu chữ"
      aria-label="Màu chữ"
      aria-expanded={colorMenu === 'color'}
      aria-haspopup="dialog"
      on:click={(e) => toggleColorMenu('color', e)}
      disabled={readonly}
    >
      <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path d="M4.8 10.5L8 2.3L11.2 10.5M5.9 7.8H10.1" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
        <rect x="2" y="12.5" width="12" height="2.5" rx="0.5" fill={selectedStyle?.color || '#000000'} />
      </svg>
    </button>
    <button
      type="button"
      class="color-tool"
      class:pressed={colorMenu === 'fill'}
      title="Màu nền"
      aria-label="Màu nền"
      aria-expanded={colorMenu === 'fill'}
      aria-haspopup="dialog"
      on:click={(e) => toggleColorMenu('fill', e)}
      disabled={readonly}
    >
      <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path d="M7.5 2.5L12 7L7 12L2.5 7.5Z" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round" />
        <path d="M5.4 4.5C5.4 2.4 8.2 2.4 8.2 4.5" stroke="currentColor" stroke-width="1.2" stroke-linecap="round" />
        <path d="M2.3 8.6C1.6 9.5 1.6 10.6 2.3 11.1C3 10.6 3 9.5 2.3 8.6Z" fill={selectedStyle?.fill || '#ffffff'} stroke="currentColor" stroke-width="1" />
        <rect x="2" y="12.5" width="12" height="2.5" rx="0.5" fill={selectedStyle?.fill || 'transparent'} stroke="#9aa9b8" stroke-width="0.7" />
      </svg>
    </button>
    {#if colorMenu}
      <ColorMenu
        activeColor={activeMenuColor}
        alignRight={colorMenuRight}
        ariaLabel={colorMenu === 'color' ? 'Chọn màu chữ' : 'Chọn màu nền'}
        resetLabel={colorMenu === 'color' ? 'Màu tự động (Đen)' : 'Không tô màu'}
        resetColor={colorMenu === 'color' ? '#000000' : ''}
        onpick={(hex) => pickCellColor(colorMenu, hex)}
      />
    {/if}
  </div>

  <div class="group icon-group wrap-picker-wrap" bind:this={wrapPickerEl}>
    <button
      type="button"
      class="wrap-trigger"
      class:pressed={wrapMenu || currentWrapMode === 'wrap'}
      title="Ngắt dòng văn bản"
      aria-label="Ngắt dòng văn bản"
      aria-expanded={wrapMenu}
      aria-haspopup="menu"
      on:click={toggleWrapMenu}
      disabled={readonly}
    >
      <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if currentWrapMode === 'overflow'}
          <line x1="2.5" y1="3" x2="2.5" y2="13" />
          <line x1="9.5" y1="3" x2="9.5" y2="5.6" />
          <line x1="9.5" y1="10.4" x2="9.5" y2="13" />
          <line x1="4.5" y1="8" x2="14" y2="8" />
          <polyline points="11.8,5.8 14,8 11.8,10.2" />
        {:else if currentWrapMode === 'clip'}
          <line x1="2.5" y1="3" x2="2.5" y2="13" />
          <line x1="12.5" y1="3" x2="12.5" y2="13" />
          <line x1="4.5" y1="8" x2="10.2" y2="8" />
          <polyline points="8.3,6 10.2,8 8.3,10" />
        {:else}
          <line x1="2.5" y1="3.5" x2="13.5" y2="3.5" />
          <path d="M2.5 8H11A2.5 2.5 0 0 1 11 13H8" />
          <polyline points="9.8,11.2 8,13 9.8,14.8" />
          <line x1="2.5" y1="13" x2="5.5" y2="13" />
        {/if}
      </svg>
      <span class="caret" aria-hidden="true">▾</span>
    </button>
    {#if wrapMenu}
      <div class="wrap-menu" class:align-right={wrapMenuRight} role="menu" aria-label="Chế độ ngắt dòng">
        <button type="button" role="menuitemradio" aria-checked={currentWrapMode === 'overflow'} on:click={() => chooseWrap('overflow')}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <line x1="2.5" y1="3" x2="2.5" y2="13" />
            <line x1="9.5" y1="3" x2="9.5" y2="5.6" />
            <line x1="9.5" y1="10.4" x2="9.5" y2="13" />
            <line x1="4.5" y1="8" x2="14" y2="8" />
            <polyline points="11.8,5.8 14,8 11.8,10.2" />
          </svg>
          <span>Tràn ô (Overflow)</span>
        </button>
        <button type="button" role="menuitemradio" aria-checked={currentWrapMode === 'wrap'} on:click={() => chooseWrap('wrap')}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <line x1="2.5" y1="3.5" x2="13.5" y2="3.5" />
            <path d="M2.5 8H11A2.5 2.5 0 0 1 11 13H8" />
            <polyline points="9.8,11.2 8,13 9.8,14.8" />
            <line x1="2.5" y1="13" x2="5.5" y2="13" />
          </svg>
          <span>Tự xuống dòng (Wrap)</span>
        </button>
        <button type="button" role="menuitemradio" aria-checked={currentWrapMode === 'clip'} on:click={() => chooseWrap('clip')}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <line x1="2.5" y1="3" x2="2.5" y2="13" />
            <line x1="12.5" y1="3" x2="12.5" y2="13" />
            <line x1="4.5" y1="8" x2="10.2" y2="8" />
            <polyline points="8.3,6 10.2,8 8.3,10" />
          </svg>
          <span>Cắt gọn (Clip)</span>
        </button>
      </div>
    {/if}
    <button type="button" class="icon-btn" title="Tự giãn chiều cao hàng theo nội dung" aria-label="Tự giãn chiều cao hàng" on:click={() => { onfitrows(); onfocusgrid(); }} disabled={readonly}>
      <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <line x1="2" y1="2.5" x2="14" y2="2.5" />
        <line x1="2" y1="13.5" x2="14" y2="13.5" />
        <line x1="2.5" y1="6.2" x2="7.8" y2="6.2" />
        <line x1="2.5" y1="9.8" x2="6.8" y2="9.8" />
        <line x1="11.5" y1="4.2" x2="11.5" y2="11.8" />
        <polyline points="9.7,6 11.5,4.2 13.3,6" />
        <polyline points="9.7,10 11.5,11.8 13.3,10" />
      </svg>
    </button>
  </div>

  <div class="group icon-group">
    <button type="button" title="Hoàn tác (Ctrl+Z)" aria-label="Hoàn tác" on:click={onundo} disabled={readonly || !canUndo}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <polyline points="5.8,3.2 3,6 5.8,8.8" />
        <path d="M3 6H9.5A3.5 3.5 0 0 1 13 9.5A3.5 3.5 0 0 1 9.5 13H6" />
      </svg>
    </button>
    <button type="button" title="Làm lại (Ctrl+Y)" aria-label="Làm lại" on:click={onredo} disabled={readonly || !canRedo}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <polyline points="10.2,3.2 13,6 10.2,8.8" />
        <path d="M13 6H6.5A3.5 3.5 0 0 0 3 9.5A3.5 3.5 0 0 0 6.5 13H10" />
      </svg>
    </button>
  </div>

  <div class="group icon-group">
    <button
      type="button"
      class="comment-btn"
      class:pressed={openCommentCount > 0}
      title="Nhận xét (Ctrl+Alt+M)"
      aria-label="Nhận xét"
      on:click={oncomment}
      {disabled}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <path d="M2.5 3.5A1 1 0 0 1 3.5 2.5H12.5A1 1 0 0 1 13.5 3.5V10.5A1 1 0 0 1 12.5 11.5H6L3 14V11.5H3.5A1 1 0 0 1 2.5 10.5Z" />
        <path d="M8 5V9M6 7H10" />
      </svg>
      {#if openCommentCount > 0}<span class="badge">{openCommentCount}</span>{/if}
    </button>
    <button
      type="button"
      class:pressed={hasNote}
      title={hasNote ? 'Sửa ghi chú ô (Shift+F2)' : 'Chèn ghi chú ô (Shift+F2)'}
      aria-label="Ghi chú ô"
      on:click={onnote}
      disabled={readonly}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <path d="M3 2.5H13V10.2L10.2 13.5H3Z" />
        <path d="M10 13.5V10.5H13M5.5 6H10.5M5.5 8.5H8.5" />
      </svg>
    </button>
  </div>

  <ZoomCombo
    percent={Math.round(scale * 100)}
    presets={zoomPresets}
    min={25}
    max={500}
    ariaLabel="Mức thu phóng Excel (%)"
    buttonTitle="Chọn mức thu phóng"
    menuAriaLabel="Mức thu phóng có sẵn"
    containerSelector=".excel-pane"
    bind:open={zoomOpen}
    onopen={() => {
      colorMenu = '';
      wrapMenu = false;
      formatMoreOpen = false;
    }}
    onchange={onzoompercent}
    oncomplete={onfocusgrid}
  />

  <div class="format-more">
    <button type="button" class="more-trigger" class:pressed={formatMoreOpen} title="Gộp ô, điền xuống, căn dọc và thao tác hàng/cột" aria-label="Thêm công cụ bảng tính" aria-expanded={formatMoreOpen} aria-controls="excel-more-tools" on:click={toggleMoreMenu} disabled={readonly}>•••</button>
    {#if formatMoreOpen}<div class="more-panel" class:align-right={moreMenuRight} id="excel-more-tools" role="group" aria-label="Thêm công cụ bảng tính">
      <div class="more-row">
        <div class="group aligns">
          {#each [['top', 'Căn trên', 2.5], ['center', 'Căn giữa dọc', 5], ['bottom', 'Căn dưới', 7.5]] as [valign, label, topY]}
            <button
              type="button"
              title={label}
              aria-label={label}
              class:pressed={selectedStyle?.valign === valign}
              on:click={() => {
                onformat({ valign });
                onfocusgrid();
              }}
              disabled={readonly}
            >
              <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true">
                {#each [[2, 14], [3.5, 12.5], [2, 14]] as [x1, x2], i}
                  <line {x1} {x2} y1={topY + i * 3} y2={topY + i * 3} />
                {/each}
              </svg>
            </button>
          {/each}
        </div>
        <div class="group icon-group">
          <button type="button" class="icon-btn" title="Gộp ô đã chọn" aria-label="Gộp ô" class:pressed={exactMerged} on:click={() => { formatMoreOpen = false; onmerge('merge'); }} disabled={!canMerge}>
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <rect x="2" y="3" width="12" height="10" rx="0.8" />
              <line x1="8" y1="3" x2="8" y2="5.2" />
              <line x1="8" y1="10.8" x2="8" y2="13" />
              <polyline points="5.3,6.2 7,8 5.3,9.8" />
              <line x1="3.5" y1="8" x2="7" y2="8" />
              <polyline points="10.7,6.2 9,8 10.7,9.8" />
              <line x1="12.5" y1="8" x2="9" y2="8" />
            </svg>
          </button>
          <button type="button" class="icon-btn" title="Hủy gộp ô" aria-label="Hủy gộp ô" on:click={() => { formatMoreOpen = false; onmerge('unmerge'); }} disabled={!canUnmerge}>
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <rect x="2" y="3" width="12" height="10" rx="0.8" />
              <line x1="8" y1="3" x2="8" y2="13" />
              <polyline points="5.5,6.2 3.8,8 5.5,9.8" />
              <line x1="3.8" y1="8" x2="6.8" y2="8" />
              <polyline points="10.5,6.2 12.2,8 10.5,9.8" />
              <line x1="9.2" y1="8" x2="12.2" y2="8" />
            </svg>
          </button>
          <button type="button" class="icon-btn" title="Sao chép ô trên / điền xuống (Ctrl+D)" aria-label="Sao chép ô trên / điền xuống" on:click={() => { formatMoreOpen = false; onfilldown(); }} disabled={readonly}>
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <rect x="3" y="2.5" width="10" height="4" rx="0.5" />
              <line x1="8" y1="6.5" x2="8" y2="13.5" />
              <polyline points="5.5,11 8,13.5 10.5,11" />
            </svg>
          </button>
        </div>
        <div class="group icon-group">
          <button type="button" class="icon-btn" title="Đặt chiều rộng cột" aria-label="Chiều rộng cột" on:click={() => { formatMoreOpen = false; onresizedim('cols'); }} disabled={readonly}>
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <line x1="2.5" y1="2.5" x2="2.5" y2="13.5" />
              <line x1="13.5" y1="2.5" x2="13.5" y2="13.5" />
              <line x1="4.5" y1="8" x2="11.5" y2="8" />
              <polyline points="6.3,6.2 4.5,8 6.3,9.8" />
              <polyline points="9.7,6.2 11.5,8 9.7,9.8" />
            </svg>
          </button>
          <button type="button" class="icon-btn" title="Đặt chiều cao hàng" aria-label="Chiều cao hàng" on:click={() => { formatMoreOpen = false; onresizedim('rows'); }} disabled={readonly}>
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <line x1="2.5" y1="2.5" x2="13.5" y2="2.5" />
              <line x1="2.5" y1="13.5" x2="13.5" y2="13.5" />
              <line x1="8" y1="4.5" x2="8" y2="11.5" />
              <polyline points="6.2,6.3 8,4.5 9.8,6.3" />
              <polyline points="6.2,9.7 8,11.5 9.8,9.7" />
            </svg>
          </button>
        </div>
      </div>
      <div class="more-row">
        <button
          type="button"
          class="row-menu-trigger"
          class:pressed={axisMenuKind === 'row'}
          aria-label="Thao tác hàng"
          aria-haspopup="menu"
          aria-expanded={axisMenuKind === 'row'}
          title="Chèn hoặc xóa hàng đã chọn"
          disabled={readonly}
          on:click={(e) => onaxismenu('row', e)}
        >Hàng ▾</button>
        <button
          type="button"
          class="col-menu-trigger"
          class:pressed={axisMenuKind === 'col'}
          aria-label="Thao tác cột"
          aria-haspopup="menu"
          aria-expanded={axisMenuKind === 'col'}
          title="Chèn hoặc xóa cột đã chọn"
          disabled={readonly}
          on:click={(e) => onaxismenu('col', e)}
        >Cột ▾</button>
      </div>
    </div>{/if}
  </div>
</div>

<style>
  .formatbar {
    position: relative;
    z-index: 5;
    display: flex;
    gap: 3px;
    align-items: center;
    min-width: 0;
    padding: 2px 6px;
    border-bottom: 1px solid #e0e3e6;
    background: #f8f8f9;
    flex: none;
    flex-wrap: wrap;
  }

  button,
  input,
  select {
    font: inherit;
    color: inherit;
    box-sizing: border-box;
    min-width: 0;
    background: #fff;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    padding: 3px 7px;
    height: 25px;
  }

  select.fontname {
    padding: 2px 4px;
    cursor: pointer;
  }

  button {
    cursor: pointer;
    white-space: nowrap;
  }

  .comment-btn {
    position: relative;
  }

  .comment-btn .badge {
    margin-left: 2px;
    font-size: 10.5px;
    font-weight: 700;
    color: #9b5900;
  }

  button:hover:not(:disabled),
  button.pressed {
    background: #e6f0f7;
    border-color: #8aa8bf;
  }

  button:disabled {
    opacity: 0.5;
    cursor: default;
  }

  .group {
    display: flex;
    gap: 1px;
  }

  .format-more { position: relative; flex: none; }
  .more-trigger { min-width: 30px; font-weight: 700; letter-spacing: 1px; padding: 0 6px; }
  .more-panel { position: absolute; left: 0; top: calc(100% + 5px); z-index: 30; display: grid; gap: 6px; width: max-content; max-width: 92vw; padding: 8px; background: #fff; border: 1px solid #d4d9de; border-radius: 8px; box-shadow: 0 8px 24px #1c283e26; }
  .more-panel.align-right { left: auto; right: 0; }
  .more-row { display: flex; flex-wrap: wrap; align-items: center; gap: 5px; }
  :global(:root[data-theme="dark"]) .more-panel { background: #1e2733; border-color: #324256; }

  .fontname {
    width: 118px;
  }

  .size {
    width: 48px;
  }

  .bold {
    font-weight: bold;
  }

  .italic {
    font-style: italic;
  }

  .underline {
    text-decoration: underline;
  }

  .group > button {
    min-width: 24px;
  }

  .icon-btn,
  .color-tool {
    width: 27px;
    padding: 0;
  }

  .aligns button,
  .icon-group > button {
    display: inline-flex;
    align-items: center;
    justify-content: center;
  }

  .color-picker-wrap,
  .wrap-picker-wrap {
    position: relative;
  }

  .wrap-trigger {
    gap: 2px;
    padding: 0 5px;
  }

  .wrap-trigger .caret {
    font-size: 10px;
    opacity: 0.75;
  }

  .wrap-menu {
    position: absolute;
    top: calc(100% + 4px);
    left: 0;
    z-index: 25;
    display: grid;
    gap: 2px;
    min-width: 176px;
    padding: 4px;
    background: #fff;
    border: 1px solid #bbcbd8;
    border-radius: 7px;
    box-shadow: 0 8px 24px #1c283e26;
  }

  .wrap-menu.align-right {
    left: auto;
    right: 0;
  }

  .wrap-menu button {
    display: flex;
    align-items: center;
    gap: 8px;
    height: 28px;
    border: 0;
    border-radius: 5px;
    padding: 0 8px;
    text-align: left;
    font-size: 12.5px;
  }

  .wrap-menu button[aria-checked='true'] {
    background: #e6f0f7;
    font-weight: 600;
  }

  @container (max-width: 540px) {
    .fontname {
      width: 88px;
    }
  }
</style>

<script>
  import ColorMenu from '../ColorMenu.svelte';
  import SelectMenu from '../ui/SelectMenu.svelte';
  import ToolButton from '../ui/ToolButton.svelte';
  import ToolMenu from '../ui/ToolMenu.svelte';
  import ToolPopover from '../ui/ToolPopover.svelte';
  import { closePopups } from '../ui/popups.js';
  import {
    AlignBottomIcon, AlignCenterIcon, AlignLeftIcon, AlignMiddleIcon, AlignRightIcon, AlignTopIcon, BoldIcon, CaretIcon,
    ClipIcon, ColumnIcon, ColumnWidthIcon, CommentIcon, CommentListIcon, FillDownIcon, FitRowsIcon, FontDecreaseIcon,
    FontIncreaseIcon, ItalicIcon, MergeIcon, OverflowIcon, RowHeightIcon, RowIcon, UnderlineIcon, UnmergeIcon, WrapIcon
  } from '../ui/icons.js';

  const FONTS = ['Times New Roman', 'Arial', 'Calibri', 'Cambria', 'Aptos'].map((f) => ({ value: f, label: f }));
  const TOGGLES = [['bold', 'Đậm', BoldIcon], ['italic', 'Nghiêng', ItalicIcon], ['underline', 'Gạch chân', UnderlineIcon]];
  const ALIGNS = [['left', 'Căn trái', AlignLeftIcon], ['center', 'Căn giữa', AlignCenterIcon], ['right', 'Căn phải', AlignRightIcon]];
  const VALIGNS = [['top', 'Căn trên', AlignTopIcon], ['center', 'Căn giữa dọc', AlignMiddleIcon], ['bottom', 'Căn dưới', AlignBottomIcon]];
  const WRAPS = [['overflow', 'Tràn ô (Overflow)', OverflowIcon], ['wrap', 'Tự xuống dòng (Wrap)', WrapIcon], ['clip', 'Cắt gọn (Clip)', ClipIcon]];

  export let disabled = true;
  export let selectedStyle = {};
  export let fontChoice = 'Times New Roman';
  export let fontSize = '15';
  export let currentWrapMode = 'clip';
  export let exactMerged = false;
  export let canMerge = false;
  export let canUnmerge = false;
  export let canUndo = false;
  export let canRedo = false;
  export let selectedHasNote = false;
  export let noteCount = 0;
  export let openNoteCount = 0;
  export let canOpenNotes = false;
  export let axisMenuKind = '';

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
  export let oncommentlist = () => {};

  let colorOpen = false;
  let fillOpen = false;

  $: textColor = selectedStyle?.color || '#000000';
  $: fillColor = selectedStyle?.fill || '#FFFFFF';
  $: wrapItems = WRAPS.map(([mode, label, icon]) => ({ label, icon, checked: currentWrapMode === mode, onselect: () => onwrapmode(mode) }));

  function stepFontSize(delta) {
    const current = Number(fontSize);
    const base = Number.isFinite(current) && current > 0 ? current : 12;
    const next = Math.max(4, Math.min(96, Math.round(base + delta)));
    fontSize = String(next);
    onformat({ size: next });
  }
</script>

<div class="formatbar" role="group" aria-label="Định dạng Excel" data-can-undo={canUndo} data-can-redo={canRedo} data-undo-ready={!!onundo && !!onredo}>
  <div class="ui-group tall">
    <div class="ui-stack">
      <div class="ui-row">
        <SelectMenu
          editable
          size="sm"
          width="138px"
          ariaLabel="Phông chữ"
          value={fontChoice}
          options={FONTS}
          {disabled}
          onopen={closePopups}
          onchange={(font) => { fontChoice = font; onformat({ font }); }}
        />
        <input
          class="size"
          aria-label="Cỡ chữ"
          title="Cỡ chữ"
          type="number"
          min="4"
          max="96"
          bind:value={fontSize}
          on:change={() => Number(fontSize) > 0 && onformat({ size: Number(fontSize) })}
          {disabled}
        />
        <ToolButton label="Tăng cỡ chữ" icon={FontIncreaseIcon} disabled={disabled || Number(fontSize) >= 96} onclick={() => stepFontSize(1)} />
        <ToolButton label="Giảm cỡ chữ" icon={FontDecreaseIcon} disabled={disabled || Number(fontSize) <= 4} onclick={() => stepFontSize(-1)} />
      </div>
      <div class="ui-row">
        {#each TOGGLES as [key, label, icon] (key)}
          <ToolButton {label} {icon} pressed={!!selectedStyle?.[key]} {disabled} onclick={() => onformat({ [key]: !selectedStyle?.[key] }, key)} />
        {/each}
        <span class="ui-inline-sep" aria-hidden="true"></span>
        <ToolPopover label="Màu nền" bind:open={fillOpen} {disabled}>
          {#snippet trigger()}
            <svg class="ui-icon" viewBox="0 0 20 20" fill="none" aria-hidden="true">
              <path d="M9.3 3.2 14.6 8.5 9 14 3.8 8.8zM4.2 8.6h10M7.2 5.3V2.6M16.4 10.5c-.8 1-1.1 1.6-1.1 2.1a1.1 1.1 0 0 0 2.2 0c0-.5-.3-1.1-1.1-2.1z" stroke="currentColor" stroke-width="1.1" stroke-linecap="round" stroke-linejoin="round" />
              <rect x="3" y="15" width="14" height="3" rx=".6" fill={fillColor} stroke="#9aa9b8" stroke-width=".6" />
            </svg>
            <CaretIcon class="ui-caret" aria-hidden="true" />
          {/snippet}
          <ColorMenu activeColor={fillColor} ariaLabel="Chọn màu nền" resetLabel="Không tô (Trắng)" resetColor="#FFFFFF"
            onpick={(hex) => { fillOpen = false; onformat({ fill: hex }); }} />
        </ToolPopover>
        <ToolPopover label="Màu chữ" bind:open={colorOpen} {disabled}>
          {#snippet trigger()}
            <svg class="ui-icon" viewBox="0 0 20 20" fill="none" aria-hidden="true">
              <path d="M6 12.5 10 3l4 9.5M7.3 9.5h5.4" stroke="currentColor" stroke-width="1.2" stroke-linecap="round" stroke-linejoin="round" />
              <rect x="3" y="15" width="14" height="3" rx=".6" fill={textColor} />
            </svg>
            <CaretIcon class="ui-caret" aria-hidden="true" />
          {/snippet}
          <ColorMenu activeColor={textColor} ariaLabel="Chọn màu chữ" resetLabel="Màu tự động (Đen)" resetColor="#000000"
            onpick={(hex) => { colorOpen = false; onformat({ color: hex }); }} />
        </ToolPopover>
      </div>
    </div>
  </div>

  <div class="ui-group tall">
    <div class="ui-stack">
      <div class="ui-row">
        {#each VALIGNS as [valign, label, icon] (valign)}
          <ToolButton {label} {icon} pressed={selectedStyle?.valign === valign} {disabled} onclick={() => onformat({ valign })} />
        {/each}
        <span class="ui-inline-sep" aria-hidden="true"></span>
        <ToolMenu label="Ngắt dòng văn bản" text="Ngắt dòng" icon={WRAPS.find(([mode]) => mode === currentWrapMode)?.[2] || WrapIcon} items={wrapItems}
          pressed={currentWrapMode === 'wrap'} {disabled} />
      </div>
      <div class="ui-row">
        {#each ALIGNS as [align, label, icon] (align)}
          <ToolButton {label} {icon} pressed={selectedStyle?.align === align} {disabled} onclick={() => onformat({ align })} />
        {/each}
        <span class="ui-inline-sep" aria-hidden="true"></span>
        <ToolButton label="Gộp ô đã chọn" text="Gộp ô" icon={MergeIcon} pressed={exactMerged} disabled={!canMerge} onclick={() => onmerge('merge')} />
        <ToolButton label="Hủy gộp ô" icon={UnmergeIcon} disabled={!canUnmerge} onclick={() => onmerge('unmerge')} />
        <ToolButton label="Sao chép ô trên / điền xuống" shortcut="Ctrl+D" icon={FillDownIcon} {disabled} onclick={onfilldown} />
      </div>
    </div>
  </div>

  <div class="ui-group tall">
    <div class="ui-stack">
      <div class="ui-row">
        <ToolButton label="Chiều rộng cột" icon={ColumnWidthIcon} {disabled} onclick={() => onresizedim('cols')} />
        <ToolButton label="Chiều cao hàng" icon={RowHeightIcon} {disabled} onclick={() => onresizedim('rows')} />
        <ToolButton label="Tự điều chỉnh chiều cao hàng" icon={FitRowsIcon} {disabled} onclick={onfitrows} />
      </div>
      <div class="ui-row">
        <ToolButton label="Thao tác hàng" hint="Chèn hoặc xóa hàng đã chọn" class="row-menu-trigger" icon={RowIcon} pressed={axisMenuKind === 'row'}
          aria-haspopup="menu" aria-expanded={axisMenuKind === 'row'} {disabled} onclick={(e) => onaxismenu('row', e)}>
          <span>Hàng</span><CaretIcon class="ui-caret" aria-hidden="true" />
        </ToolButton>
        <ToolButton label="Thao tác cột" hint="Chèn hoặc xóa cột đã chọn" class="col-menu-trigger" icon={ColumnIcon} pressed={axisMenuKind === 'col'}
          aria-haspopup="menu" aria-expanded={axisMenuKind === 'col'} {disabled} onclick={(e) => onaxismenu('col', e)}>
          <span>Cột</span><CaretIcon class="ui-caret" aria-hidden="true" />
        </ToolButton>
      </div>
    </div>
  </div>

  <div class="ui-group tall">
    <div class="ui-stack">
      <div class="ui-row">
        <ToolButton label={selectedHasNote ? 'Xem/sửa cmt ô đang chọn' : 'Thêm cmt ô đang chọn'} shortcut="Shift+F2" icon={CommentIcon} text="Cmt"
          pressed={selectedHasNote} disabled={!canOpenNotes} onclick={oncomment} />
      </div>
      <div class="ui-row">
        <ToolButton
          label="Danh sách cmt"
          hint={openNoteCount > 0 ? openNoteCount + ' ô chưa Resolve' : noteCount > 0 ? 'Tất cả cmt đã Resolve (' + noteCount + ')' : 'Tất cả cmt trong sheet'}
          class={openNoteCount > 0 ? 'notes-open' : noteCount > 0 ? 'notes-resolved' : ''}
          icon={CommentListIcon}
          text={openNoteCount > 0 ? 'Danh sách (' + openNoteCount + ')' : noteCount > 0 ? 'Danh sách (' + noteCount + ' ✓)' : 'Danh sách cmt'}
          disabled={!canOpenNotes}
          onclick={oncommentlist}
        />
      </div>
    </div>
  </div>
</div>

<style>
  .formatbar{display:flex;flex-wrap:wrap;align-items:center;gap:4px 0;min-width:0;--ui-control:24px;--ui-icon:16px}
  .formatbar :global(.ui-select){height:var(--ui-control)}
  .size{width:46px;height:var(--ui-control);box-sizing:border-box;padding:0 5px;border:1px solid var(--ui-border-strong);border-radius:var(--ui-radius);background:var(--ui-surface);font: inherit}
  .size:disabled{opacity:.5}
  .formatbar :global(.notes-open){color:var(--ui-warm);font-weight:600}
  .formatbar :global(.notes-resolved){color:var(--ui-success);font-weight:600}
</style>

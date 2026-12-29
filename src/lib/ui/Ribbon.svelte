<script>
  import { Tabs } from 'bits-ui';
  import ToolButton from './ToolButton.svelte';
  import { AuditIcon, CollapseIcon, ExpandIcon, FindSheetIcon, SidebarIcon } from './icons.js';
  import { sheetMatches } from '../grid-model.js';
  import { isSheetDone } from '../sheet-done.js';

  let {
    tabs, value = $bindable(), collapsed = $bindable(false), compact = $bindable(false),
    inert = false, collapseKey = '', quick, end, panel, onchange, mod,
    sheets, documentKey, sheetId, doneCount, pageInfo, disabled, onselect, onfind, onaudit
  } = $props();
  let expandedAt = 0;
  let sheetList = $state();
  let scrollTop = $state(0);
  let height = $state(0);
  let query = $state('');
  let pendingOnly = $state(false);
  let filterInput = $state();
  let previousDocument;
  $effect(() => {
    if (documentKey !== previousDocument) {
      previousDocument = documentKey;
      query = '';
      pendingOnly = false;
    }
  });
  const matching = $derived(query.trim() ? sheetMatches(sheets, query) : sheets);
  const filtered = $derived(pendingOnly ? matching.filter(sheet => !isSheetDone(sheet)) : matching);
  const rowHeight = 28;
  const first = $derived(Math.max(0, Math.floor(scrollTop / rowHeight) - 3));
  const visible = $derived(filtered.slice(first, first + Math.ceil(height / rowHeight) + 6));

  // Cuộn đến sheet đang mở cả khi chuyển từ danh sách lỗi.
  $effect(() => {
    const index = filtered.findIndex(sheet => sheet.id === sheetId);
    if (!sheetList || !height) return;
    if (index < 0) {
      sheetList.scrollTop = 0;
      scrollTop = 0;
      return;
    }
    const top = index * rowHeight;
    if (top < sheetList.scrollTop || top + rowHeight > sheetList.scrollTop + height) {
      sheetList.scrollTop = Math.max(0, top - Math.floor(height / 2));
    }
    scrollTop = sheetList.scrollTop;
  });

  function setCollapsed(next) { collapsed = next; onchange(); }
  function press() {
    if (!collapsed) return;
    expandedAt = Date.now();
    setCollapsed(false);
  }
  function doublePress() { if (Date.now() - expandedAt > 600) setCollapsed(!collapsed); }
</script>

<nav class="ribbon" aria-label="Thanh công cụ chính" {inert}>
  <Tabs.Root bind:value orientation="vertical" onValueChange={onchange}>
    <div class="ribbon-top">
      <ToolButton label={compact ? 'Mở thanh bên' : 'Thu gọn thanh bên'} icon={SidebarIcon}
        aria-expanded={!compact} onclick={() => { scrollTop = 0; compact = !compact; onchange(); }} />
      <span class="ui-inline-sep"></span>
      <div class="ui-group quick">{@render quick()}</div>
      <div class="ribbon-end">
        {@render end()}
        <ToolButton label={collapsed ? 'Mở rộng ribbon' : 'Thu gọn ribbon'} shortcut={collapseKey}
          icon={collapsed ? ExpandIcon : CollapseIcon} aria-expanded={!collapsed} onclick={() => setCollapsed(!collapsed)} />
      </div>
    </div>
    <div class="sidebar">
      <h2>Không gian làm việc</h2>
      <Tabs.List class="ribbon-tabs" aria-label="Nhóm lệnh">
        {#each tabs as tab (tab.id)}
          <Tabs.Trigger class="nav-item" value={tab.id} title={tab.label} aria-label={tab.label} onclick={press} ondblclick={doublePress}>
            <tab.icon class="ui-icon" aria-hidden="true" /><span>{tab.label}</span>
          </Tabs.Trigger>
        {/each}
      </Tabs.List>
      <h2>Rà soát</h2>
      <button class="nav-item" {disabled} onclick={onaudit} title="Kiểm tra lỗi hồ sơ" aria-label="Kiểm tra lỗi hồ sơ">
        <AuditIcon class="ui-icon" aria-hidden="true" /><span>Kiểm tra lỗi</span>
      </button>
      <button class="nav-item" {disabled} onclick={onfind} title={'Tìm sheet (' + mod + '+G)'} aria-label="Tìm sheet theo tên">
        <FindSheetIcon class="ui-icon" aria-hidden="true" /><span>Tìm sheet</span><small>{sheets.length}</small>
      </button>
      {#if !compact && sheets.length}
        <div class="sheet-filter">
          <div class="filter-field">
            <FindSheetIcon class="ui-icon" aria-hidden="true"/>
            <input aria-label="Lọc sheet theo tên" placeholder="Lọc tên sheet…" bind:this={filterInput} bind:value={query}
              onkeydown={e => {
                if (e.isComposing) return;
                if (e.key === 'Escape') { e.preventDefault(); query = ''; }
                if (e.key === 'Enter' && !disabled && filtered.length) { e.preventDefault(); onselect(filtered[0].id); }
              }}/>
            {#if query}<button aria-label="Xóa bộ lọc tên sheet" title="Xóa bộ lọc tên sheet" onclick={() => { query = ''; filterInput.focus(); }}>×</button>{/if}
          </div>
          <label><input type="checkbox" bind:checked={pendingOnly}/> Chỉ sheet chưa xong</label>
        </div>
        <div class="sheet-list" bind:this={sheetList} bind:clientHeight={height} onscroll={event => scrollTop = event.currentTarget.scrollTop}>
          <div style:height={filtered.length * rowHeight + 'px'} style:padding-top={first * rowHeight + 'px'}>
            {#each visible as sheet (sheet.id)}
              <button class="sheet" {disabled} aria-current={sheet.id === sheetId ? 'true' : undefined}
                title={sheet.name} onclick={() => onselect(sheet.id)} style:height={rowHeight + 'px'}>
                <i class:done={isSheetDone(sheet)} style:--dot={sheet.color || 'transparent'}></i>
                <span>{sheet.name}</span>
              </button>
            {/each}
          </div>
          {#if !filtered.length}<p role="status">{pendingOnly && !query.trim() ? 'Tất cả sheet đã xong.' : 'Không có sheet khớp bộ lọc.'}</p>{/if}
        </div>
        <div class="progress">
          <div><span><i class="done"></i>Đã xong</span><b>{doneCount} / {sheets.length}</b></div>
          <progress value={doneCount} max={sheets.length || 1} aria-label="Sheet đã xong"></progress>
          {#if pageInfo.total}<div>Trang PDF <b>{pageInfo.page} / {pageInfo.total}</b></div>{/if}
        </div>
      {/if}
    </div>
    <div class="ribbon-body" hidden={collapsed}>
      {#each tabs as tab (tab.id)}
        <Tabs.Content value={tab.id} class="ribbon-panel" tabindex={-1}>{@render panel(tab.id)}</Tabs.Content>
      {/each}
    </div>
  </Tabs.Root>
</nav>

<style>
  .ribbon{position:relative;z-index:50;flex:none;background:var(--ui-bg)}
  .ribbon-top{display:flex;align-items:center;gap:5px;height:var(--top-height);padding:0 10px;border-bottom:1px solid var(--ui-border)}
  .ribbon-end{display:flex;align-items:center;gap:3px;margin-left:auto}
  .sidebar{position:absolute;left:0;top:var(--top-height);height:calc(100dvh - var(--top-height) - var(--status-height));width:var(--rail-width);background:var(--ui-side);border-right:1px solid var(--ui-border);padding:6px 8px 10px;display:flex;flex-direction:column;overflow:auto;container-type:inline-size;font-variant-numeric:tabular-nums}
  .sidebar h2{font-size:var(--fs-small);letter-spacing:.08em;text-transform:uppercase;margin:17px 9px 6px;color:var(--ui-muted)}
  .sidebar h2:first-child{margin-top:9px}
  .sidebar :global(.nav-item),.sheet{display:flex;width:100%;align-items:center;gap:9px;flex:none;border:1px solid transparent;background:transparent;border-radius:6px;text-align:left;height:33px;font-size:var(--fs);padding:0 8px}
  .sidebar :global(.nav-item .ui-icon){color:var(--ui-muted)}
  .sidebar :global(.nav-item[data-state=active]){background:var(--ui-hover);border-color:var(--ui-border);font-weight:600}
  .sidebar :global(.nav-item[data-state=active] .ui-icon),.sheet[aria-current]{color:var(--ui-accent)}
  .sidebar small{margin-left:auto;color:var(--ui-muted);font-size:var(--fs)}
  .sidebar :global(button:focus-visible){outline-offset:-2px}
  .sheet-filter{margin:8px 1px 0;border-top:1px solid var(--ui-border);padding-top:10px}
  .filter-field{display:flex;align-items:center;gap:5px;padding:0 7px;background:var(--ui-surface);border:1px solid var(--ui-border-strong);border-radius:var(--ui-radius);color:var(--ui-muted)}
  .filter-field:focus-within{outline:2px solid var(--ui-focus);outline-offset:1px}
  .filter-field input{min-width:0;width:100%;height:30px;border:0;outline:0;padding:2px;color:var(--ui-text)}
  .filter-field button{border:0;background:transparent;font-size:16px;padding:0 3px;line-height:24px}
  .sheet-filter label{display:flex;align-items:center;gap:6px;min-height:30px;color:var(--ui-muted);cursor:pointer}
  .sheet-filter label input{margin:0}
  .sheet-list p{color:var(--ui-muted);margin:7px;overflow-wrap:anywhere}
  .sheet-list{min-height:64px;flex:1;overflow-y:auto;scrollbar-width:thin;margin:4px 0 10px}
  .sheet{color:var(--ui-muted);padding-left:15px;font-size:var(--fs);gap:12px}
  .sheet[aria-current]{background:var(--ui-accent-soft);font-weight:600}
  .sheet span{overflow:hidden;text-overflow:ellipsis}
  i{display:inline-block;flex:none;width:7px;height:7px;border-radius:50%;background:var(--dot);border:1px solid #778896}
  i.done{background:var(--ui-success);border-color:transparent}
  .progress{background:var(--ui-surface);padding:10px;border:1px solid var(--ui-border);border-radius:7px;color:var(--ui-muted)}
  .progress div{display:flex;justify-content:space-between}
  .progress i{margin-right:7px}
  .progress b{font-family:var(--mono-font);font-size:var(--fs-mono);font-weight:500;color:var(--ui-text)}
  progress{display:block;width:100%;height:5px;margin:9px 0;accent-color:var(--ui-accent)}
  .ribbon-body{margin-left:var(--rail-width);background:var(--ui-surface);border-bottom:1px solid var(--ui-border)}
  .ribbon :global(.ribbon-panel){display:flex;align-items:center;gap:5px 0;flex-wrap:wrap;min-height:44px;padding:6px 12px;outline:0;overflow:auto;max-height:32dvh}
  .ribbon :global(.ribbon-panel[hidden]),.ribbon-body[hidden]{display:none}
  @media (max-height: 560px) {
    .sidebar h2,.sidebar h2:first-child{margin-block:6px 4px}
    .sidebar :global(.nav-item){height:30px}
    .progress{padding-block:7px}
  }
  @container (width < 125px) {
    .sidebar :global(.nav-item){justify-content:center;padding:0}
    .sidebar :global(.nav-item span),.sidebar small,.sidebar h2,.sheet-list,.progress{display:none}
    .sidebar :global(.ribbon-tabs){border-bottom:1px solid var(--ui-border);margin-bottom:5px;padding-bottom:5px}
  }
</style>

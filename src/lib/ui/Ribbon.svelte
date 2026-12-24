<script>
  /** Ribbon gọn: hàng tab và một hàng lệnh. Mọi tab luôn được giữ mount, tab ẩn chỉ bị hidden. */
  import { Tabs } from 'bits-ui';
  import ToolButton from './ToolButton.svelte';
  import { CollapseIcon, ExpandIcon } from './icons.js';
  let {
    tabs, value = $bindable(), collapsed = $bindable(false), inert = false, collapseKey = '',
    quick, end, panel, onchange = () => {}
  } = $props();
  let expandedAt = 0;

  function setCollapsed(next) { collapsed = next; onchange(); }
  function press() {
    if (!collapsed) return;
    expandedAt = Date.now();
    setCollapsed(false);
  }
  // Nhấp đúp tab để thu gọn; lần nhấp đầu vừa mở ribbon thì không thu lại ngay.
  function doublePress() { if (Date.now() - expandedAt > 600) setCollapsed(!collapsed); }
</script>

<nav class="ribbon" aria-label="Thanh công cụ chính" {inert}>
  <Tabs.Root bind:value onValueChange={() => onchange()}>
    <div class="ribbon-top">
      <div class="ui-group quick">{@render quick()}</div>
      <Tabs.List class="ribbon-tabs" aria-label="Nhóm lệnh">
        {#each tabs as tab (tab.id)}
          <Tabs.Trigger class="ribbon-tab" value={tab.id} onclick={press} ondblclick={doublePress}>{tab.label}</Tabs.Trigger>
        {/each}
      </Tabs.List>
      <div class="ribbon-end">
        {@render end()}
        <ToolButton label={collapsed ? 'Mở rộng ribbon' : 'Thu gọn ribbon'} shortcut={collapseKey}
          icon={collapsed ? ExpandIcon : CollapseIcon} aria-expanded={!collapsed} onclick={() => setCollapsed(!collapsed)} />
      </div>
    </div>
    <div class="ribbon-body" hidden={collapsed}>
      {#each tabs as tab (tab.id)}
        <Tabs.Content value={tab.id} class="ribbon-panel" tabindex={-1}>{@render panel(tab.id)}</Tabs.Content>
      {/each}
    </div>
  </Tabs.Root>
</nav>

<style>
  .ribbon{position:relative;z-index:50;flex:none;background:var(--ui-ribbon);border-bottom:1px solid var(--ui-border);font:12px var(--ui-font)}
  .ribbon-top{display:flex;align-items:center;gap:4px;min-height:32px;padding:0 6px}
  .ribbon-end{display:flex;align-items:center;gap:1px;margin-left:auto}
  .ribbon :global(.ribbon-tabs){display:flex;align-self:stretch}
  .ribbon :global(.ribbon-tab){position:relative;height:32px;padding:0 11px;border:0;border-radius:0;background:transparent;color:var(--ui-text);font:13px var(--ui-font)}
  .ribbon :global(.ribbon-tab:hover:enabled){background:var(--ui-hover)}
  .ribbon :global(.ribbon-tab:focus-visible){outline-offset:-3px}
  .ribbon :global(.ribbon-tab[data-state="active"]){color:var(--ui-accent);font-weight:600}
  .ribbon :global(.ribbon-tab[data-state="active"])::after{content:"";position:absolute;inset:auto 10px 2px;height:2px;border-radius:1px;background:var(--ui-accent)}
  .ribbon-body{padding:0 8px 6px}
  .ribbon :global(.ribbon-panel){display:flex;flex-wrap:wrap;align-items:center;gap:2px 0;min-height:34px;padding:4px 8px;border:1px solid var(--ui-border);border-radius:var(--ui-radius-popup);background:var(--ui-surface);box-shadow:var(--ui-card-shadow);outline:0}
  .ribbon :global(.ribbon-panel[hidden]),.ribbon-body[hidden]{display:none}
</style>

<script>
  export let activeColor='', alignRight=false, ariaLabel='Chọn màu', resetLabel='Màu tự động', resetColor='#000000', onpick=()=>{}, embedded=false, showReset=true, disabled=false;
  const themeColors=[
    ['#FFFFFF','#000000','#E7E6E6','#44546A','#4472C4','#ED7D31','#A5A5A5','#FFC000','#5B9BD5','#70AD47'],
    ['#F2F2F2','#7F7F7F','#D0CECE','#D6DCE4','#D9E2F3','#FCE4D6','#EDEDED','#FFF2CC','#DEEBF6','#E2EFDA'],
    ['#D8D8D8','#595959','#AEABAB','#ADB9CA','#B4C6E7','#F8CBAD','#DBDBDB','#FFE699','#BDD7EE','#C6E0B4'],
    ['#BFBFBF','#3F3F3F','#757070','#8496B0','#8EAADB','#F4B084','#C9C9C9','#FFD966','#9BC2E6','#A9D08E'],
    ['#A5A5A5','#262626','#3A3838','#333F4F','#2F5496','#C65911','#7B7B7B','#BF8F00','#2E75B5','#548235'],
    ['#7F7F7F','#0C0C0C','#161616','#222A35','#1F3864','#833C0C','#525252','#806000','#1F4E78','#375623']
  ];
  const standardColors=['#C00000','#FF0000','#FFC000','#FFFF00','#92D050','#00B050','#00B0F0','#0070C0','#002060','#7030A0'];
  $: current=String(activeColor||'').toUpperCase();
</script>

<div class="color-menu" class:align-right={alignRight} class:embedded role={embedded ? 'group' : 'dialog'} aria-label={ariaLabel}>
  <div class="color-heading">Màu chủ đề</div>
  <div class="color-grid">
    {#each themeColors as row,r}
      <div class="color-row" class:theme-top={r===0}>
        {#each row as hex}
          <button type="button" class="swatch" style:--swatch={hex} title={hex} aria-label={hex} aria-pressed={current===hex} {disabled} on:click={()=>onpick(hex)}></button>
        {/each}
      </div>
    {/each}
  </div>
  <div class="color-heading">Màu chuẩn</div>
  <div class="color-row">
    {#each standardColors as hex}
      <button type="button" class="swatch" style:--swatch={hex} title={hex} aria-label={hex} aria-pressed={current===hex} {disabled} on:click={()=>onpick(hex)}></button>
    {/each}
  </div>
  {#if showReset}<button type="button" class="color-reset" {disabled} on:click={()=>onpick(resetColor)}>{resetLabel}</button>{/if}
</div>

<style>
  .color-menu{position:absolute;top:calc(100% + 4px);left:0;z-index:26;background:var(--bg-elevated);color:var(--text-primary);border:1px solid var(--border-menu);border-radius:7px;padding:8px;box-shadow:var(--shadow-menu);width:max-content}
  .color-menu.align-right{left:auto;right:0}
  .color-menu.embedded{position:static;box-sizing:border-box;width:100%;padding:0;border:0;box-shadow:none;background:transparent}
  .color-heading{font-size:11px;font-weight:600;color:var(--text-muted);margin:0 0 5px}
  .color-grid{display:flex;flex-direction:column;gap:2px;margin-bottom:8px}
  .color-row{display:flex;gap:3px}.color-row.theme-top{margin-bottom:4px}
  .color-menu button.swatch,.color-menu button.swatch:hover:not(:disabled),.color-menu button.swatch:active:not(:disabled){width:18px;height:18px;min-width:18px;flex:none;padding:0;border-radius:2px;border:1px solid var(--border-control);background:var(--swatch)}
  .color-menu.embedded .color-row{display:grid;grid-template-columns:repeat(10,minmax(0,1fr))}
  .color-menu.embedded .color-row button.swatch{width:100%;min-width:0;height:auto;aspect-ratio:1}
  .color-menu button.swatch:hover:not(:disabled){outline:2px solid var(--focus-ring);outline-offset:-1px}
  .color-menu button.swatch[aria-pressed="true"]{outline:2px solid #d97706;outline-offset:0}
  .color-menu button:disabled{opacity:.5;cursor:default}
  .color-menu .color-reset{width:100%;height:26px;margin-top:8px;font-size:12px;text-align:center}
</style>

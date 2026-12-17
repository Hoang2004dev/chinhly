<script>
  import { tick } from 'svelte';
  import { clampPercent, shouldAlignRight } from './popover.js';

  export let percent = 100;
  export let presets = [25, 50, 75, 100, 125, 150, 200, 300];
  export let min = 10;
  export let max = 500;
  export let ariaLabel = 'Mức thu phóng (%)';
  export let buttonTitle = 'Chọn mức thu phóng';
  export let menuAriaLabel = 'Mức thu phóng có sẵn';
  export let containerSelector = '';
  export let disabled = false;
  export let open = false;
  export let onchange = () => {};
  export let oncomplete = () => {};
  export let onopen = () => {};

  let wrapEl;
  let draft = '100%';
  let editing = false;
  let alignRight = false;

  $: displayPercent = Math.round(Number(percent) || 100);
  $: if (!editing) draft = displayPercent + '%';
  $: if (disabled && open) open = false;

  function toggleMenu() {
    if (disabled) return;
    if (open) {
      open = false;
      return;
    }
    onopen();
    alignRight = shouldAlignRight(wrapEl, containerSelector, 92);
    open = true;
  }

  function pickPreset(pct) {
    open = false;
    editing = false;
    draft = pct + '%';
    onchange(pct);
    oncomplete();
  }

  function handleFocus(e) {
    editing = true;
    draft = String(displayPercent);
    const inputEl = e.currentTarget;
    tick().then(() => inputEl.select());
  }

  function commit() {
    if (!editing) return;
    editing = false;
    const next = clampPercent(draft, min, max);
    if (next !== null) {
      draft = next + '%';
      onchange(next);
    } else {
      draft = displayPercent + '%';
    }
  }

  function handleKeydown(e) {
    if (e.key === 'Enter') {
      e.preventDefault();
      commit();
      e.currentTarget.blur();
      oncomplete();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      editing = false;
      draft = displayPercent + '%';
      e.currentTarget.blur();
      oncomplete();
    }
  }
</script>

<svelte:window
  on:pointerdown={(e) => {
    if (open && wrapEl && !wrapEl.contains(e.target)) open = false;
  }}
  on:keydown={(e) => {
    if (e.key === 'Escape' && open) {
      open = false;
      e.stopPropagation();
    }
  }}
  on:blur={() => {
    open = false;
  }}
/>

<div class="zoom-wrap" bind:this={wrapEl}>
  <div class="zoom-combo">
    <input
      class="zoom-input"
      type="text"
      inputmode="decimal"
      aria-label={ariaLabel}
      {disabled}
      bind:value={draft}
      on:focus={handleFocus}
      on:blur={commit}
      on:keydown={handleKeydown}
    />
    <button
      type="button"
      class="zoom-arrow"
      title={buttonTitle}
      aria-label={buttonTitle}
      aria-expanded={open}
      aria-haspopup="listbox"
      {disabled}
      on:click={toggleMenu}
    >▾</button>
  </div>
  {#if open}
    <div class="zoom-menu" class:align-right={alignRight} role="listbox" aria-label={menuAriaLabel}>
      {#each presets as pct}
        <button
          type="button"
          role="option"
          aria-selected={displayPercent === pct}
          on:click={() => pickPreset(pct)}
        >{pct}%</button>
      {/each}
    </div>
  {/if}
</div>

<style>
  .zoom-wrap {
    position: relative;
    flex: none;
    display: inline-flex;
    align-items: center;
  }

  .zoom-combo {
    display: inline-flex;
    align-items: center;
    height: 27px;
    background: var(--bg-input);
    border: 1px solid var(--border-control);
    border-radius: 4px;
    overflow: hidden;
  }

  .zoom-combo:focus-within {
    outline: 2px solid var(--focus-ring);
    outline-offset: -1px;
  }

  .zoom-input {
    width: 46px;
    height: 25px;
    border: 0;
    border-radius: 0;
    padding: 0 3px 0 5px;
    text-align: right;
    font-size: 12px;
    font-variant-numeric: tabular-nums;
    background: transparent;
    color: var(--text-primary);
    outline: none;
  }

  .zoom-arrow {
    width: 18px;
    min-width: 18px;
    height: 25px;
    padding: 0;
    border: 0;
    border-left: 1px solid var(--border-subtle);
    border-radius: 0;
    font-size: 10px;
    background: var(--bg-elevated);
    color: var(--text-primary);
  }

  .zoom-arrow:hover:enabled {
    background: var(--bg-hover-strong);
  }

  .zoom-menu {
    position: absolute;
    top: calc(100% + 4px);
    left: 0;
    z-index: 26;
    display: grid;
    min-width: 82px;
    padding: 4px;
    background: var(--bg-elevated);
    color: var(--text-primary);
    border: 1px solid var(--border-menu);
    border-radius: 6px;
    box-shadow: var(--shadow-menu);
  }

  .zoom-menu.align-right {
    left: auto;
    right: 0;
  }

  .zoom-menu button {
    height: 25px;
    border: 0;
    border-radius: 4px;
    text-align: right;
    font-size: 12px;
    padding: 2px 8px;
    font-variant-numeric: tabular-nums;
    background: transparent;
  }

  .zoom-menu button:hover:enabled {
    background: var(--bg-hover);
  }

  .zoom-menu button[aria-selected='true'] {
    background: var(--bg-hover-strong);
    font-weight: 600;
  }
</style>

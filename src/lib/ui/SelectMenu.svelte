<script module>
  let nextId = 0;
</script>

<script>
  /**
   * Ô chọn dùng chung cho toàn app.
   * - Mặc định: chọn một mục trong danh sách; tự có ô tìm kiếm khi danh sách dài.
   * - editable: nhập tự do, danh sách chỉ là gợi ý (phông chữ, mức thu phóng, số pixel).
   */
  import { tick } from 'svelte';
  import { placeMenu } from './popover.js';
  import { SEARCH_THRESHOLD, filterOptions, stepOption, typeaheadOption } from './select-options.js';

  export let value = '';
  /** [{ value, label, hint?, dot?, disabled? }] */
  export let options = [];
  export let ariaLabel;
  export let placeholder = 'Chọn…';
  export let title = '';
  export let disabled = false;
  export let editable = false;
  export let inputmode = 'text';
  export let align = 'left';
  /** md: hộp thoại · sm: thanh công cụ */
  export let size = 'md';
  export let width = 'auto';
  export let open = false;
  /** Gọi khi người dùng chọn mục khác hoặc nhập xong (editable: nhận chuỗi đã nhập). */
  export let onchange = () => {};
  export let onopen = () => {};
  /** editable: gọi khi kết thúc nhập/chọn, để trả focus về nơi khác. */
  export let oncomplete = () => {};

  const id = 'select-menu-' + ++nextId;
  let wrap, trigger, input, menu, searchInput, listEl;
  let query = '', active = -1, draft = '', editing = false, dirty = false, startValue, typed = '', typedAt = 0;

  $: selected = options.find(o => o.value === value);
  $: searchable = !editable && options.length > SEARCH_THRESHOLD;
  $: shown = searchable ? filterOptions(options, query) : options;
  $: if (!editing) draft = String(value ?? '');
  $: if (disabled && open) open = false;
  $: hasDots = options.some(o => o.dot);
  $: activeId = open && active >= 0 && active < shown.length ? `${id}-${active}` : undefined;

  function anchor() { return editable ? input : trigger; }

  async function openMenu() {
    if (disabled || open) return;
    onopen();
    query = '';
    active = options.findIndex(o => o.value === value);
    open = true;
    await tick();
    if (!open || !menu) return;
    menu.showPopover?.();
    if (editable) input.focus({ preventScroll: true }); // Mở bằng nút mũi tên vẫn dùng được bàn phím.
    const rect = wrap.getBoundingClientRect();
    menu.style.minWidth = rect.width + 'px';
    const place = placeMenu(rect, menu.offsetWidth, menu.scrollHeight + 2, window.innerWidth, window.innerHeight);
    // Mở lên trên thì neo theo đáy, để menu không rời ô chọn khi kết quả tìm kiếm ngắn lại.
    Object.assign(menu.style, {
      left: place.left + 'px', maxHeight: place.maxHeight + 'px',
      top: place.up ? 'auto' : place.top + 'px', bottom: place.up ? window.innerHeight - rect.top + 4 + 'px' : 'auto',
    });
    searchInput?.focus({ preventScroll: true });
    reveal();
  }

  function closeMenu(refocus = false) {
    if (!open) return;
    open = false;
    if (refocus) anchor()?.focus({ preventScroll: true });
  }

  function toggleMenu() { if (open) closeMenu(true); else openMenu(); }

  async function reveal() {
    await tick();
    listEl?.children[active]?.scrollIntoView({ block: 'nearest' });
  }

  function moveTo(index) { active = index; reveal(); }

  function pick(option) {
    if (!option || option.disabled) return;
    const changed = option.value !== value;
    closeMenu(!editable);
    if (editable) {
      editing = false;
      onchange(String(option.value));
      syncDraft();
      input.blur(); // Lần bấm sau sẽ chọn lại toàn bộ chữ thay vì gõ nối vào.
      oncomplete();
    } else if (changed) {
      value = option.value;
      onchange(option.value);
    }
  }

  // Nơi gọi có thể từ chối hoặc làm tròn giá trị: luôn hiện lại giá trị thật sau khi nhập.
  async function syncDraft() {
    await tick();
    if (!editing) draft = String(value ?? '');
  }

  function beginEdit() { editing = true; dirty = false; startValue = value; }

  function commit() {
    if (!editing) return;
    editing = false;
    const text = draft.trim();
    // Chỉ ghi khi người dùng thật sự gõ. Giá trị đổi từ bên ngoài (chuyển sheet, đồng bộ)
    // nghĩa là ngữ cảnh đã khác: bỏ bản nháp để không áp nhầm vào ô mới.
    if (dirty && text && value === startValue && text !== String(value ?? '')) onchange(text);
    syncDraft();
  }

  function finishInput() {
    closeMenu();
    commit();
    input.blur();
    oncomplete();
  }

  function handled(e) { e.preventDefault(); e.stopPropagation(); }

  function handleKeydown(e) {
    if (e.isComposing || e.ctrlKey || e.metaKey) return;
    const { key } = e;
    if (key === 'Tab') { closeMenu(e.target === searchInput); return; }
    if (key === 'Escape') {
      if (open) { handled(e); closeMenu(true); }
      else if (editable) { handled(e); editing = false; syncDraft(); input.blur(); oncomplete(); }
      return;
    }
    if (key === 'ArrowDown' || key === 'ArrowUp') {
      handled(e);
      if (!open) openMenu();
      else if (!(key === 'ArrowUp' && e.altKey)) moveTo(stepOption(shown, active, key === 'ArrowDown' ? 1 : -1));
      else closeMenu(true);
      return;
    }
    if (key === 'Enter') {
      handled(e);
      if (open && shown[active]) pick(shown[active]);
      else if (editable) finishInput();
      else if (!open) openMenu();
      return;
    }
    if (editable || e.target === searchInput) return;
    if (key === 'Home' || key === 'End') {
      if (!open) return;
      handled(e);
      moveTo(key === 'Home' ? stepOption(shown, -1, 1) : stepOption(shown, shown.length, -1));
    } else if (key.length === 1 && !e.altKey) {
      if (key === ' ' && (!typed || Date.now() - typedAt > 700)) {
        handled(e);
        if (open) pick(shown[active]); else openMenu();
        return;
      }
      handled(e);
      if (!open) openMenu();
      typed = Date.now() - typedAt > 700 ? key : typed + key;
      typedAt = Date.now();
      tick().then(() => moveTo(typeaheadOption(shown, active, typed)));
    }
  }

  function handleFocusOut(e) {
    if (open && !wrap.contains(e.relatedTarget)) closeMenu();
  }
</script>

<svelte:window
  on:pointerdown={e => { if (open && !wrap.contains(e.target)) closeMenu(); }}
  on:scroll|capture={e => { if (open && !wrap.contains(e.target)) closeMenu(); }}
  on:resize={() => closeMenu()}
  on:blur={() => closeMenu()}
/>

<!-- svelte-ignore a11y_no_static_element_interactions -->
<span class="ui-select {size}" class:open class:disabled style:width bind:this={wrap} on:keydown={handleKeydown} on:focusout={handleFocusOut}>
  {#if editable}
    <input
      class="field" class:right={align === 'right'} type="text" {inputmode} {title} {disabled} autocomplete="off" spellcheck="false"
      role="combobox" aria-label={ariaLabel} aria-autocomplete="none" aria-expanded={open} aria-controls={id} aria-activedescendant={activeId}
      bind:this={input}
      bind:value={draft}
      on:focus={() => { if (!editing) { beginEdit(); tick().then(() => input?.select()); } }}
      on:input={() => { if (!editing) beginEdit(); dirty = true; active = -1; }}
      on:blur={commit}
    />
    <button type="button" class="arrow" tabindex="-1" aria-label={'Mở danh sách: ' + ariaLabel} {disabled}
      on:mousedown|preventDefault on:click={toggleMenu}>
      <svg width="10" height="10" viewBox="0 0 10 10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m2 3.5 3 3 3-3" /></svg>
    </button>
  {:else}
    <button type="button" class="field" class:placeholder={!selected} {title} {disabled}
      role="combobox" aria-label={ariaLabel} aria-haspopup="listbox" aria-expanded={open} aria-controls={id} aria-activedescendant={searchable ? undefined : activeId}
      bind:this={trigger} on:click={toggleMenu}>
      {#if selected?.dot}<i class="dot" style:background={selected.dot}></i>{/if}
      <span class="text">{selected?.label ?? placeholder}</span>
      <svg class="chevron" width="10" height="10" viewBox="0 0 10 10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m2 3.5 3 3 3-3" /></svg>
    </button>
  {/if}

  {#if open}
    <!-- popover đưa menu lên lớp trên cùng nên không bị hộp thoại hay khung cuộn cắt mất.
         preventDefault khi click: ô chọn nằm trong <label> sẽ không bị kích hoạt lại. -->
    <!-- svelte-ignore a11y_click_events_have_key_events -->
    <span class="menu" popover="manual" bind:this={menu} on:click|preventDefault
      on:mousedown={e => { if (e.target !== searchInput) e.preventDefault(); }}>
      {#if searchable}
        <input class="search" type="text" placeholder="Tìm nhanh…" autocomplete="off" spellcheck="false"
          role="combobox" aria-label={'Tìm: ' + ariaLabel} aria-expanded="true" aria-controls={id} aria-activedescendant={activeId}
          bind:this={searchInput} bind:value={query}
          on:input={() => tick().then(() => moveTo(stepOption(shown, -1, 1)))} />
      {/if}
      <span class="choices" role="listbox" {id} aria-label={ariaLabel} bind:this={listEl}>
        {#each shown as o, i (o.value)}
          <!-- svelte-ignore a11y_interactive_supports_focus -->
          <span class="option" class:active={i === active} class:right={align === 'right'} role="option" id={`${id}-${i}`}
            aria-selected={o.value === value} aria-disabled={o.disabled ? 'true' : undefined}
            on:pointermove={() => { if (!o.disabled && active !== i) active = i; }}
            on:click={() => pick(o)}>
            {#if hasDots}<i class="dot" class:blank={!o.dot} style:background={o.dot || null}></i>{/if}
            <span class="text">{o.label}{#if o.hint}<small>{o.hint}</small>{/if}</span>
            {#if !editable}
              <svg class="check" width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m2.5 6.3 2.4 2.4 4.6-5" /></svg>
            {/if}
          </span>
        {/each}
      </span>
      {#if !shown.length}<span class="empty">Không tìm thấy mục phù hợp.</span>{/if}
    </span>
  {/if}
</span>

<style>
  .ui-select{position:relative;display:inline-flex;min-width:0;max-width:100%;height:32px;vertical-align:middle;font-size:var(--fs);font-weight:400;color:var(--ui-text)}
  .ui-select.sm{height:var(--ui-control);font-size:var(--fs)}
  .ui-select .field{flex:1;display:flex;align-items:center;gap:7px;width:100%;min-width:0;height:100%;min-height:0;margin:0;padding:0 9px;border:1px solid var(--ui-border-strong);border-radius:6px;background:var(--ui-surface);color:inherit;font:inherit;text-align:left;transition:border-color .12s,box-shadow .12s}
  .ui-select.sm .field{padding:0 7px;border-radius:4px}
  .ui-select .field:hover:enabled{background:var(--ui-surface);border-color:var(--ui-muted)}
  .ui-select.open .field,.ui-select .field:focus-visible{outline:0;border-color:var(--ui-focus);box-shadow:0 0 0 2px var(--ui-accent-soft)}
  .ui-select.disabled{opacity:.55}
  .ui-select .field:disabled{opacity:1}
  .ui-select .placeholder{color:var(--ui-muted)}
  .ui-select .field .text{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:inherit;font-size:inherit}
  .chevron{flex:none;color:var(--ui-muted);transition:transform .12s}
  .open .chevron,.open .arrow svg{transform:rotate(180deg)}
  .ui-select input.field,.ui-select.sm input.field{padding-right:22px}
  .ui-select .field.right{text-align:right;font-variant-numeric:tabular-nums}
  .ui-select .arrow{position:absolute;right:1px;top:1px;bottom:1px;display:grid;place-items:center;width:20px;height:auto;min-width:0;min-height:0;padding:0;border:0;border-radius:3px;background:transparent;color:var(--ui-muted)}
  .ui-select .arrow:hover:enabled{background:var(--ui-hover)}

  .ui-select .menu{position:fixed;inset:auto;z-index:100;box-sizing:border-box;width:max-content;max-width:min(420px,calc(100vw - 16px));margin:0;padding:4px;flex-direction:column;overflow:hidden;border:1px solid var(--ui-border-strong);border-radius:var(--ui-radius-popup);background:var(--ui-surface);box-shadow:var(--ui-shadow);color:var(--ui-text);font-size:inherit;font-weight:400;text-align:left;white-space:normal;display:flex}
  .ui-select .search{flex:none;width:100%;height:30px;margin:0 0 4px;padding:0 8px;border:1px solid var(--ui-border);border-radius:5px;background:var(--ui-ribbon);font:inherit}
  .ui-select .search:focus{outline:0;border-color:var(--ui-focus)}
  /* WebKit collapses this list to zero height with flex: 1 when measuring the popover. */
  .ui-select .choices{display:block;flex:0 1 auto;min-height:0;overflow:auto;overscroll-behavior:contain}
  .ui-select .option{display:flex;align-items:center;gap:8px;min-height:29px;padding:5px 8px;border-radius:5px;color:inherit;font-size:inherit;cursor:pointer;user-select:none}
  .ui-select.sm .option{min-height:26px;padding:3px 8px}
  .ui-select .option .text{flex:1;min-width:0;overflow-wrap:anywhere;color:inherit;font-size:inherit}
  .ui-select .option.right{text-align:right;font-variant-numeric:tabular-nums}
  .ui-select .option.active{background:var(--ui-hover)}
  .ui-select .option[aria-selected='true']{color:var(--ui-accent-hover);font-weight:600}
  .ui-select .option[aria-disabled='true']{opacity:.45;cursor:default}
  .ui-select small{display:block;font-size:var(--fs-small);font-weight:400;color:var(--ui-muted)}
  .check{flex:none;visibility:hidden;color:var(--ui-accent)}
  .option[aria-selected='true'] .check{visibility:visible}
  .dot{flex:none;width:8px;height:8px;border-radius:50%;box-shadow:inset 0 0 0 1px #0f172a33}
  .dot.blank{visibility:hidden}
  .ui-select .empty{display:block;padding:12px;text-align:center;color:var(--ui-muted);font-size:inherit}
  @media (prefers-reduced-motion:reduce){.ui-select .field,.chevron{transition:none}}
</style>

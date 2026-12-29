<script>
  /** Mục menu: { label, icon?, shortcut?, checked?, danger?, disabled?, title?, onselect } hoặc { separator: true }. */
  import { DropdownMenu } from 'bits-ui';
  import { CheckIcon } from './icons.js';
  let { items, closeOnSelect = true, onpick = () => {} } = $props();
</script>

{#each items as item, i (i)}
  {#if item.separator}
    <DropdownMenu.Separator class="ui-menu-line" />
  {:else}
    {@const Icon = item.icon}
    {@const checkable = item.checked !== undefined}
    <DropdownMenu.Item class={['ui-menu-item', { danger: item.danger }]} disabled={!!item.disabled} title={item.title || undefined}
      textValue={item.label} {closeOnSelect} onSelect={() => { onpick(); item.onselect(); }}>
      {#snippet child({ props })}
        <!-- bits-ui luôn gán role=menuitem, nên mục chọn một phải ghi role sau props. -->
        <div {...props} {...checkable ? { role: 'menuitemradio', 'aria-checked': item.checked, 'data-state': item.checked ? 'checked' : 'unchecked' } : {}}>
          {#if Icon}<Icon class="ui-icon" aria-hidden="true" />{/if}
          <span class="label">{item.label}</span>
          {#if item.shortcut}<kbd>{item.shortcut}</kbd>{/if}
          {#if checkable}<span class="slot">{#if item.checked}<CheckIcon width="14" height="14" aria-hidden="true" />{/if}</span>{/if}
        </div>
      {/snippet}
    </DropdownMenu.Item>
  {/if}
{/each}

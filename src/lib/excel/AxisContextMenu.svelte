<script>
  /** Menu hàng/cột/ô. Vị trí và lúc mở do ExcelPane quyết định, vì chuột phải còn đổi vùng chọn trước khi mở. */
  import { DropdownMenu } from 'bits-ui';
  import { letters } from '../grid-model.js';
  import MenuItems from '../ui/MenuItems.svelte';
  import { returnFocus } from '../ui/popups.js';
  import {
    CommentIcon, DeleteColumnIcon, DeleteIcon, DeleteRowIcon, EyeIcon, EyeOffIcon,
    InsertAboveIcon, InsertBelowIcon, InsertLeftIcon, InsertRightIcon, ResolveIcon
  } from '../ui/icons.js';

  /** { kind: 'row' | 'col', anchor, cellTarget } hoặc null khi đóng. */
  export let axisMenu = null;
  export let region = { r1: 1, c1: 1, r2: 1, c2: 1 };
  export let colReason = '';
  export let rowReason = '';
  export let editReason = '';
  export let rowError = '';
  export let status = '';
  export let working = false;
  export let canHideCols = false;
  export let adjacentHidden = [];
  export let allHidden = [];
  export let onaction = () => {};
  export let onhidecols = () => {};
  export let onshowcols = () => {};
  export let oncomment = () => {};
  export let onresolvecomment = () => {};
  export let ondeletecomment = () => {};
  export let onclose = () => {};
  /** Phần tử nhận lại focus khi menu đóng (lưới ô). */
  export let restore = null;

  function formatCols(cols) {
    if (!cols?.length) return '';
    const parts = [];
    let start = cols[0], prev = cols[0];
    for (let i = 1; i <= cols.length; i++) {
      const cur = cols[i];
      if (cur === prev + 1) { prev = cur; continue; }
      parts.push(start === prev ? letters(start) : letters(start) + '–' + letters(prev));
      start = prev = cur;
    }
    return parts.join(', ');
  }

  $: isCol = axisMenu?.kind === 'col';
  $: cellTarget = axisMenu?.cellTarget || null;
  $: axisReason = isCol ? colReason : rowReason;
  $: colCount = region.c2 - region.c1 + 1;
  $: heading = cellTarget ? 'Ô ' + cellTarget.address
    : isCol ? (colReason ? 'Thao tác cột' : region.c1 === region.c2 ? 'Cột ' + letters(region.c1) : 'Các cột ' + letters(region.c1) + '–' + letters(region.c2))
    : rowReason ? 'Thao tác hàng' : region.r1 === region.r2 ? 'Hàng ' + region.r1 : 'Các hàng ' + region.r1 + '–' + region.r2;
  $: commentItems = !cellTarget ? [] : [
    { label: (cellTarget.hasAny ? 'Xem / trả lời cmt ô ' : 'Thêm cmt ô ') + cellTarget.address, icon: CommentIcon,
      disabled: working || (!cellTarget.canEdit && !cellTarget.hasAny), onselect: () => oncomment(cellTarget) },
    ...(cellTarget.singleOpenThreadId && cellTarget.canEdit ? [{ label: 'Resolve cmt ô ' + cellTarget.address, icon: ResolveIcon,
      disabled: working, onselect: () => onresolvecomment(cellTarget.singleOpenThreadId, true) }] : []),
    ...((cellTarget.singleOwnThreadId || cellTarget.legacyOnly) && cellTarget.canEdit ? [{ label: 'Xóa cmt ô ' + cellTarget.address, icon: DeleteIcon,
      danger: true, disabled: working, onselect: () => ondeletecomment(cellTarget) }] : []),
    { separator: true }
  ];
  $: blocked = !!axisReason || working;
  $: visibilityBlocked = !!editReason || working;
  $: colVisibilityItems = !isCol ? [] : [
    { separator: true },
    {
      label: colCount > 1 ? `Ẩn ${colCount} cột đã chọn` : 'Ẩn cột ' + letters(region.c1),
      icon: EyeOffIcon,
      disabled: blocked || !canHideCols,
      onselect: () => onhidecols()
    },
    ...(adjacentHidden.length ? [{
      label: adjacentHidden.length === 1
        ? 'Hiện cột ' + letters(adjacentHidden[0])
        : 'Hiện cột ' + formatCols(adjacentHidden),
      icon: EyeIcon,
      disabled: visibilityBlocked,
      onselect: () => onshowcols(adjacentHidden)
    }] : []),
    ...(allHidden.length && allHidden.length > adjacentHidden.length ? [{
      label: `Hiện tất cả cột đang ẩn (${allHidden.length})`,
      icon: EyeIcon,
      disabled: visibilityBlocked,
      onselect: () => onshowcols(allHidden)
    }] : [])
  ];
  $: axisItems = [
    { label: isCol ? 'Chèn cột bên trái' : 'Chèn hàng phía trên', icon: isCol ? InsertLeftIcon : InsertAboveIcon, disabled: blocked, onselect: () => onaction(axisMenu.kind, 'before') },
    { label: isCol ? 'Chèn cột bên phải' : 'Chèn hàng phía dưới', icon: isCol ? InsertRightIcon : InsertBelowIcon, disabled: blocked, onselect: () => onaction(axisMenu.kind, 'after') },
    ...colVisibilityItems,
    { separator: true },
    { label: isCol ? 'Xóa cột đã chọn' : 'Xóa hàng đã chọn', icon: isCol ? DeleteColumnIcon : DeleteRowIcon, danger: true, disabled: blocked, onselect: () => onaction(axisMenu.kind, 'delete') }
  ];
</script>

<svelte:window on:uiclosepopups={onclose} on:blur={onclose} />

<DropdownMenu.Root open={!!axisMenu} onOpenChange={(open) => { if (!open) onclose(); }}>
  <DropdownMenu.Portal>
    <!-- Bấm lại đúng nút Hàng/Cột: để nút đó tự đóng menu, tránh đóng rồi mở lại. -->
    <DropdownMenu.Content class="ui-popup ui-menu" align="start" sideOffset={3} collisionPadding={6} preventScroll={false}
      customAnchor={axisMenu?.anchor || null} aria-label={isCol ? 'Thao tác cột' : 'Thao tác hàng'}
      onInteractOutside={(e) => { if (e.target?.closest?.('.row-menu-trigger,.col-menu-trigger')) e.preventDefault(); }}
      onCloseAutoFocus={(e) => { e.preventDefault(); returnFocus(restore); }}>
      <div class="ui-menu-head">{heading}</div>
      <MenuItems items={[...commentItems, ...axisItems]} closeOnSelect={false} />
      {#if rowError}
        <p class="ui-menu-note err" role="alert">{rowError}</p>
      {:else if axisReason || working}
        <p class="ui-menu-note" role="status">{axisReason || status}</p>
      {/if}
    </DropdownMenu.Content>
  </DropdownMenu.Portal>
</DropdownMenu.Root>

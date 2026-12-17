<script>
  import { tick } from 'svelte';
  import { MAX_FOCUS_PRESET_NAME, addFocusPreset, loadFocusPresets, saveFocusPresets } from './focus-presets.js';

  export let onapply = () => {};

  let dialog;
  let nameInput;
  let presets = [];
  let snapshot = [];
  let name = '';
  let pendingDelete = '';
  let notice = '';
  let error = '';

  function readPresets() {
    try {
      return loadFocusPresets(localStorage);
    } catch {
      error = 'Không đọc được danh sách preset Focus Box trên máy.';
      return null;
    }
  }

  export async function open(boxes) {
    snapshot = boxes;
    name = '';
    pendingDelete = '';
    notice = '';
    error = '';
    presets = readPresets() ?? [];
    if (!dialog.open) dialog.showModal();
    await tick();
    nameInput.focus();
  }

  function persist(next) {
    try {
      saveFocusPresets(localStorage, next);
      presets = next;
      return true;
    } catch {
      error = 'Không lưu được thay đổi preset trên máy.';
      return false;
    }
  }

  function save() {
    error = '';
    notice = '';
    pendingDelete = '';
    const latest = readPresets();
    if (!latest) return;
    try {
      const next = addFocusPreset(latest, name, snapshot);
      if (persist(next)) {
        notice = `Đã lưu “${next[0].name}”.`;
        name = '';
        nameInput.focus();
      }
    } catch (issue) {
      error = issue.message;
    }
  }

  function apply(preset) {
    onapply(preset);
    dialog.close();
  }

  function remove(preset) {
    error = '';
    notice = '';
    const latest = readPresets();
    if (!latest) return;
    if (persist(latest.filter(item => item.name !== preset.name))) {
      pendingDelete = '';
      notice = `Đã xóa “${preset.name}”.`;
      nameInput.focus();
    }
  }
</script>

<dialog bind:this={dialog} aria-labelledby="focus-presets-title">
  <h2 id="focus-presets-title">Preset Focus Box</h2>
  <form class="save-preset" on:submit|preventDefault={save}>
    <label for="focus-preset-name">Tên preset</label>
    <div>
      <input id="focus-preset-name" bind:this={nameInput} bind:value={name} maxlength={MAX_FOCUS_PRESET_NAME} required />
      <button type="submit" class="primary">Lưu bộ hiện tại</button>
    </div>
  </form>
  {#if error}<p class="error" role="alert">{error}</p>{/if}
  {#if notice}<p class="notice" role="status">{notice}</p>{/if}
  <div class="preset-list" aria-label="Preset Focus Box đã lưu">
    {#each presets as preset (preset.name)}
      <article>
        <div class="preset-info">
          <strong>{preset.name}</strong>
          <small>{preset.boxes.length} Focus Box</small>
        </div>
        <div class="preset-actions">
          {#if pendingDelete === preset.name}
            <button type="button" aria-label={'Xác nhận xóa ' + preset.name} on:click={() => remove(preset)}>Xác nhận xóa</button>
            <button type="button" on:click={() => { pendingDelete = ''; }}>Hủy</button>
          {:else}
            <button type="button" aria-label={'Nạp preset ' + preset.name} on:click={() => apply(preset)}>Nạp</button>
            <button type="button" aria-label={'Xóa preset ' + preset.name} on:click={() => { pendingDelete = preset.name; notice = ''; error = ''; }}>Xóa</button>
          {/if}
        </div>
      </article>
    {:else}
      {#if !error}<p class="empty">Chưa có preset nào.</p>{/if}
    {/each}
  </div>
  <div class="dialog-buttons"><button type="button" on:click={() => dialog.close()}>Đóng</button></div>
</dialog>

<style>
  dialog{width:min(520px,94vw);max-width:94vw;max-height:88dvh;overflow:auto}
  .save-preset{display:grid;justify-content:stretch;gap:5px;margin:13px 0}
  .save-preset label{font-weight:600}
  .save-preset>div,.preset-actions{display:flex;gap:6px}
  .save-preset input{flex:1;min-width:0}
  .preset-list{border-top:1px solid var(--border-divider)}
  article{display:flex;align-items:center;flex-wrap:wrap;gap:10px;padding:9px 0;border-bottom:1px solid var(--border-divider)}
  .preset-info{flex:1 1 150px;min-width:0;overflow-wrap:anywhere}
  .preset-info small{display:block;margin-top:2px}
  small,.empty{color:var(--text-muted)}
  .error{color:var(--danger-text)}
  .notice{color:var(--green-pill-text)}
</style>

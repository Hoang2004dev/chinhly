<script>
  import { onDestroy, tick } from 'svelte';
  import { matchPdfEntries } from './pdf-folder.js';

  let dialog, search;
  let sheetName = '', entries = [], query = '', pickedId = '', needsMatch = false;
  let resolvePick;
  $: filtered = matchPdfEntries(entries, query);
  $: selected = filtered.find(entry => entry.id === pickedId);

  export async function open(sheet, files, suggestedId, fallback) {
    sheetName = sheet;
    entries = files;
    query = '';
    pickedId = suggestedId;
    needsMatch = fallback;
    const result = new Promise(resolve => { resolvePick = resolve; });
    dialog.showModal();
    await tick();
    search.focus();
    return result;
  }

  function finish(entry = null) {
    const resolve = resolvePick;
    resolvePick = undefined;
    dialog.close();
    resolve?.(entry);
  }

  function useSelected(event) {
    const id = new FormData(event.currentTarget).get('sheet-pdf');
    const entry = filtered.find(file => file.id === id);
    if (entry) finish(entry);
  }

  onDestroy(() => resolvePick?.(null));
</script>

<dialog bind:this={dialog} aria-labelledby="sheet-pdf-title" on:cancel|preventDefault={() => finish()}>
  <h2 id="sheet-pdf-title">Chọn PDF cho sheet “{sheetName}”</h2>
  {#if needsMatch}<p>Không tìm được một PDF trùng tên duy nhất. Chọn tệp để ghép với sheet này.</p>{/if}
  <form on:submit|preventDefault={useSelected}>
    <input type="search" aria-label="Tìm tệp PDF để ghép" placeholder="Tìm tên tệp PDF…" bind:this={search} bind:value={query} />
    <div class="files" role="group" aria-label="PDF trong thư mục">
      {#each filtered as entry (entry.id)}
        <label class:selected={selected?.id === entry.id}>
          <input type="radio" name="sheet-pdf" value={entry.id} checked={selected?.id === entry.id} on:change={() => { pickedId = entry.id; }} />
          <span>{entry.name}</span>
        </label>
      {:else}
        <p>Không có tệp PDF phù hợp.</p>
      {/each}
    </div>
    <div class="dialog-buttons">
      <button type="button" on:click={() => finish()}>Hủy</button>
      <button type="submit" class="primary" disabled={!selected}>Dùng PDF này</button>
    </div>
  </form>
</dialog>

<style>
  dialog{width:min(530px,92vw);max-width:92vw;max-height:88dvh;overflow:auto}
  h2{overflow-wrap:anywhere}
  form{display:grid;justify-content:stretch;gap:8px}
  .files{max-height:min(42dvh,300px);overflow:auto;border:1px solid var(--border-bar);border-radius:4px;background:var(--bg-pane)}
  .files label{display:flex;align-items:center;gap:8px;padding:6px 8px;cursor:pointer;overflow-wrap:anywhere}
  .files label+label{border-top:1px solid var(--border-divider)}
  .files label.selected{background:var(--blue-soft-bg);color:var(--blue-soft-text)}
  .files input{flex:none}
  .files p{padding-inline:8px}
  .dialog-buttons{margin-top:4px}
</style>

<script>
  import {tick} from 'svelte';
  import {indexFolios, matchingFolios, parseFolioRange} from '../folio-lookup.js';
  export let sheet=null;
  export let onjump=async()=>{};
  export let onclose=()=>{};
  let dialog, input, query='', jumping=false, error='';
  $: range=parseFolioRange(query);
  $: entries=indexFolios(sheet?.cells||{});
  $: matches=matchingFolios(entries,range);
  $: if(dialog&&!dialog.open){dialog.showModal();tick().then(()=>input?.focus());}
  async function jump(row){
    if(jumping)return;
    jumping=true;error='';
    try{dialog.close();onclose();await tick();await onjump(row);}
    catch(e){error=e?.message||String(e);}
    finally{jumping=false;}
  }
</script>

<dialog bind:this={dialog} class="folio-dialog" aria-labelledby="folio-title" on:cancel|preventDefault={onclose}>
  <header><div><h2 id="folio-title">Dò số tờ</h2><p>Sheet: {sheet?.name||'—'} · Tìm trong cột F từ hàng 5.</p></div><button type="button" aria-label="Đóng" on:click={onclose}>✕</button></header>
  <label for="folio-query">Số tờ hoặc khoảng tờ</label>
  <input id="folio-query" bind:this={input} bind:value={query} autocomplete="off" placeholder="Ví dụ: 12, 12a hoặc 10–14" on:keydown={e=>{if(e.key==='Enter'&&matches.length){e.preventDefault();jump(matches[0].row);}}}>
  <p class="hint">Tìm cả các khoảng chứa số cần dò. Nhấn Enter để đến kết quả đầu tiên.</p>
  {#if query.trim()&&!range}<p role="alert">Số tờ không hợp lệ. Dùng số nguyên, hậu tố chữ hoặc khoảng tăng dần.</p>{/if}
  {#if error}<p role="alert">{error}</p>{/if}
  <div class="results" aria-live="polite">
    {#if range&&!matches.length}<p>Không có số tờ khớp trong sheet này.</p>{/if}
    {#each matches as item (item.row)}
      <button type="button" class="result" disabled={jumping} on:click={()=>jump(item.row)}><strong>F{item.row} · {item.label}</strong><span>{item.title||'Không có trích yếu'}</span></button>
    {/each}
  </div>
  <footer><span>{range?`${matches.length} kết quả`:''}</span><button type="button" on:click={onclose}>Đóng</button></footer>
</dialog>

<style>
  .folio-dialog{width:min(650px,94vw);max-height:85vh;padding:18px;}
  header,footer{display:flex;justify-content:space-between;align-items:center;gap:12px}h2{margin:0;font-size:18px}p{margin:5px 0 10px}label{display:block;font-weight:600;margin:12px 0 6px}input{box-sizing:border-box;width:100%;padding:9px;font:inherit}.hint{font-size:12px;opacity:.8}.results{max-height:48vh;overflow:auto}.result{width:100%;text-align:left;display:flex;flex-direction:column;gap:4px;margin:4px 0;padding:10px}.result span{font-weight:400}footer{margin-top:12px}
</style>

<script>
  import {isCatalogCodeTab} from '../catalog-format-plan.js';
  import {DUPLEX_FILTERS,colorType} from '../duplex-print.js';
  export let sheets=[];
  export let activeSheetId='';
  export let isGoogle=false;
  export let onapply=async()=>{};
  export let onclose=()=>{};

  const OPTIONS_KEY='doi-chieu.catalogFormatOptions.v1';
  const defaultOpts=()=>({blackText:true,whiteBackground:false,clearNotes:false,extraCols:''});
  function loadOpts(){
    try{
      const raw=JSON.parse(localStorage.getItem(OPTIONS_KEY)||'{}');
      return {
        blackText:typeof raw.blackText==='boolean'?raw.blackText:true,
        whiteBackground:raw.whiteBackground===true,
        clearNotes:raw.clearNotes===true,
        extraCols:['hide','show'].includes(raw.extraCols)?raw.extraCols:''
      };
    }catch{return defaultOpts();}
  }
  function saveOpts(o){
    try{localStorage.setItem(OPTIONS_KEY,JSON.stringify(o));}catch{}
  }

  const initial=loadOpts();
  let dialog,selected=new Set(),query='',color='all',from='',to='',busy=false,error='',confirming=false,initialized=false;
  let blackText=initial.blackText;
  let whiteBackground=initial.whiteBackground;
  let clearNotes=initial.clearNotes;
  let extraCols=initial.extraCols;

  $: candidates=sheets.filter(s=>s.visible!==false&&isCatalogCodeTab(s.name));
  $: shown=candidates.filter(s=>s.name.toLocaleLowerCase('vi').includes(query.trim().toLocaleLowerCase('vi'))&&(color==='all'||colorType(s.color)===color));
  $: count=candidates.filter(s=>selected.has(s.id)).length;
  $: if(dialog&&!dialog.open){dialog.showModal();if(!initialized){initialized=true;selected=new Set(candidates.some(s=>s.id===activeSheetId)?[activeSheetId]:[]);from=candidates[0]?.id||'';to=candidates.at(-1)?.id||'';}}
  function persistCurrent(){saveOpts({blackText,whiteBackground,clearNotes,extraCols});confirming=false;}
  function toggle(id,checked){const next=new Set(selected);if(checked)next.add(id);else next.delete(id);selected=next;confirming=false;}
  function selectShown(checked){const next=new Set(selected);for(const s of shown){if(checked)next.add(s.id);else next.delete(s.id);}selected=next;confirming=false;}
  function selectRange(){
    const a=candidates.findIndex(s=>s.id===from),b=candidates.findIndex(s=>s.id===to);
    if(a<0||b<0){error='Hãy chọn đầu và cuối khoảng.';return;}
    const next=new Set(selected);for(const s of candidates.slice(Math.min(a,b),Math.max(a,b)+1))if(color==='all'||colorType(s.color)===color)next.add(s.id);
    selected=next;error='';confirming=false;
  }
  async function apply(){
    if(!count||busy)return;
    if(!confirming){confirming=true;return;}
    busy=true;error='';
    saveOpts({blackText,whiteBackground,clearNotes,extraCols});
    try{await onapply(candidates.filter(s=>selected.has(s.id)).map(s=>s.id),{blackText,whiteBackground,clearNotes,extraCols});onclose();}
    catch(e){error=e?.message||String(e);}finally{busy=false;}
  }
</script>

<dialog bind:this={dialog} class="format-selection" aria-labelledby="format-selection-title" on:cancel|preventDefault={()=>{if(!busy)onclose();}}>
  <header>
    <div>
      <h2 id="format-selection-title">Format các tab mục lục</h2>
      <p>Chuẩn A–G (46 / 140 / 100 / 310 / 110 / 75 / 70 px · Times New Roman 15 · gộp hàng 1–3 · viền hàng 4+).</p>
    </div>
    <button type="button" disabled={busy} on:click={onclose} aria-label="Đóng">✕</button>
  </header>

  <div class="options-grid" role="group" aria-label="Tùy chọn chuẩn hóa">
    <label class="opt-item"><input type="checkbox" bind:checked={blackText} disabled={busy} on:change={persistCurrent}/> <span>Chữ đen vùng A–G (#000000)</span></label>
    <label class="opt-item"><input type="checkbox" bind:checked={whiteBackground} disabled={busy} on:change={persistCurrent}/> <span>Nền trắng A–G (xóa màu tô)</span></label>
    <label class="opt-item"><input type="checkbox" bind:checked={clearNotes} disabled={busy} on:change={persistCurrent}/> <span>Xóa nội dung cột Ghi chú (G5+)</span></label>
    <label class="opt-item select-opt">
      <span>Cột H trở đi:</span>
      <select bind:value={extraCols} disabled={busy} on:change={persistCurrent}>
        <option value="">Giữ nguyên</option>
        <option value="hide">Ẩn cột H+</option>
        <option value="show">Hiện cột H+</option>
      </select>
    </label>
  </div>

  <div class="controls">
    <label>Từ <select bind:value={from} disabled={busy}>{#each candidates as s}<option value={s.id}>{s.name}</option>{/each}</select></label>
    <label>đến <select bind:value={to} disabled={busy}>{#each candidates as s}<option value={s.id}>{s.name}</option>{/each}</select></label>
    <button type="button" disabled={busy||!candidates.length} on:click={selectRange}>Chọn khoảng</button>
  </div>
  <div class="controls">
    <label>Màu <select bind:value={color} disabled={busy}>{#each DUPLEX_FILTERS as c}<option value={c.value}>{c.label}</option>{/each}</select></label>
    <label>Tìm <input bind:value={query} disabled={busy} placeholder="Tên tab"></label>
    <button type="button" disabled={busy} on:click={()=>selectShown(true)}>Chọn kết quả</button>
    <button type="button" disabled={busy} on:click={()=>selectShown(false)}>Bỏ chọn kết quả</button>
  </div>
  <p class="count-line">Đã chọn <strong>{count}/{candidates.length}</strong> tab có mã (tab chữ và tab ẩn được giữ nguyên).</p>

  <div class="sheet-list">{#each shown as s (s.id)}<label><input type="checkbox" checked={selected.has(s.id)} disabled={busy} on:change={e=>toggle(s.id,e.currentTarget.checked)}><span class="dot" style={'background:'+(s.color||'transparent')}></span> {s.name}</label>{/each}</div>

  {#if confirming}<p class="confirm-banner" role="status">Xác nhận format {count} tab? {blackText?'Chữ đen · ':''}{whiteBackground?'Nền trắng · ':''}{clearNotes?'Xóa cột G · ':''}{extraCols==='hide'?'Ẩn cột H+ · ':extraCols==='show'?'Hiện cột H+ · ':''}{isGoogle?'Thay đổi Google Sheets sẽ lưu trực tiếp và không thể hoàn tác trong ứng dụng.':'Có thể Ctrl+Z trước khi lưu Excel.'}</p>{/if}
  {#if error}<p class="dialog-error" role="alert">{error}</p>{/if}
  <footer><button type="button" disabled={busy} on:click={onclose}>Đóng</button><button type="button" class="primary" disabled={busy||!count} on:click={apply}>{busy?'Đang format…':confirming?`Xác nhận format (${count} tab)`:`Tiếp tục (${count} tab)`}</button></footer>
</dialog>

<style>
  .format-selection{width:min(760px,95vw);max-height:90vh;padding:18px;overflow:auto}
  header,footer,.controls{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
  header{justify-content:space-between;align-items:flex-start}
  h2{margin:0;font-size:18px}
  header p{margin:3px 0 0;font-size:12px;color:var(--ui-muted,#64748b)}
  .options-grid{display:flex;flex-wrap:wrap;gap:8px 16px;padding:9px 11px;margin:10px 0;border:1px solid var(--ui-border,#dce4ee);border-radius:8px;background:var(--ui-ribbon,#f8fafc);font-size:12.5px}
  .opt-item{display:inline-flex;align-items:center;gap:6px;cursor:pointer}
  .select-opt select{height:25px;padding:0 6px}
  .controls{margin:8px 0}.controls label{display:flex;align-items:center;gap:5px;font-size:12.5px}.controls select{max-width:150px}
  .count-line{margin:6px 0;font-size:12.5px}
  .sheet-list{max-height:32vh;overflow:auto;display:flex;flex-wrap:wrap;gap:5px;padding:6px;border:1px solid var(--ui-border-strong,#cbd5e1);border-radius:6px}
  .sheet-list label{padding:4px 7px;display:flex;gap:5px;align-items:center;border:1px solid var(--ui-border,#e2e8f0);border-radius:5px;font-size:12px;cursor:pointer}
  .dot{width:10px;height:10px;border:1px solid rgba(0,0,0,.3);border-radius:2px}
  footer{justify-content:flex-end;margin-top:12px}
  .confirm-banner{margin:10px 0 0;padding:8px 10px;border-radius:6px;border:1px solid #d97706;background:#fff7ed;color:#9a3412;font-weight:600}
  .dialog-error{margin:8px 0 0;color:#c53030;font-weight:600}
  :global(:root[data-theme="dark"]) .confirm-banner{background:#3b2714;border-color:#d97706;color:#fed7aa}
  :global(:root[data-theme="dark"]) .dialog-error{color:#fca5a5}
</style>

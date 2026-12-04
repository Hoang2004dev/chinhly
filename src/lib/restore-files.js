// Load the two remembered documents independently: a missing or invalid file must
// never stop the other pane from opening, or leave its failed native handle open.
export async function loadRememberedDocuments({restore,load,close}){
  const saved=await restore(),loaded=[],warnings=[...(saved.warnings||[])];
  for(const kind of ['excel','pdf']){
    const file=saved[kind];
    if(!file)continue;
    try{await load(kind,file);loaded.push(kind);}
    catch(e){
      await close(file).catch(()=>{});
      warnings.push('Không mở lại được '+file.name+': '+String(e?.message||e));
    }
  }
  return {loaded,warnings};
}

import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtempSync,cpSync,rmSync,copyFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {spawnSync} from 'node:child_process';
const root=fileURLToPath(new URL('../',import.meta.url));
const run=r=>spawnSync(process.execPath,[path.join(r,'scripts/check-source.mjs')],{encoding:'utf8'});
test('complete source resolves all relative imports and includes overlay tests',()=>{const p=run(root);assert.equal(p.status,0,p.stderr);});
test('missing overlay module is caught before npm build',()=>{
 const tmp=mkdtempSync(path.join(tmpdir(),'overlay-source-'));
 try{
  const generated=new Set(['target','gen'].map(name=>path.join(root,'src-tauri',name)));
  for(const d of ['src','scripts','tests','src-tauri']) {
    const source=path.join(root,d);
    cpSync(source,path.join(tmp,d),{recursive:true,filter:file=>!generated.has(file)});
  }
  for(const f of ['package.json','package-lock.json','index.html','vite.config.js','SHA256SUMS.txt','CAI_DAT_LINUX.sh','CHAY_DEV.sh','DONG_GOI_APP.sh'])copyFileSync(path.join(root,f),path.join(tmp,f));
  rmSync(path.join(tmp,'src/lib/text-overlay.js'));
  const p=run(tmp);assert.equal(p.status,1);assert.match(p.stderr,/Missing source: src\/lib\/text-overlay\.js/);assert.match(p.stderr,/App\.svelte: unresolved/);
 }finally{rmSync(tmp,{recursive:true,force:true});}
});

// Dependency-free preflight; catches incomplete extraction before npm or Vite.
import {readdirSync, readFileSync, statSync} from 'node:fs';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {createHash} from 'node:crypto';
const root=fileURLToPath(new URL('../',import.meta.url));
const errors=[];
function exactFile(file){
  const rel=path.relative(root,file);
  if(rel.startsWith('..')||path.isAbsolute(rel))return false;
  let here=root;
  try{for(const part of rel.split(path.sep)){if(!readdirSync(here).includes(part))return false;here=path.join(here,part)}return statSync(here).isFile();}catch{return false}
}
const required=['package.json','package-lock.json','index.html','vite.config.js','src/main.js','src/App.svelte','src/lib/ExcelPane.svelte','src/lib/PdfPane.svelte','src/lib/text-overlay.js','src/lib/pane-layout.js','tests/pane-layout.test.mjs','src/lib/PageOverlay.svelte','tests/text-overlay.test.mjs','tests/overlay-layout.test.mjs','tests/overlay-background.test.mjs','tests/overlay-lock.test.mjs','scripts/pdf-assets.mjs','src-tauri/Cargo.toml','src-tauri/Cargo.lock','src-tauri/tauri.conf.json','src-tauri/src/desktop.rs','src-tauri/src/workbook_io.rs','src-tauri/capabilities/main.json','scripts/build-windows.ps1','CAI_DAT_WIN.sh','CAI_DAT_LINUX.sh','CHAY_DEV.sh','DONG_GOI_APP.sh','scripts/linux-common.sh','src-tauri/tauri.linux.conf.json','src/lib/pdf-cache.js','src/lib/pdf-turbo.js','tests/pdf-cache.test.mjs','tests/pdf-turbo.test.mjs','SHA256SUMS.txt'];
for(const rel of required)if(!exactFile(path.join(root,rel)))errors.push('Missing source: '+rel);
function walk(dir){
  for(const e of readdirSync(dir,{withFileTypes:true})){
    const f=path.join(dir,e.name);if(e.isDirectory())walk(f);
    else if(/\.(?:js|mjs|svelte|css)$/.test(e.name)){
      const s=readFileSync(f,'utf8');
      const pattern=/(?:\bfrom\s*|\bimport\s*(?:\(\s*)?|@import\s*)['"](\.{1,2}\/[^'"\r\n]+)['"]/g;
      for(const [,spec] of s.matchAll(pattern)){
        const dest=path.resolve(path.dirname(f),spec.split(/[?#]/)[0]);
        if(!exactFile(dest))errors.push(path.relative(root,f)+': unresolved '+spec);
      }
    }
  }
}
for(const d of ['src','tests','scripts']){try{walk(path.join(root,d))}catch(e){errors.push(String(e.message))}}
if(process.argv.includes('--verify')){
  try{for(const line of readFileSync(path.join(root,'SHA256SUMS.txt'),'utf8').split(/\r?\n/).filter(Boolean)){
    const match=/^([a-f0-9]{64})  (.+)$/.exec(line);if(!match){errors.push('Invalid SHA256 manifest line');continue;}
    const [,hash,rel]=match,f=path.join(root,rel);
    if(!exactFile(f))errors.push('Missing packaged file: '+rel);
    else if(createHash('sha256').update(readFileSync(f)).digest('hex')!==hash)errors.push('Changed packaged file: '+rel);
  }}catch(e){errors.push(String(e.message))}
}
if(errors.length){console.error('[SOURCE ERROR]\n'+[...new Set(errors)].join('\n')+'\nExtract the FULL CLEAN zip into a new folder. Do not mix with older versions.');process.exitCode=1;}
else console.log('[SOURCE OK] Required files and relative imports'+(process.argv.includes('--verify')?' and SHA256 manifest':'')+' verified.');

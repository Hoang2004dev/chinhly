import { cp, mkdir } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
const root = fileURLToPath(new URL('../', import.meta.url));
const dest = path.join(root, 'public/pdf-assets');
await mkdir(dest, {recursive:true});
for (const name of ['cmaps', 'standard_fonts', 'wasm', 'iccs', 'LICENSE']) {
  await cp(path.join(root, 'node_modules/pdfjs-dist', name), path.join(dest, name), {recursive:true});
}

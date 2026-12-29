import { cp, mkdir, readFile, stat, writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const root = fileURLToPath(new URL('../', import.meta.url));
const srcRoot = path.join(root, 'node_modules/pdfjs-dist');
const dest = path.join(root, 'public/pdf-assets');
const stampFile = path.join(dest, '.pdfjs-version');
const items = ['cmaps', 'standard_fonts', 'wasm', 'iccs', 'LICENSE'];

const pkg = JSON.parse(await readFile(path.join(srcRoot, 'package.json'), 'utf8'));
const version = String(pkg.version || '');

let upToDate = false;
try {
  const prev = (await readFile(stampFile, 'utf8')).trim();
  if (prev === version) {
    await Promise.all(items.map((name) => stat(path.join(dest, name))));
    upToDate = true;
  }
} catch {}

if (!upToDate) {
  await mkdir(dest, { recursive: true });
  await Promise.all(
    items.map((name) => cp(path.join(srcRoot, name), path.join(dest, name), { recursive: true }))
  );
  await writeFile(stampFile, version + '\n', 'utf8');
}

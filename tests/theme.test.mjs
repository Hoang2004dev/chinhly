import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  THEME_DARK,
  THEME_LIGHT,
  VIEW_PREFS_KEY,
  applyDocumentTheme,
  displayTabColor,
  excelBorderColor,
  excelCellPresentation,
  hexLuminance,
  normalizeTheme,
  readStoredTheme
} from '../src/lib/theme.js';

const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

test('theme helpers normalize, persist, and apply document theme cleanly', () => {
  assert.equal(normalizeTheme(undefined), THEME_LIGHT);
  assert.equal(normalizeTheme('sepia'), THEME_LIGHT);
  assert.equal(normalizeTheme('dark'), THEME_DARK);

  const store = new Map();
  const storage = { getItem: k => store.get(k) ?? null };
  assert.equal(readStoredTheme(storage), THEME_LIGHT);

  store.set(VIEW_PREFS_KEY, '{bad json');
  assert.equal(readStoredTheme(storage), THEME_LIGHT);

  store.set(VIEW_PREFS_KEY, JSON.stringify({ theme: 'dark', split: 50 }));
  assert.equal(readStoredTheme(storage), THEME_DARK);

  let metaContent = 'light dark';
  const doc = {
    documentElement: { dataset: {}, style: {} },
    querySelector: sel => (sel === 'meta[name="color-scheme"]' ? { setAttribute: (_k, v) => { metaContent = v; } } : null)
  };
  assert.equal(applyDocumentTheme('dark', doc), THEME_DARK);
  assert.equal(doc.documentElement.dataset.theme, 'dark');
  assert.equal(doc.documentElement.style.colorScheme, 'dark');
  assert.equal(metaContent, 'dark');

  assert.equal(applyDocumentTheme('light', doc), THEME_LIGHT);
  assert.equal(doc.documentElement.dataset.theme, 'light');
  assert.equal(doc.documentElement.style.colorScheme, 'light');
  assert.equal(metaContent, 'light');
});

test('excelCellPresentation keeps light mode intact and maintains contrast in dark mode', () => {
  assert.deepEqual(excelCellPresentation({}, {}, false, false), { background: 'transparent', color: '#222e3c' });
  assert.deepEqual(excelCellPresentation({}, {}, true, false), { background: 'white', color: '#222e3c' });
  assert.deepEqual(excelCellPresentation({ fill: '#E2EFDA', color: '#000000' }, {}, true, false), {
    background: '#E2EFDA',
    color: '#000000'
  });

  // Unstyled & paper-white cells adapt to dark sheet surface and readable ink.
  assert.deepEqual(excelCellPresentation({}, {}, false, true), {
    background: 'transparent',
    color: 'var(--sheet-text)'
  });
  assert.deepEqual(excelCellPresentation({}, { fill: '#ffffff', color: '#000000' }, true, true), {
    background: 'var(--sheet-cell-bg)',
    color: 'var(--sheet-text)'
  });
  assert.deepEqual(excelCellPresentation({ fill: '#FFFFFF', color: '#000000' }, {}, true, true), {
    background: 'var(--sheet-cell-bg)',
    color: 'var(--sheet-text)'
  });

  // Pastel/bright highlights keep exact fill and stay dark-ink readable.
  assert.deepEqual(excelCellPresentation({ fill: '#FFFF00' }, {}, true, true), {
    background: '#FFFF00',
    color: '#1b2735'
  });
  assert.deepEqual(excelCellPresentation({ fill: '#E2EFDA', color: '#FFFFFF' }, {}, true, true), {
    background: '#E2EFDA',
    color: '#1b2735'
  });

  // Dark explicit fills use light ink.
  assert.deepEqual(excelCellPresentation({ fill: '#222A35' }, {}, true, true), {
    background: '#222A35',
    color: '#eef4fa'
  });

  // Dark chromatic text on unstyled canvas is lifted to stay readable, while bright red stays exact.
  const lifted = excelCellPresentation({ color: '#002060' }, {}, true, true);
  assert.equal(lifted.background, 'var(--sheet-cell-bg)');
  assert.ok(hexLuminance(lifted.color) > 0.45);
  assert.deepEqual(excelCellPresentation({ color: '#FF0000' }, {}, true, true), {
    background: 'var(--sheet-cell-bg)',
    color: '#FF0000'
  });
});

test('borders and black-marked sheet tabs stay visible in dark mode', () => {
  assert.equal(excelBorderColor('#000000', false), '#000000');
  assert.equal(excelBorderColor('#000000', true), '#6d8094');
  assert.equal(excelBorderColor('#FF0000', true), '#FF0000');

  assert.equal(displayTabColor('', true), 'transparent');
  assert.equal(displayTabColor('#000000', false), '#000000');
  assert.equal(displayTabColor('#000000', true), 'var(--tab-mark-black)');
  assert.equal(displayTabColor('#00B050', true), '#00B050');
});

test('theme toggle, startup hydration, and native window permission are wired', () => {
  const main = read('src/main.js');
  const app = read('src/App.svelte');
  const css = read('src/style.css');
  const caps = JSON.parse(read('src-tauri/capabilities/main.json'));

  assert.match(main, /applyDocumentTheme\(readStoredTheme\(\)\)/);
  assert.match(app, /role="group" aria-label="Chế độ giao diện"/);
  assert.match(app, /Giao diện tối/);
  assert.match(app, /windowApi\?\.setTheme\?\.\(theme\)/);
  assert.match(app, /JSON\.stringify\(\{[^}]*\btheme\b[^}]*\}\)/);
  assert.match(css, /:root\[data-theme="dark"\]/);
  assert.ok(caps.permissions.includes('core:window:allow-set-theme'));
});

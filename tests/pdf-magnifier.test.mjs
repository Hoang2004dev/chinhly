import test from 'node:test';
import assert from 'node:assert/strict';
import { defaultKeys, normalizeKeymap, shortcutAction } from '../src/lib/keys.js';
import { magnifierWidth } from '../src/lib/pdf/magnifier.js';

const event = (key, options = {}) => ({ key, ctrlKey: false, metaKey: false, altKey: false, shiftKey: false, ...options });

test('PDF magnifier shortcut is configurable and respects PDF visibility and typing', () => {
  assert.equal(defaultKeys.pdfMagnifier, 'Alt+L');
  const keymap = normalizeKeymap({ pdfMagnifier: 'Alt+K' });
  const shortcut = event('k', { altKey: true });
  assert.equal(shortcutAction(shortcut, keymap), 'pdfMagnifier');
  assert.equal(shortcutAction(shortcut, keymap, { pdfVisible: false }), '');
  assert.equal(shortcutAction(shortcut, keymap, { pdfLoaded: false }), '');
  assert.equal(shortcutAction(shortcut, keymap, { input: true }), '');
});

test('magnifier doubles its maximum width while fitting a narrower PDF workspace',()=>{
  assert.equal(magnifierWidth(1200),720);
  assert.equal(magnifierWidth(400),388);
  assert.equal(magnifierWidth(0),720);
  assert.equal(magnifierWidth(8),1);
});

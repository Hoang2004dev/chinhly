import test from 'node:test';
import assert from 'node:assert/strict';
import {
  SHEET_PROVIDER_METHODS,
  assertSheetProvider,
  LocalWorkbookProvider
} from '../src/lib/services/sheet-provider.js';
import { WorkspaceBridge } from '../src/lib/services/workspace-bridge.js';
import { WorkbookClient } from '../src/lib/workbook-client.js';
import {
  CONNECTOR_KINDS,
  ConnectorRegistry,
  createIntegrationHub
} from '../src/lib/services/connector-registry.js';
import { registerWorkspaceTools } from '../src/lib/services/register-workspace-tools.js';
import { computeAlignRight, clampMenuPosition, clampPercent } from '../src/lib/ui/popover.js';

function fakeClient() {
  const calls = [];
  const client = {};
  for (const method of SHEET_PROVIDER_METHODS) {
    client[method] = (...args) => {
      calls.push([method, args]);
      return { ok: true, method, args };
    };
  }
  return { client, calls };
}

test('SheetProvider contract validates backends and LocalWorkbookProvider delegates cleanly', () => {
  assert.throws(() => assertSheetProvider(null), /không hợp lệ/);
  assert.throws(() => assertSheetProvider({ open() {} }), /thiếu phương thức bắt buộc/);

  const { client, calls } = fakeClient();
  const provider = assertSheetProvider(new LocalWorkbookProvider(client));
  assert.equal(provider.id, 'local-xlsx');
  assert.equal(provider.kind, 'local');
  assert.equal(provider.capabilities.saveLocal, true);
  assert.equal(provider.capabilities.remoteSync, false);

  provider.edit('s1', [{ r: 1, c: 2, value: 'ok' }]);
  provider.merge('s1', { r1: 1, c1: 1, r2: 2, c2: 2 }, 'merge');
  provider.close('done');
  assert.deepEqual(calls.map(([m]) => m), ['edit', 'merge', 'close']);
});

test('Opening a local workbook transfers only a complete, explicitly owned buffer', async (t) => {
  const originalWorker = globalThis.Worker;
  t.after(() => {
    if (originalWorker === undefined) delete globalThis.Worker;
    else globalThis.Worker = originalWorker;
  });
  globalThis.Worker = class {
    postMessage(message, transfer) {
      const { key, args } = structuredClone(message, { transfer });
      this.onmessage({ data: { key, result: [...args[0]] } });
    }
    terminate() {}
  };

  const provider = new LocalWorkbookProvider(new WorkbookClient());
  const owned = Uint8Array.of(1, 2, 3);
  assert.deepEqual(await provider.open(owned, { transferSource: true }), [1, 2, 3]);
  assert.equal(owned.byteLength, 0);

  const retained = Uint8Array.of(4, 5, 6);
  assert.deepEqual(await provider.open(retained), [4, 5, 6]);
  assert.deepEqual(await provider.open(retained.subarray(1), { transferSource: true }), [5, 6]);
  assert.equal(retained.byteLength, 3);
  provider.close();
});

test('WorkspaceBridge registers tools, exposes schemas, executes actions and isolates subscriber errors', async () => {
  const bridge = new WorkspaceBridge();
  const events = [];
  bridge.on('tool:executed', (e) => events.push(e.name));
  bridge.on('tool:executed', () => {
    throw Error('broken plugin listener');
  });

  let overlayState = { enabled: false, settings: { column: -1 } };
  const dispose = registerWorkspaceTools(bridge, {
    getContext: () => ({ excel: { sheetId: 's1' }, pdf: { page: 3, total: 10 }, overlayOn: overlayState.enabled }),
    readSheet: async (id) => ({ id: id || 's1', cells: { A1: { text: 'Hi' } } }),
    editCells: async (changes, sheetId) => ({ updated: changes.length, sheetId: sheetId || 's1' }),
    goToCell: async (loc) => loc,
    goToPdfPage: (page) => ({ page }),
    rotatePdf: async () => ({ rotation: 90 }),
    configureOverlay: ({ enabled, settings }) => {
      if (typeof enabled === 'boolean') overlayState.enabled = enabled;
      if (settings) overlayState.settings = { ...overlayState.settings, ...settings };
      return overlayState;
    },
    saveDocument: async (copy) => ({ saved: true, copy })
  });

  const tools = bridge.listTools();
  assert.equal(tools.length, 8);
  assert.ok(tools.every((t) => t.name && t.description && t.schema?.type === 'object'));

  assert.deepEqual(await bridge.execute('workspace.getContext'), {
    excel: { sheetId: 's1' },
    pdf: { page: 3, total: 10 },
    overlayOn: false
  });
  assert.deepEqual(
    await bridge.execute('excel.editCells', { sheetId: 's1', changes: [{ r: 5, c: 2, value: '001' }] }),
    { updated: 1, sheetId: 's1' }
  );
  assert.deepEqual(await bridge.execute('pdf.gotoPage', { page: 4 }), { page: 4 });
  assert.deepEqual(
    await bridge.execute('overlay.configure', { enabled: true, settings: { column: -2, columns: [2, 3, 4, 6] } }),
    { enabled: true, settings: { column: -2, columns: [2, 3, 4, 6] } }
  );
  assert.deepEqual(events, ['workspace.getContext', 'excel.editCells', 'pdf.gotoPage', 'overlay.configure']);

  await assert.rejects(() => bridge.execute('unknown.tool'), /Không tìm thấy lệnh workspace/);
  dispose();
  assert.equal(bridge.listTools().length, 0);
});

test('ConnectorRegistry supports MCP, API, Agent and SheetProvider lifecycles cleanly', async () => {
  const { bridge, connectors } = createIntegrationHub();
  assert.deepEqual(CONNECTOR_KINDS, ['mcp', 'api', 'agent', 'sheet-provider']);
  assert.throws(() => connectors.register({ id: 'x', name: 'Bad', kind: 'other' }), /không hỗ trợ/);

  let connectedBridge = null;
  let disconnected = false;
  connectors.register({
    id: 'sheets-mcp',
    name: 'Google Sheets MCP',
    kind: 'mcp',
    capabilities: ['read', 'write'],
    async connect(b) {
      connectedBridge = b;
    },
    async disconnect() {
      disconnected = true;
    }
  });
  connectors.register({
    id: 'ocr-agent',
    name: 'Metadata AI Agent',
    kind: 'agent',
    async connect() {
      throw Error('API key missing');
    }
  });

  assert.throws(() => connectors.register({ id: 'sheets-mcp', name: 'Dup', kind: 'mcp' }), /đã được đăng ký/);
  assert.equal(connectors.list('mcp').length, 1);
  assert.equal(connectors.list().length, 2);

  const status = await connectors.connect('sheets-mcp', bridge);
  assert.equal(status.state, 'connected');
  assert.equal(connectedBridge, bridge);

  await assert.rejects(() => connectors.connect('ocr-agent', bridge), /API key missing/);
  assert.equal(connectors.status('ocr-agent').state, 'error');
  assert.equal(connectors.status('ocr-agent').error, 'API key missing');

  await connectors.unregister('sheets-mcp');
  assert.equal(disconnected, true);
  assert.equal(connectors.get('sheets-mcp'), null);
});

test('popover geometry and percent clamping stay within bounds', () => {
  assert.equal(computeAlignRight({ left: 500, right: 560 }, { left: 0, right: 600 }, 200), true);
  assert.equal(computeAlignRight({ left: 40, right: 100 }, { left: 0, right: 600 }, 200), false);
  assert.equal(computeAlignRight({ left: 100, right: 140 }, { left: 0, right: 200 }, 200), false);
  assert.deepEqual(clampMenuPosition(900, 700, 220, 160, 1000, 750, 6), { x: 774, y: 584 });
  assert.deepEqual(clampMenuPosition(-10, -5, 220, 160, 1000, 750, 6), { x: 6, y: 6 });
  assert.equal(clampPercent('125%', 25, 500), 125);
  assert.equal(clampPercent('5', 25, 500), 25);
  assert.equal(clampPercent('900', 25, 500), 500);
  assert.equal(clampPercent('abc', 25, 500), null);
});

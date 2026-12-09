import { WorkspaceBridge } from './workspace-bridge.js';

export const CONNECTOR_KINDS = Object.freeze(['mcp', 'api', 'agent', 'sheet-provider']);

/**
 * Pluggable registry for external connectors (MCP servers, HTTP APIs, AI Agents,
 * or alternative spreadsheet providers). Keeps lifecycle isolated from UI code.
 */
export class ConnectorRegistry {
  constructor() {
    this._entries = new Map();
  }

  register(connector) {
    if (!connector || typeof connector !== 'object') {
      throw TypeError('Connector không hợp lệ.');
    }
    const id = typeof connector.id === 'string' ? connector.id.trim() : '';
    const name = typeof connector.name === 'string' ? connector.name.trim() : '';
    if (!id || !name) {
      throw TypeError('Connector cần có id và name.');
    }
    if (!CONNECTOR_KINDS.includes(connector.kind)) {
      throw TypeError(`Loại connector không hỗ trợ: ${connector.kind}`);
    }
    if (this._entries.has(id)) {
      throw Error(`Connector "${id}" đã được đăng ký.`);
    }
    this._entries.set(id, {
      connector,
      state: 'disconnected',
      error: '',
      connectedAt: null
    });
    return () => this.unregister(id);
  }

  async unregister(id) {
    const entry = this._entries.get(id);
    if (!entry) return false;
    if (entry.state === 'connected') {
      await this.disconnect(id);
    }
    return this._entries.delete(id);
  }

  get(id) {
    return this._entries.get(id)?.connector ?? null;
  }

  list(kind = '') {
    const out = [];
    for (const { connector, state, error, connectedAt } of this._entries.values()) {
      if (kind && connector.kind !== kind) continue;
      out.push({
        id: connector.id,
        name: connector.name,
        kind: connector.kind,
        capabilities: connector.capabilities ? [...connector.capabilities] : [],
        state,
        error,
        connectedAt
      });
    }
    return out;
  }

  async connect(id, bridge, config = {}) {
    const entry = this._entries.get(id);
    if (!entry) throw Error(`Không tìm thấy connector: ${id}`);
    if (entry.state === 'connected') return this.status(id);
    entry.state = 'connecting';
    entry.error = '';
    try {
      if (typeof entry.connector.connect === 'function') {
        await entry.connector.connect(bridge, config);
      }
      entry.state = 'connected';
      entry.connectedAt = Date.now();
      bridge?.emit?.('connector:connected', { id, kind: entry.connector.kind });
      return this.status(id);
    } catch (err) {
      entry.state = 'error';
      entry.error = String(err?.message || err);
      throw err;
    }
  }

  async disconnect(id, bridge = null) {
    const entry = this._entries.get(id);
    if (!entry) return null;
    if (entry.state === 'disconnected') return this.status(id);
    try {
      if (typeof entry.connector.disconnect === 'function') {
        await entry.connector.disconnect(bridge);
      }
    } finally {
      entry.state = 'disconnected';
      entry.connectedAt = null;
      bridge?.emit?.('connector:disconnected', { id, kind: entry.connector.kind });
    }
    return this.status(id);
  }

  status(id) {
    const entry = this._entries.get(id);
    if (!entry) return null;
    return {
      id: entry.connector.id,
      name: entry.connector.name,
      kind: entry.connector.kind,
      state: entry.state,
      error: entry.error,
      connectedAt: entry.connectedAt
    };
  }
}

export function createIntegrationHub() {
  return {
    bridge: new WorkspaceBridge(),
    connectors: new ConnectorRegistry()
  };
}

/**
 * Framework-agnostic workspace command bus and context gateway.
 *
 * External integrations (MCP tools, REST APIs, AI Agents) interact with the
 * live desktop workspace exclusively through WorkspaceBridge rather than
 * coupling directly to Svelte components or internal DOM state.
 */

export class WorkspaceBridge {
  constructor() {
    this._tools = new Map();
    this._listeners = new Map();
    this._contextReader = () => ({});
  }

  setContextReader(reader) {
    if (typeof reader !== 'function') {
      throw TypeError('Context reader phải là hàm.');
    }
    this._contextReader = reader;
  }

  getContext() {
    return this._contextReader();
  }

  registerTool(name, definition) {
    if (typeof name !== 'string' || !name.trim()) {
      throw TypeError('Tên tool không hợp lệ.');
    }
    if (!definition || typeof definition.handler !== 'function') {
      throw TypeError(`Tool "${name}" cần có hàm handler.`);
    }
    const key = name.trim();
    this._tools.set(key, {
      name: key,
      description: String(definition.description || ''),
      schema: definition.schema || { type: 'object', properties: {} },
      handler: definition.handler
    });
    return () => this.unregisterTool(key);
  }

  unregisterTool(name) {
    return this._tools.delete(name);
  }

  hasTool(name) {
    return this._tools.has(name);
  }

  listTools() {
    return [...this._tools.values()].map(({ name, description, schema }) => ({
      name,
      description,
      schema
    }));
  }

  async execute(name, params = {}) {
    const tool = this._tools.get(name);
    if (!tool) {
      throw Error(`Không tìm thấy lệnh workspace: ${name}`);
    }
    try {
      const result = await tool.handler(params ?? {});
      this.emit('tool:executed', { name, params, result });
      return result;
    } catch (error) {
      this.emit('tool:error', { name, params, error: String(error?.message || error) });
      throw error;
    }
  }

  on(event, listener) {
    if (typeof listener !== 'function') {
      throw TypeError('Listener phải là hàm.');
    }
    if (!this._listeners.has(event)) {
      this._listeners.set(event, new Set());
    }
    const bucket = this._listeners.get(event);
    bucket.add(listener);
    return () => {
      bucket.delete(listener);
      if (!bucket.size) this._listeners.delete(event);
    };
  }

  emit(event, payload) {
    const bucket = this._listeners.get(event);
    if (!bucket) return;
    for (const listener of [...bucket]) {
      try {
        listener(payload);
      } catch {
        // Isolate subscriber errors so workspace mutations never break.
      }
    }
  }
}

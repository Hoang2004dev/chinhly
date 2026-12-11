/**
 * Registers the standard desktop workspace command set onto a WorkspaceBridge.
 * Each tool has an MCP/function-calling compatible JSON schema so future
 * MCP servers, HTTP APIs, or AI Agents can discover and invoke workspace
 * operations safely without coupling to Svelte components.
 */
export function registerWorkspaceTools(bridge, actions) {
  bridge.setContextReader(() => actions.getContext());

  const disposers = [
    bridge.registerTool('workspace.getContext', {
      description: 'Read current Excel/PDF workspace context (active sheet, cell, selection, PDF page, overlay settings).',
      schema: { type: 'object', properties: {} },
      handler: () => actions.getContext()
    }),
    bridge.registerTool('excel.readSheet', {
      description: 'Read cells, merges and bounds of the active or specified Excel worksheet.',
      schema: {
        type: 'object',
        properties: { sheetId: { type: 'string', description: 'Optional worksheet ID; defaults to active sheet.' } }
      },
      handler: ({ sheetId } = {}) => actions.readSheet(sheetId)
    }),
    bridge.registerTool('excel.editCells', {
      description: 'Apply structured cell edits on an Excel worksheet with full undo history.',
      schema: {
        type: 'object',
        required: ['changes'],
        properties: {
          sheetId: { type: 'string' },
          changes: {
            type: 'array',
            items: {
              type: 'object',
              required: ['r', 'c'],
              properties: {
                r: { type: 'integer', minimum: 1 },
                c: { type: 'integer', minimum: 1 },
                value: { type: 'string' },
                format: { type: 'object' }
              }
            }
          }
        }
      },
      handler: ({ sheetId, changes } = {}) => actions.editCells(changes, sheetId)
    }),
    bridge.registerTool('excel.goto', {
      description: 'Navigate selection and viewport to a specific sheet and A1 cell address.',
      schema: {
        type: 'object',
        required: ['sheetId', 'cell'],
        properties: {
          sheetId: { type: 'string' },
          cell: { type: 'string', description: 'A1-style cell address such as H5.' }
        }
      },
      handler: ({ sheetId, cell } = {}) => actions.goToCell({ sheetId, cell })
    }),
    bridge.registerTool('pdf.gotoPage', {
      description: 'Jump the PDF viewer to a 1-based page number.',
      schema: {
        type: 'object',
        required: ['page'],
        properties: { page: { type: 'integer', minimum: 1 } }
      },
      handler: ({ page } = {}) => actions.goToPdfPage(page)
    }),
    bridge.registerTool('pdf.rotate', {
      description: 'Rotate the PDF view clockwise by 90 degrees.',
      schema: { type: 'object', properties: {} },
      handler: () => actions.rotatePdf()
    }),
    bridge.registerTool('overlay.configure', {
      description: 'Update PDF text-overlay configuration (column, columns, firstRow, color, opacities, enabled).',
      schema: {
        type: 'object',
        properties: {
          enabled: { type: 'boolean' },
          settings: { type: 'object' }
        }
      },
      handler: ({ enabled, settings } = {}) => actions.configureOverlay({ enabled, settings })
    }),
    bridge.registerTool('document.save', {
      description: 'Save current Excel workbook changes (original file or copy).',
      schema: {
        type: 'object',
        properties: { copy: { type: 'boolean', default: false } }
      },
      handler: ({ copy = false } = {}) => actions.saveDocument(Boolean(copy))
    })
  ];

  return () => {
    for (const dispose of disposers) dispose();
  };
}

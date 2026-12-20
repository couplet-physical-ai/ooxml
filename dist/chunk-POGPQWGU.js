import { readVisioStencil, loadVisioStencilEditor } from 'ooxml-core/visio';

// src/visio/stencil-worker-request.ts
async function processStencilRequest(request) {
  if (request.type === "read")
    return { type: "read", value: await readVisioStencil(request.source) };
  let editor = await loadVisioStencilEditor();
  if (request.type === "create")
    return { type: "create", value: await editor.createVisioStencil() };
  let result = await editor.editVisioStencil(request.source, request.edit);
  return { type: "edit", value: { ...result, changed: result.bytes !== request.source } };
}

export { processStencilRequest };

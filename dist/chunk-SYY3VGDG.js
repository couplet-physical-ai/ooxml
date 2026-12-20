import { requestIsolated } from './chunk-4WOJ6OMI.js';

// src/visio/stencil-client.ts
async function requestStencil(request) {
  if (typeof Worker > "u") {
    let { processStencilRequest } = await import('./stencil-worker-request-RUNOV5KF.js');
    return (await processStencilRequest(request)).value;
  }
  let worker = new Worker(new URL("./stencil-worker.js", import.meta.url), { type: "module" }), failed = "The Visio stencil worker failed.", data = await requestIsolated(worker, request, {
    timeout: "The stencil exceeded the isolated editing time limit.",
    failed
  });
  if (data.type === "error") throw new Error(data.message);
  if (data.type !== request.type || !("value" in data)) throw new Error(failed);
  return data.value;
}
var readStencil = (source) => requestStencil({ type: "read", source }), createStencil = () => requestStencil({ type: "create" }), editStencil = (source, edit) => requestStencil({ type: "edit", source, ...edit ? { edit } : {} });

export { createStencil, editStencil, readStencil };

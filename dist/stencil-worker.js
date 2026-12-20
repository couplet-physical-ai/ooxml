import { processStencilRequest } from './chunk-POGPQWGU.js';

// src/visio/stencil-worker.ts
if (typeof WorkerGlobalScope < "u" && self instanceof WorkerGlobalScope) {
  let worker = self;
  worker.addEventListener("message", async (event) => {
    if (!(event.origin && event.origin !== worker.location.origin))
      try {
        worker.postMessage(await processStencilRequest(event.data));
      } catch (cause) {
        let message = cause instanceof Error ? cause.message : String(cause);
        worker.postMessage({ type: "error", message: message.slice(0, 4096) });
      }
  });
}

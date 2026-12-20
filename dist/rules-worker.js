import { checkVisioValidationRules } from 'ooxml-core/visio';

// src/visio/rules-worker.ts
if (typeof WorkerGlobalScope < "u" && self instanceof WorkerGlobalScope) {
  let worker = self, answer = (response) => worker.postMessage(response);
  worker.addEventListener("message", async (event) => {
    if (!(event.origin && event.origin !== worker.location.origin))
      try {
        answer({ type: "results", results: await checkVisioValidationRules(event.data) });
      } catch (cause) {
        let message = cause instanceof Error ? cause.message : String(cause);
        answer({ type: "error", message: message.slice(0, 4096) });
      }
  });
}

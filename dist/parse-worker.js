import { convertVisioMetafile } from './chunk-STVTQT4S.js';
import { visioWorkerScope } from './chunk-A5UMZINT.js';
import { loadVisio } from 'ooxml-core/visio/load';

var worker = visioWorkerScope, documentCache = {}, editHandler;
worker && (worker.onmessage = async (event) => {
  if (!(event.origin && event.origin !== worker.location.origin))
    try {
      let request = event.data;
      if ("kind" in request) {
        if (request.kind === "edit" && !editHandler) {
          let { createEditWorkerHandler } = await import('./edit-worker-JIRQSU2J.js');
          editHandler = createEditWorkerHandler(worker);
        }
        await editHandler?.(request);
        return;
      }
      let document = request instanceof ArrayBuffer ? await loadVisio(request, { metafileConverter: convertVisioMetafile }) : await loadVisio(request.bytes, {
        metafileConverter: convertVisioMetafile,
        ...request.pages && { pages: request.pages, documentCache },
        ...request.limits && { limits: request.limits }
      });
      worker.postMessage({ ok: !0, document });
    } catch (cause) {
      worker.postMessage({
        ok: false,
        message: cause instanceof Error ? cause.message : String(cause)
      });
    }
});

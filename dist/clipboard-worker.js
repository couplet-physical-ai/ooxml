import { visioWorkerScope } from './chunk-A5UMZINT.js';
import { captureVisioClipboard, serializeVisioClipboard } from 'ooxml-core/visio';

var worker = visioWorkerScope;
worker && (worker.onmessage = async (event) => {
  if (!(event.origin && event.origin !== worker.location.origin))
    try {
      let request = event.data, snapshot = await captureVisioClipboard(
        new Uint8Array(request.bytes),
        request.pageId,
        request.shapeIds
      );
      worker.postMessage({ ok: !0, text: serializeVisioClipboard(snapshot) });
    } catch (cause) {
      let error = cause instanceof Error ? cause : new Error(String(cause));
      worker.postMessage({
        ok: false,
        message: error.message.slice(0, 4096),
        code: "code" in error ? error.code : void 0
      });
    }
});

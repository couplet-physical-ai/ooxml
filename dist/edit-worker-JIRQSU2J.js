import { installBrowserTextMeasurer, runMeasured } from './chunk-LT76KXBQ.js';
import { convertVisioMetafile } from './chunk-STVTQT4S.js';
import { createHostFonts } from './chunk-XI5HL4OA.js';
import './chunk-NAKEBNZ7.js';
import { hostFontsSettled } from './chunk-XGNGEFUC.js';
import './chunk-MZW4NEOO.js';
import { editVsdx, parseVsdx } from 'ooxml-core/visio';

async function useHostFonts(scope, fonts) {
  if (fonts?.files.length && scope.fonts) {
    let registered = createHostFonts(scope.fonts, { announce: false });
    registered.set(fonts.files), await hostFontsSettled(registered);
  }
  return fonts ? installBrowserTextMeasurer(fonts.advances) : void 0;
}
function createEditWorkerHandler(worker) {
  let last, documentCache = {}, usedMetafile = false, metafileConverter = (...args) => (usedMetafile = true, convertVisioMetafile(...args)), reply, ask = (needs) => new Promise((resolve) => {
    reply = resolve, worker.postMessage({ needs });
  });
  return async (data) => {
    if (data.kind === "font-advances") {
      reply?.(Array.isArray(data.advances) ? data.advances : []), reply = void 0;
      return;
    }
    try {
      let source = new Uint8Array(data.bytes), previous = last && sameBytes(last.bytes, source) ? last : void 0;
      previous || delete documentCache.entry, usedMetafile = !1, installBrowserTextMeasurer();
      let measurer = await useHostFonts(worker, data.fonts), result = await runMeasured(() => editVsdx(source, data.edits), measurer, ask), document = previous && sameBytes(previous.bytes, result.bytes) ? previous.document : await parseVsdx(result.bytes, { metafileConverter, documentCache }), keepAlive = !data.fonts && !usedMetafile;
      last = keepAlive ? { bytes: result.bytes.slice(), document } : void 0, worker.postMessage({ ok: !0, ...result, document, keepAlive }, [result.bytes.buffer]);
    } catch (cause) {
      worker.postMessage({
        ok: false,
        message: cause instanceof Error ? cause.message : String(cause),
        code: cause && typeof cause == "object" && "code" in cause && typeof cause.code == "string" ? cause.code : void 0
      });
    }
  };
}
var sameBytes = (a, b) => {
  if (a === b) return true;
  let len = a.length;
  if (len !== b.length) return false;
  let i = 0;
  if ((a.byteOffset & 3) === 0 && (b.byteOffset & 3) === 0 && len >= 4) {
    let words = len >>> 2, ua = new Uint32Array(a.buffer, a.byteOffset, words), ub = new Uint32Array(b.buffer, b.byteOffset, words);
    for (let w = 0; w < words; w++)
      if (ua[w] !== ub[w]) return false;
    i = words << 2;
  }
  for (; i < len; i++)
    if (a[i] !== b[i]) return false;
  return true;
};

export { createEditWorkerHandler };

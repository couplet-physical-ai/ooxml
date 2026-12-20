import { RASTER_IMAGE_LIMITS } from 'ooxml-core/drawingml';

// src/xlsx/picture-compress.ts
async function compressPicture(bytes, options) {
  if (bytes.length > RASTER_IMAGE_LIMITS.maxImageBytes) throw new RangeError("Picture too large");
  let copy = new Uint8Array(bytes), worker = new Worker(new URL("./xlsx-picture-compress-worker.js", import.meta.url), {
    type: "module"
  }), timeout;
  try {
    return await new Promise((resolve, reject) => {
      let fail = () => reject(new Error("Picture compression failed"));
      timeout = setTimeout(fail, 3e4), worker.onerror = fail, worker.onmessageerror = fail, worker.onmessage = ({ data }) => {
        data.kind === "compressed" ? resolve(data.image) : data.kind === "unchanged" ? resolve(void 0) : fail();
      }, worker.postMessage({ bytes: copy, options }, [copy.buffer]);
    });
  } finally {
    clearTimeout(timeout), worker.terminate();
  }
}

export { compressPicture };

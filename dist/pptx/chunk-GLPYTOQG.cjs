'use strict';

var pptx = require('ooxml-core/pptx');

var _documentCurrentScript = typeof document !== 'undefined' ? document.currentScript : null;
// src/pptx/web-components/picture-worker-client.ts
function decodeRasterDataUrl(url) {
  const match = /^data:(image\/(?:png|jpe?g));base64,/iu.exec(url);
  if (!match) return void 0;
  if (url.length > Math.ceil(pptx.MAX_PICTURE_EDIT_BYTES / 3) * 4 + 32) {
    throw new Error("Picture exceeds the byte limit");
  }
  const binary = atob(url.slice(match[0].length));
  if (binary.length > pptx.MAX_PICTURE_EDIT_BYTES) {
    throw new Error("Picture exceeds the byte limit");
  }
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return new Blob([bytes], { type: match[1].toLowerCase() });
}
async function localPictureBlob(url, signal) {
  signal.throwIfAborted();
  const fromData = decodeRasterDataUrl(url);
  if (fromData) return fromData;
  if (!/^blob:[^\s]+$/u.test(url)) throw new Error("Picture source is not a local raster");
  let parsed;
  try {
    parsed = new URL(url);
  } catch {
    throw new Error("Picture source is not a local raster");
  }
  if (parsed.protocol !== "blob:") throw new Error("Picture source is not a local raster");
  const origin = globalThis.location?.origin;
  if (origin && origin !== "null" && parsed.origin !== origin) {
    throw new Error("Picture source is not a local raster");
  }
  const response = await fetch(parsed.href, { signal });
  if (!response.ok) throw new Error("Picture is unavailable");
  const blob = await response.blob();
  if (blob.size > pptx.MAX_PICTURE_EDIT_BYTES) throw new Error("Picture exceeds the byte limit");
  return blob;
}
function pictureDataUrl(blob) {
  if (blob.size > pptx.MAX_PICTURE_EDIT_BYTES)
    return Promise.reject(new Error("Picture exceeds the byte limit"));
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => typeof reader.result === "string" ? resolve(reader.result) : reject(reader.error);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}
function createPictureWorker(signal) {
  const worker = new Worker(new URL("./picture-worker.mjs", (typeof document === 'undefined' ? require('u' + 'rl').pathToFileURL(__filename).href : (_documentCurrentScript && _documentCurrentScript.tagName.toUpperCase() === 'SCRIPT' && _documentCurrentScript.src || new URL('chunk-GLPYTOQG.cjs', document.baseURI).href))), { type: "module" });
  let closed = false;
  const close = () => {
    closed = true;
    worker.terminate();
  };
  const send = (request) => new Promise((resolve, reject) => {
    signal.throwIfAborted();
    if (closed) {
      reject(new Error("Picture processing is unavailable"));
      return;
    }
    const end = (result) => {
      clearTimeout(timeout);
      worker.onmessage = null;
      worker.onerror = null;
      signal.removeEventListener("abort", abort);
      if (result && result.kind !== "error") resolve(result);
      else reject(new Error("Cannot process picture"));
    };
    const abort = () => {
      close();
      end();
    };
    const timeout = setTimeout(abort, 3e4);
    signal.addEventListener("abort", abort, { once: true });
    worker.onmessage = (event) => end(event.data);
    worker.onerror = abort;
    worker.postMessage(request);
  });
  return {
    send,
    async open(blob) {
      if (blob.size > pptx.MAX_PICTURE_EDIT_BYTES) throw new Error("Picture exceeds the byte limit");
      const bytes = await blob.arrayBuffer();
      const header = pptx.readPictureRasterHeader(bytes);
      if (!header) throw new Error("Picture type or dimensions are unsupported");
      const source = blob.slice(0, blob.size, header.type);
      const result = await send({ kind: "open", source, header });
      if (result.kind !== "opened") throw new Error("Cannot open picture");
      return { ...result, source };
    },
    close,
    /** Closed by `close()`, or by a timeout, abort or worker error, after which `send` rejects. */
    get closed() {
      return closed;
    }
  };
}

exports.createPictureWorker = createPictureWorker;
exports.localPictureBlob = localPictureBlob;
exports.pictureDataUrl = pictureDataUrl;

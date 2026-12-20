import { segmentPicture } from './chunk-O6XI76TX.mjs';
import { openRaster, compressRaster, contextFor } from './chunk-CX5XIQJ5.mjs';

// src/pptx/web-components/picture-raster.ts
function scaledSize(bitmap, maxEdge) {
  const scale = Math.min(1, maxEdge / Math.max(bitmap.width, bitmap.height));
  return [
    Math.max(1, Math.round(bitmap.width * scale)),
    Math.max(1, Math.round(bitmap.height * scale))
  ];
}
function rasterSegmentationSample(bitmap) {
  const [width, height] = scaledSize(bitmap, 256);
  const sample2 = contextFor(width, height);
  sample2.drawImage(bitmap, 0, 0, width, height);
  return sample2.getImageData(0, 0, width, height);
}
async function removeRasterBackground(bitmap, sample2, marks, preview) {
  const { mask, removal } = segmentPicture(sample2, marks);
  const alpha = contextFor(mask.width, mask.height);
  alpha.putImageData(mask, 0, 0);
  const [width, height] = scaledSize(bitmap, preview ? 550 : Infinity);
  const output = contextFor(width, height);
  output.drawImage(bitmap, 0, 0, width, height);
  output.globalCompositeOperation = "destination-in";
  output.drawImage(alpha.canvas, 0, 0, width, height);
  const image = await output.canvas.convertToBlob();
  return { kind: "removed", image, removal };
}

// src/pptx/web-components/picture-worker-entry.ts
var picture;
var sample;
async function respond(request) {
  if (request.kind === "open") {
    picture?.bitmap.close();
    picture = void 0;
    sample = void 0;
    picture = await openRaster(request.source, request.header);
    const { bitmap } = picture;
    return { kind: "opened", width: bitmap.width, height: bitmap.height };
  }
  if (!picture) return { kind: "error" };
  if (request.kind === "compress") return compressRaster(picture, request.options);
  sample ??= rasterSegmentationSample(picture.bitmap);
  return removeRasterBackground(picture.bitmap, sample, request.marks, request.preview);
}
function runPictureWorker() {
  if (typeof globalThis.addEventListener !== "function") return;
  globalThis.addEventListener("message", (event) => {
    if (event.origin && event.origin !== globalThis.location?.origin) return;
    void respond(event.data).then(
      (result) => globalThis.postMessage(result),
      () => globalThis.postMessage({ kind: "error" })
    );
  });
}

// src/pptx/web-components/picture-worker.mjs
runPictureWorker();

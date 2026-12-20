import { visioWorkerScope } from './chunk-A5UMZINT.js';
import { inspectRasterImage } from 'ooxml-core/drawingml';

// src/form/picture-compression.ts
async function openRaster(source, header) {
  let bitmap = await createImageBitmap(source);
  if (!(bitmap.width === header.width && bitmap.height === header.height) && !(bitmap.width === header.height && bitmap.height === header.width))
    throw bitmap.close(), new Error("Decoded raster dimensions differ from the header");
  return { bitmap, source };
}
function contextFor(width, height) {
  let context = new OffscreenCanvas(width, height).getContext("2d");
  if (!context) throw new Error("Offscreen canvas is unavailable");
  return context;
}
function pictureResampleScale(pixels, { width, height, ppi, crop }) {
  let [left, top, right, bottom] = crop, visibleX = Math.max(0.01, 1 - left - right), visibleY = Math.max(0.01, 1 - top - bottom), xScale = width * ppi / (96 * pixels.width * visibleX), yScale = height * ppi / (96 * pixels.height * visibleY);
  if (!Number.isFinite(xScale) || !Number.isFinite(yScale))
    throw new Error("Invalid picture frame");
  return Math.min(1, Math.max(0, xScale, yScale));
}
async function compressRaster({ bitmap, source }, options) {
  let [left, top, right, bottom] = options.crop, deletedCrop = options.deleteCrop && options.crop.every((edge) => edge >= 0) && left + right < 1 && top + bottom < 1 && options.crop.some((edge) => edge > 0), x = deletedCrop ? left * bitmap.width : 0, y = deletedCrop ? top * bitmap.height : 0, width = deletedCrop ? (1 - left - right) * bitmap.width : bitmap.width, height = deletedCrop ? (1 - top - bottom) * bitmap.height : bitmap.height, scale = pictureResampleScale(bitmap, options), outputWidth = Math.max(1, Math.round(width * scale)), outputHeight = Math.max(1, Math.round(height * scale)), context = contextFor(outputWidth, outputHeight);
  return context.imageSmoothingQuality = "high", context.drawImage(bitmap, x, y, width, height, 0, 0, outputWidth, outputHeight), { kind: "compressed", image: await context.canvas.convertToBlob({ type: source.type, quality: 0.84 }), deletedCrop };
}

// src/xlsx/xlsx-picture-compress-worker.ts
async function compress({
  bytes,
  options
}) {
  let { mimeType, pixelWidth, pixelHeight } = inspectRasterImage(bytes);
  if (mimeType === "image/gif") return { kind: "error" };
  let picture = await openRaster(new Blob([bytes], { type: mimeType }), {
    width: pixelWidth,
    height: pixelHeight
  });
  try {
    let { image } = await compressRaster(picture, options);
    return image.size < bytes.length ? { kind: "compressed", image } : { kind: "unchanged" };
  } finally {
    picture.bitmap.close();
  }
}
if (visioWorkerScope) {
  let worker = visioWorkerScope;
  worker.addEventListener(
    "message",
    (event) => {
      compress(event.data).then(
        (result) => worker.postMessage(result),
        () => worker.postMessage({ kind: "error" })
      );
    },
    { once: true }
  );
}
